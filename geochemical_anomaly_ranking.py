"""
Geochemical Anomaly Ranking Pipeline
=====================================

Processes raw stream-sediment geochemical data (Excel, with censored
values marked by '<' / '>' detection-limit symbols) through a full
anomaly-ranking workflow:

  1. Detection-limit summary       -> 'Detection_Limits' sheet
  2. Detection-limit imputation    -> 'Imputed_Data' sheet
  3. Descriptive statistics        -> 'Descriptive_Statistics' sheet
  4. Log-normalization + thresholds -> 'Normalized_and_Thresholds' sheet
  5. Optimal (raw vs. log) thresholds -> 'Optimal_Thresholds' sheet
  6. Sample ranking (1-5) per element -> 'Geochemical_Ranking' sheet
  7. Rank 1 / Rank 2 anomaly summary  -> 'Anomalies_Summary' sheet

Each step reads/writes sheets of the same output workbook, so steps
must be run in order (each one depends on the previous step's sheet).

Usage
-----
    python geochemical_anomaly_ranking.py --input data.xlsx --output result.xlsx
"""

import argparse
import os
import re
from typing import Any, Dict

import numpy as np
import pandas as pd


_METADATA_KEYWORDS = {"#", "NO", "S.NO", "ID", "NAME", "X", "Y", "UNIT"}


def _split_metadata_and_element_columns(columns):
    """
    Split a MultiIndex column list into a leading block of metadata
    columns (sample id, name, coordinates, ...) and the remaining
    element columns.

    Metadata columns are identified as a *prefix*: a column counts as
    metadata only while its name matches a known metadata keyword AND
    every column before it was also metadata. This intentionally does
    NOT match keywords anywhere in the file — only the file's actual
    number of leading metadata columns. Otherwise, an element whose
    chemical symbol happens to equal a metadata keyword (e.g. 'Y' for
    Yttrium) would be wrongly dropped as metadata wherever it appears
    in the element block.
    """
    metadata_cols = []
    element_cols = []
    in_metadata_block = True
    for col in columns:
        name = str(col[0]).strip().upper()
        if in_metadata_block and name in _METADATA_KEYWORDS:
            metadata_cols.append(col)
        else:
            in_metadata_block = False
            element_cols.append(col)
    return metadata_cols, element_cols


def _ensure_output_dir(output_file: str) -> None:
    """Create the parent directory of output_file if it doesn't exist yet."""
    parent_dir = os.path.dirname(output_file)
    if parent_dir:
        os.makedirs(parent_dir, exist_ok=True)


def _read_geochem_excel(input_file: str) -> pd.DataFrame:
    """
    Read the raw geochemical Excel file with its two-row header
    (Row 0: Elements, Row 1: Units), raising a clear error if the
    file can't be read or doesn't match the expected layout.
    """
    try:
        df = pd.read_excel(input_file, header=[0, 1])
    except Exception as exc:
        raise ValueError(
            f"Could not read '{input_file}' as an Excel file with a two-row "
            f"header (Elements/Units). Original error: {exc}"
        ) from exc

    metadata_cols, element_cols = _split_metadata_and_element_columns(df.columns)
    if not metadata_cols or not element_cols:
        raise ValueError(
            f"Could not split '{input_file}' into metadata and element columns. "
            f"Found {len(metadata_cols)} metadata column(s) (matching keywords like "
            f"#, Name, X, Y) and {len(element_cols)} element column(s). Check that "
            "the first row (Elements) and second row (Units) headers are intact."
        )

    element_names = [col[0] for col in element_cols]
    duplicate_names = sorted({name for name in element_names if element_names.count(name) > 1})
    if duplicate_names:
        raise ValueError(
            "Duplicate element column name(s) found: "
            f"{', '.join(duplicate_names)}. Every element in the pipeline is later "
            "keyed by its name alone (in the statistics and threshold sheets), so "
            "two columns sharing a name will silently overwrite each other's "
            "results or crash downstream. Please rename the duplicate column(s) "
            "in the source file to be unique, e.g. 'Zr_XRF' and 'Zr_ICP'."
        )

    return df


def _extract_detection_limit(col_series_str: pd.Series, has_dl_symbol: pd.Series) -> float:
    """
    Extract the numeric detection-limit (DL) value from the first
    censored cell (e.g. '<0.5' -> 0.5) in a column. Returns NaN if
    no censored cell or no numeric value is found.
    """
    dl_matches = col_series_str[has_dl_symbol]
    if dl_matches.empty:
        return np.nan

    match = re.search(r"([0-9.]+)", dl_matches.iloc[0])
    return float(match.group(1)) if match else np.nan


def step1_process_geochem_data_filtered(input_file: str, output_file: str) -> None:
    """Summarize detection-limit ('<' / '>') occurrences per element."""
    df = _read_geochem_excel(input_file)

    _, element_cols = _split_metadata_and_element_columns(df.columns)

    summary_data: Dict[str, Any] = {
        "Element": ["Number of <=> DL", "% Of <=> DL", "DL"]
    }

    total_rows: int = len(df)

    for col in element_cols:
        element_name: str = col[0]

        col_series_str = df[col].astype(str).str.strip()

        has_dl_symbol = col_series_str.str.contains(r"[<>]", na=False)

        num_dl: int = int(has_dl_symbol.sum())
        pct_dl: float = round((num_dl / total_rows) * 100, 2) if total_rows > 0 else 0.0

        dl_value = _extract_detection_limit(col_series_str, has_dl_symbol)

        # Only include elements that have at least one detection-limit value
        if num_dl > 0:
            summary_data[element_name] = [num_dl, pct_dl, dl_value]

    summary_df: pd.DataFrame = pd.DataFrame(summary_data)

    _ensure_output_dir(output_file)
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Detection_Limits", index=False)

    print("Step 1 completed. 'Detection_Limits' sheet created with filtered elements.")


def step2_impute_detection_limits(input_file: str, output_file: str) -> None:
    """Impute censored (<DL / >DL) values using standard geochemistry rules."""
    df = _read_geochem_excel(input_file)
    _, element_cols = _split_metadata_and_element_columns(df.columns)
    imputed_df: pd.DataFrame = df.copy()

    for col in element_cols:
        col_series_str = df[col].astype(str).str.strip()

        is_less_than = col_series_str.str.contains(r"<", na=False)
        is_greater_than = col_series_str.str.contains(r">", na=False)
        has_dl_symbol = is_less_than | is_greater_than

        dl_value = _extract_detection_limit(col_series_str, has_dl_symbol)

        processed_series = pd.to_numeric(
            col_series_str.str.replace(r"[<>]", "", regex=True), errors="coerce"
        ).astype("float64")

        if not np.isnan(dl_value):
            # '<DL' -> (3/4) * DL,  '>DL' -> (4/3) * DL
            processed_series[is_less_than] = (3 / 4) * dl_value
            processed_series[is_greater_than] = (4 / 3) * dl_value

        imputed_df[col] = processed_series

    # Append to the workbook if it already exists, otherwise create it
    _ensure_output_dir(output_file)
    if os.path.exists(output_file):
        with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            imputed_df.to_excel(writer, sheet_name="Imputed_Data")
    else:
        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            imputed_df.to_excel(writer, sheet_name="Imputed_Data")

    print("Step 2 completed. 'Imputed_Data' sheet has been added.")


def step3_calculate_descriptive_stats(output_file: str) -> None:
    """Compute descriptive statistics (min/mean/std/skew/kurtosis/max) per element."""
    if not os.path.exists(output_file):
        raise FileNotFoundError(f"The file {output_file} does not exist. Please run step 2 first.")

    df_imputed: pd.DataFrame = pd.read_excel(output_file, sheet_name="Imputed_Data", header=[0, 1], index_col=0)
    _, element_cols = _split_metadata_and_element_columns(df_imputed.columns)

    stats_indicators = ["Min", "Mean", "Std.dev", "Skewness", "Kurtosis", "Max"]
    summary_data = {"Statistical Parameter": stats_indicators}

    for col in element_cols:
        element_name: str = col[0]
        series = pd.to_numeric(df_imputed[col], errors="coerce")

        summary_data[element_name] = [
            round(float(series.min()), 4),
            round(float(series.mean()), 4),
            round(float(series.std()), 4),
            round(float(series.skew()), 4),
            round(float(series.kurt()), 4),  # Fisher's definition (excess kurtosis)
            round(float(series.max()), 4),
        ]

    stats_df: pd.DataFrame = pd.DataFrame(summary_data)

    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        stats_df.to_excel(writer, sheet_name="Descriptive_Statistics", index=False)

    print("Step 3 completed. 'Descriptive_Statistics' sheet has been added.")


def step4_normalize_and_calc_thresholds(output_file: str) -> None:
    """Add a natural-log column per element and compute X+S / X+2S / X+3S thresholds."""
    if not os.path.exists(output_file):
        raise FileNotFoundError(f"The file {output_file} does not exist. Please run step 2 first.")

    df_imputed: pd.DataFrame = pd.read_excel(output_file, sheet_name="Imputed_Data", header=[0, 1], index_col=0)

    # Separate non-element (metadata) columns so Ln isn't computed on coordinates etc.
    metadata_cols, element_cols = _split_metadata_and_element_columns(df_imputed.columns)

    working_df = df_imputed.copy()

    # Insert a Ln column directly to the right of each element column
    for col in element_cols:
        element_name: str = col[0]
        unit_name: str = col[1]
        current_idx = working_df.columns.get_loc(col)

        series_numeric = pd.to_numeric(working_df[col], errors="coerce")
        ln_values = np.log(series_numeric)
        ln_values.replace([np.inf, -np.inf], np.nan, inplace=True)

        new_col_name = (f"{element_name}_Ln", f"ln({unit_name})")
        working_df.insert(current_idx + 1, new_col_name, ln_values)

    all_calc_cols = [c for c in working_df.columns if c not in metadata_cols]

    # Statistics + threshold rows appended below the sample rows
    stats_indicators = ["Min", "Mean", "Std.dev", "Skewness", "Kurtosis", "Max", "X+S", "X+2S", "X+3S"]
    appendix_df = pd.DataFrame(index=stats_indicators, columns=working_df.columns)

    for col in all_calc_cols:
        series = pd.to_numeric(working_df[col], errors="coerce")

        min_val, mean_val, std_val = series.min(), series.mean(), series.std()
        skew_val, kurt_val, max_val = series.skew(), series.kurt(), series.max()

        has_valid_stats = not (np.isnan(mean_val) or np.isnan(std_val))
        x_plus_s = mean_val + std_val if has_valid_stats else np.nan
        x_plus_2s = mean_val + (2 * std_val) if has_valid_stats else np.nan
        x_plus_3s = mean_val + (3 * std_val) if has_valid_stats else np.nan

        appendix_df.loc["Min", col] = round(min_val, 4)
        appendix_df.loc["Mean", col] = round(mean_val, 4)
        appendix_df.loc["Std.dev", col] = round(std_val, 4)
        appendix_df.loc["Skewness", col] = round(skew_val, 4)
        appendix_df.loc["Kurtosis", col] = round(kurt_val, 4)
        appendix_df.loc["Max", col] = round(max_val, 4)
        appendix_df.loc["X+S", col] = round(x_plus_s, 4)
        appendix_df.loc["X+2S", col] = round(x_plus_2s, 4)
        appendix_df.loc["X+3S", col] = round(x_plus_3s, 4)

    for col in metadata_cols:
        appendix_df[col] = ""

    # Put row labels in the first column for clean alignment in Excel
    appendix_df.iloc[:, 0] = appendix_df.index

    final_df = pd.concat([working_df, appendix_df], axis=0)

    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        final_df.to_excel(writer, sheet_name="Normalized_and_Thresholds")

    print("Step 4 completed. 'Normalized_and_Thresholds' sheet added.")


def step5_optimal_geochem_thresholds(output_file: str) -> None:
    """Pick raw vs. log-transformed distribution (whichever is closer to symmetric) per element."""
    if not os.path.exists(output_file):
        raise FileNotFoundError(f"The file {output_file} does not exist. Please run step 4 first.")

    df_normalized: pd.DataFrame = pd.read_excel(
        output_file, sheet_name="Normalized_and_Thresholds", header=[0, 1], index_col=0
    )

    # Exclude the summary rows appended in step 4 to get pure sample rows
    excluded_rows = ["Min", "Mean", "Std.dev", "Skewness", "Kurtosis", "Max", "X+S", "X+2S", "X+3S"]
    df_samples = df_normalized.loc[~df_normalized.index.astype(str).isin(excluded_rows)]

    _, all_non_metadata_cols = _split_metadata_and_element_columns(df_samples.columns)
    element_names = [
        col[0] for col in all_non_metadata_cols
        if not str(col[0]).endswith("_Ln")
    ]

    stats_indicators = ["Min", "Mean", "X+S", "X+2S", "X+3S", "Max"]
    summary_data = {"Element": stats_indicators}

    for element in element_names:
        orig_col = [c for c in df_samples.columns if c[0] == element][0]
        ln_col = [c for c in df_samples.columns if c[0] == f"{element}_Ln"][0]

        series_orig = pd.to_numeric(df_samples[orig_col], errors="coerce").dropna()
        series_ln = pd.to_numeric(df_samples[ln_col], errors="coerce").dropna()

        skew_orig = series_orig.skew()
        skew_ln = series_ln.skew()

        # Prefer whichever distribution has skewness closer to zero;
        # fall back to the original scale if the log skew is undefined
        is_ln_selected = not np.isnan(skew_ln) and abs(skew_ln) < abs(skew_orig)
        chosen_series = series_ln if is_ln_selected else series_orig

        min_val = chosen_series.min()
        mean_val = chosen_series.mean()
        std_val = chosen_series.std()
        max_val = chosen_series.max()

        x_plus_s = mean_val + std_val
        x_plus_2s = mean_val + (2 * std_val)
        x_plus_3s = mean_val + (3 * std_val)

        metrics = [min_val, mean_val, x_plus_s, x_plus_2s, x_plus_3s, max_val]

        # If log scale was chosen, bring metrics back to the original scale
        if is_ln_selected:
            metrics = [np.exp(m) for m in metrics]

        summary_data[element] = [round(m, 4) for m in metrics]

    optimal_df = pd.DataFrame(summary_data)

    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        optimal_df.to_excel(writer, sheet_name="Optimal_Thresholds", index=False)

    print("Step 5 completed. 'Optimal_Thresholds' sheet created using best-fit distributions.")


def step6_geochemical_ranking(output_file: str) -> None:
    """Rank each sample 1-5 per element based on its optimal thresholds (5=background, 1=highest anomaly)."""
    if not os.path.exists(output_file):
        raise FileNotFoundError(f"The file {output_file} does not exist. Please run previous steps first.")

    df_imputed: pd.DataFrame = pd.read_excel(output_file, sheet_name="Imputed_Data", header=[0, 1], index_col=0)
    df_thresholds: pd.DataFrame = pd.read_excel(output_file, sheet_name="Optimal_Thresholds")
    df_thresholds.set_index("Element", inplace=True)

    _, element_cols = _split_metadata_and_element_columns(df_imputed.columns)

    ranked_df = df_imputed.copy()

    for col in element_cols:
        element_name: str = col[0]
        current_idx = ranked_df.columns.get_loc(col)

        if element_name not in df_thresholds.columns:
            continue

        mean_v = float(df_thresholds.loc["Mean", element_name])
        x_s = float(df_thresholds.loc["X+S", element_name])
        x_2s = float(df_thresholds.loc["X+2S", element_name])
        x_3s = float(df_thresholds.loc["X+3S", element_name])

        series_vals = pd.to_numeric(ranked_df[col], errors="coerce")

        thresholds = (mean_v, x_s, x_2s, x_3s)
        has_valid_thresholds = all(not np.isnan(v) for v in thresholds)
        is_strictly_increasing = has_valid_thresholds and mean_v < x_s < x_2s < x_3s

        if not is_strictly_increasing:
            # Zero variance, missing stats, or thresholds tied after rounding:
            # can't build a monotonic bin edge set, so treat as background.
            ranks = pd.Series(5, index=series_vals.index)
        else:
            # Bin boundaries use +/- infinity to guarantee monotonic coverage
            # even when the dataset's max is below X+3S
            bins = [-np.inf, mean_v, x_s, x_2s, x_3s, np.inf]
            labels = [5, 4, 3, 2, 1]
            ranks = pd.cut(series_vals, bins=bins, labels=labels, right=True)
            ranks = pd.to_numeric(ranks, errors="coerce")

        rank_col_name = (f"{element_name}-rank", "Rank")
        ranked_df.insert(current_idx + 1, rank_col_name, ranks)

    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        ranked_df.to_excel(writer, sheet_name="Geochemical_Ranking")

    print("Step 6 completed. 'Geochemical_Ranking' sheet added.")


def step7_extract_rank1_and_rank2_anomalies(output_file: str) -> None:
    """Summarize, per sample, which elements ranked 1 (highest anomaly) or 2."""
    if not os.path.exists(output_file):
        raise FileNotFoundError(f"The file {output_file} does not exist. Please run step 6 first.")

    df_ranked: pd.DataFrame = pd.read_excel(output_file, sheet_name="Geochemical_Ranking", header=[0, 1], index_col=0)

    rank_cols = [col for col in df_ranked.columns if str(col[0]).endswith("-rank")]
    element_names = [str(col[0]).replace("-rank", "") for col in rank_cols]

    mask_rank1: pd.DataFrame = df_ranked[rank_cols] == 1
    mask_rank2: pd.DataFrame = df_ranked[rank_cols] == 2
    mask_rank1.columns = element_names
    mask_rank2.columns = element_names

    r1_series = mask_rank1.apply(lambda row: ", ".join(row.index[row]), axis=1)
    r2_series = mask_rank2.apply(lambda row: ", ".join(row.index[row]), axis=1)

    combined_summaries = []
    for r1_text, r2_text in zip(r1_series, r2_series):
        row_parts = []
        if r1_text:
            row_parts.append(f"Rank 1: {r1_text}")
        if r2_text:
            row_parts.append(f"Rank 2: {r2_text}")
        combined_summaries.append(" | ".join(row_parts) if row_parts else "None")

    df_ranked[("Anomalous_Elements", "Summary")] = combined_summaries

    with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df_ranked.to_excel(writer, sheet_name="Anomalies_Summary")

    print("Step 7 completed. 'Anomalies_Summary' sheet now contains both Rank 1 and Rank 2.")


def run_pipeline(input_file: str, output_file: str) -> None:
    """Run all seven pipeline steps in order against the given input/output files."""
    step1_process_geochem_data_filtered(input_file, output_file)
    step2_impute_detection_limits(input_file, output_file)
    step3_calculate_descriptive_stats(output_file)
    step4_normalize_and_calc_thresholds(output_file)
    step5_optimal_geochem_thresholds(output_file)
    step6_geochemical_ranking(output_file)
    step7_extract_rank1_and_rank2_anomalies(output_file)


def parse_args():
    parser = argparse.ArgumentParser(description="Geochemical anomaly ranking pipeline")
    parser.add_argument("--input", required=True, help="Path to the raw geochemical Excel file")
    parser.add_argument("--output", default="result.xlsx", help="Path to write the output workbook to")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    run_pipeline(args.input, args.output)

#python geochemical_anomaly_ranking.py --input data/sample_input.xlsx --output result.xlsx
#python geochemical_anomaly_ranking.py --input C:/mohebi/geichimi2/Neyestanak_Processing1.xlsx --output C:/mohebi/geichimi2/result.xlsx