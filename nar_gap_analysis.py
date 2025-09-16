import argparse
import datetime
import difflib
import os
import sys
from typing import Iterable

import pandas as pd


DATE_BASE = datetime.datetime(1899, 12, 30)


def convert_column_headers_to_date_fmt(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize any Excel-style date columns to a consistent dd-Month label."""
    new_columns: list[str] = []
    for col in df.columns:
        if isinstance(col, (int, float)) and 40000 < col < 60000:
            # Excel serial date value
            as_date = DATE_BASE + datetime.timedelta(days=int(col))
            new_columns.append(as_date.strftime("%d-%B"))
            continue
        try:
            parsed = pd.to_datetime(col, errors="coerce")
        except Exception:
            parsed = pd.NaT
        if pd.notna(parsed):
            new_columns.append(parsed.strftime("%d-%B"))
        else:
            new_columns.append(col)
    df.columns = new_columns
    return df


def get_month_date_cols(columns: Iterable[str]) -> list[str]:
    """Return headers that look like day-month labels."""
    month_tokens = {f"-{month}" for month in [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ]}
    results: list[str] = []
    for col in columns:
        if isinstance(col, str) and any(token in col for token in month_tokens):
            results.append(col)
    return results


def sort_date_cols(cols: Iterable[str]) -> list[str]:
    """Sort headers like '16-September' chronologically."""
    sortable: list[tuple[datetime.datetime, str]] = []
    for col in cols:
        if not isinstance(col, str):
            sortable.append((datetime.datetime.min, col))
            continue
        try:
            parsed = datetime.datetime.strptime(f"{col}-{datetime.date.today().year}", "%d-%B-%Y")
        except ValueError:
            sortable.append((datetime.datetime.min, col))
        else:
            sortable.append((parsed, col))
    sortable.sort(key=lambda item: item[0])
    return [label for _, label in sortable]


def _resolve_sheet_name(requested: str, available: list[str]) -> str | None:
    """Resolve worksheet names case-insensitively with fuzzy fallbacks."""
    normalized = requested.strip().lower()
    lookup = {sheet.strip().lower(): sheet for sheet in available}
    if normalized in lookup:
        return lookup[normalized]
    for sheet in available:
        if normalized and normalized in sheet.strip().lower():
            return sheet
    matches = difflib.get_close_matches(requested, available, n=1)
    return matches[0] if matches else None


def load_sheet(path: str, sheet_name: str, skiprows: int = 0) -> pd.DataFrame:
    """Load an Excel sheet, resolving near-miss worksheet names when necessary."""
    _, ext = os.path.splitext(path)
    engine = "pyxlsb" if ext.lower() == ".xlsb" else None

    def _reader(target: str | int | None) -> pd.DataFrame:
        return pd.read_excel(path, sheet_name=target, engine=engine, skiprows=skiprows)

    try:
        return _reader(sheet_name)
    except ValueError as exc:
        if isinstance(sheet_name, str) and "Worksheet named" in str(exc):
            with pd.ExcelFile(path, engine=engine) as xls:
                available = xls.sheet_names
            resolved = _resolve_sheet_name(sheet_name, available)
            if resolved is None:
                available_msg = ", ".join(available) if available else "<no sheets>"
                raise ValueError(
                    f"Worksheet named '{sheet_name}' not found. Available sheets: {available_msg}"
                ) from exc
            return _reader(resolved)
        raise


def prepare_daily_long(
    df: pd.DataFrame,
    site_col: str,
    ordered_dates: list[str],
    value_label: str,
) -> pd.DataFrame:
    """Return a long-form DataFrame with Site Key/Name, Date and metric value."""
    if site_col not in df.columns:
        raise KeyError(f"Column '{site_col}' not found in provided data.")

    available_dates = [col for col in ordered_dates if col in df.columns]
    if not available_dates:
        return pd.DataFrame(columns=["Site Key", "Site Name", "Date", value_label])

    working = df[[site_col] + available_dates].copy()
    working[site_col] = working[site_col].astype(str).str.strip()
    working = working[working[site_col] != ""]
    working["Site Key"] = working[site_col].str.upper()

    long_df = working.melt(
        id_vars=["Site Key", site_col],
        value_vars=available_dates,
        var_name="Date",
        value_name=value_label,
    )
    long_df.rename(columns={site_col: "Site Name"}, inplace=True)
    long_df[value_label] = pd.to_numeric(long_df[value_label], errors="coerce")
    long_df = long_df[long_df["Site Key"].notna() & (long_df["Site Key"] != "")]
    return long_df


def build_output_path(outdir: str, outfile: str | None = None) -> str:
    os.makedirs(outdir, exist_ok=True)
    if outfile:
        if os.path.isabs(outfile):
            return outfile
        return os.path.join(outdir, outfile)
    today = datetime.date.today().strftime("%Y%m%d")
    return os.path.join(outdir, f"NAR_Gap_Analysis_{today}.xlsx")


def write_gap_analysis(output_path: str, result: pd.DataFrame) -> None:
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        sheet_name = "NAR Gap Analysis"
        result.to_excel(writer, sheet_name=sheet_name, index=False)

        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        text_fmt = workbook.add_format({"font_size": 9})
        num_fmt = workbook.add_format({"font_size": 9, "num_format": "0.0"})

        worksheet.set_column(0, 0, 22, text_fmt)  # Site Name
        worksheet.set_column(1, 1, 14, text_fmt)  # Date
        worksheet.set_column(2, 4, 14, num_fmt)   # TCH, NAR, Delta

        if not result.empty:
            last_row = len(result)
            diff_col = result.columns.get_loc("NAR - TCH")
            worksheet.conditional_format(
                1,
                diff_col,
                last_row,
                diff_col,
                {
                    "type": "3_color_scale",
                    "min_color": "#F8696B",
                    "mid_color": "#FFEB84",
                    "max_color": "#63BE7B",
                },
            )
            worksheet.autofilter(0, 0, last_row, len(result.columns) - 1)
        worksheet.freeze_panes(1, 0)


def _prompt_for_value(
    current: str | None,
    prompt: str,
    *,
    default: str | None = None,
    must_exist: bool = False,
    expect_directory: bool = False,
) -> str:
    """Collect a value interactively when it wasn't supplied via CLI."""

    if current:
        expanded = os.path.expanduser(current)
        return os.path.abspath(expanded)

    # If we're not attached to an interactive terminal, fall back to default
    # and raise a clear error when no usable value can be inferred.
    if not sys.stdin.isatty():
        candidate = default
        if candidate:
            candidate = os.path.abspath(os.path.expanduser(candidate))
            if not must_exist or (
                expect_directory and os.path.isdir(candidate)
            ) or (not expect_directory and os.path.exists(candidate)):
                return candidate
        kind = "directory" if expect_directory else "file"
        raise SystemExit(
            f"Missing required {kind} path. Re-run the script providing the {kind} "
            "or execute it from an interactive console to be prompted."
        )

    default_hint = f" [{default}]" if default else ""
    while True:
        entered = input(f"{prompt}{default_hint}: ").strip()
        if not entered and default:
            entered = default
        if not entered:
            print("Please provide a value.")
            continue
        expanded = os.path.abspath(os.path.expanduser(entered))
        if must_exist:
            exists = os.path.isdir(expanded) if expect_directory else os.path.exists(expanded)
            if not exists:
                location = "directory" if expect_directory else "file"
                print(f"The specified {location} was not found. Try again.")
                continue
        return expanded


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate a daily NAR vs TCH gap analysis table.",
    )
    parser.add_argument("--tch", help="Path to the TCH workbook.")
    parser.add_argument("--nar", help="Path to the NAR workbook.")
    parser.add_argument("--outdir", help="Directory to place the output Excel file.")
    parser.add_argument("--tch-sheet", default="2G-Site Level stats", help="Worksheet name for TCH data.")
    parser.add_argument("--nar-sheet", default="NAR", help="Worksheet name for NAR data.")
    parser.add_argument("--tch-site-col", default="Site NAME", help="Column containing site identifiers in TCH data.")
    parser.add_argument("--nar-site-col", default="SiteName", help="Column containing site identifiers in NAR data.")
    parser.add_argument("--tch-skiprows", type=int, default=3, help="Rows to skip when reading the TCH sheet.")
    parser.add_argument("--nar-skiprows", type=int, default=0, help="Rows to skip when reading the NAR sheet.")
    parser.add_argument("--outfile", help="Optional name for the output workbook (within outdir).")
    args = parser.parse_args()

    # Support double-click / minimal invocation by interactively collecting
    # the essential paths when they weren't passed as CLI arguments.
    tch_path = _prompt_for_value(
        args.tch,
        "Enter the path to the TCH workbook",
        default="TCH.xlsb",
        must_exist=True,
    )
    nar_path = _prompt_for_value(
        args.nar,
        "Enter the path to the NAR workbook",
        default="NAR.xlsb",
        must_exist=True,
    )
    outdir = _prompt_for_value(
        args.outdir,
        "Enter the folder where the output Excel should be saved",
        default="output",
        expect_directory=True,
    )
    os.makedirs(outdir, exist_ok=True)

    tch_df = load_sheet(tch_path, args.tch_sheet, skiprows=args.tch_skiprows)
    nar_df = load_sheet(nar_path, args.nar_sheet, skiprows=args.nar_skiprows)

    tch_df = convert_column_headers_to_date_fmt(tch_df)
    nar_df = convert_column_headers_to_date_fmt(nar_df)

    tch_dates = set(get_month_date_cols(tch_df.columns))
    nar_dates = set(get_month_date_cols(nar_df.columns))
    if not tch_dates:
        raise SystemExit("No date columns found in the TCH sheet after normalization.")
    if not nar_dates:
        raise SystemExit("No date columns found in the NAR sheet after normalization.")

    all_dates = sort_date_cols(tch_dates | nar_dates)
    if not all_dates:
        raise SystemExit("No overlapping date columns detected between the two sheets.")

    tch_long = prepare_daily_long(tch_df, args.tch_site_col, all_dates, "TCH")
    nar_long = prepare_daily_long(nar_df, args.nar_site_col, all_dates, "NAR")
    if tch_long.empty and nar_long.empty:
        raise SystemExit("No site data available for analysis.")

    merged = pd.merge(
        tch_long,
        nar_long,
        on=["Site Key", "Date"],
        how="outer",
        suffixes=("_TCH", "_NAR"),
    )

    site_name_tch = merged.get("Site Name_TCH")
    site_name_nar = merged.get("Site Name_NAR")
    if site_name_tch is None:
        site_name_tch = pd.Series(index=merged.index, dtype="object")
    if site_name_nar is None:
        site_name_nar = pd.Series(index=merged.index, dtype="object")
    merged["Site Name"] = site_name_tch.combine_first(site_name_nar)

    if "Site Name_TCH" in merged:
        merged.drop(columns=["Site Name_TCH"], inplace=True)
    if "Site Name_NAR" in merged:
        merged.drop(columns=["Site Name_NAR"], inplace=True)

    order_map = {label: idx for idx, label in enumerate(all_dates)}
    merged["DateOrder"] = merged["Date"].map(order_map)

    merged.drop(columns=["Site Key"], inplace=True)
    merged.dropna(subset=["TCH", "NAR"], how="all", inplace=True)
    merged.dropna(subset=["Site Name"], how="any", inplace=True)

    merged["NAR - TCH"] = merged["NAR"] - merged["TCH"]

    merged.sort_values(
        by=["DateOrder", "NAR - TCH", "Site Name"],
        ascending=[False, False, True],
        inplace=True,
    )

    merged.drop(columns=["DateOrder"], inplace=True)
    merged["Date"] = merged["Date"].astype(str)
    numeric_cols = ["TCH", "NAR", "NAR - TCH"]
    merged[numeric_cols] = merged[numeric_cols].round(1)
    merged = merged[["Site Name", "Date", "TCH", "NAR", "NAR - TCH"]]

    output_path = build_output_path(outdir, args.outfile)
    write_gap_analysis(output_path, merged)
    print(f"✅ Gap analysis saved to: {output_path}")


if __name__ == "__main__":
    main()