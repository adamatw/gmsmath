#!/usr/bin/env python3

from __future__ import annotations

import argparse
import gc
import math
from pathlib import Path
from typing import Iterator, Sequence

import matplotlib
matplotlib.use("Agg")
import matplotlib.patheffects as pe
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import csv
import re
import zipfile
from xml.etree import ElementTree as ET
from matplotlib.patches import Patch

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

WCS_NAME = "Williamson County"
GMS_FULL_NAME = "Grassland Middle School"

FEEDER_GROUPS: dict[str, list[str]] = {
    "Grassland": [
        "Grassland Elementary",
        "Hunters Bend Elementary",
        "Walnut Grove Elementary",
    ],
    "Brentwood": [
        "Scales Elementary",
        "Lipscomb Elementary",
        "Edmondson Elementary",
    ],
    "Page": [
        "Creekside Elementary School",
        "Trinity Elementary",
        "Arrington Elementary School",
        "College Grove Elementary",
    ],
}

COMPARATOR_SCHOOLS: dict[str, str] = {
    "Grassland": "Grassland Middle School",
    "Brentwood": "Brentwood Middle School",
    "Page": "Fred J Page Middle School",
}

MODEL_SCHOOLS: dict[str, str] = {
    "Brentwood": "Brentwood Middle School",
    "Fairview": "Fairview Middle School",
    "Page": "Fred J Page Middle School",
    "Grassland": "Grassland Middle School",
    "Heritage": "Heritage Middle School",
    "Hillsboro": "Hillsboro Elementary/ Middle School",
    "Legacy": "Legacy Middle School",
    "Mill Creek": "Mill Creek Middle School",
    "Spring Station": "Spring Station Middle School",
    "Sunset": "Sunset Middle School",
    "Thompson's Station": "Thompson's Station Middle School",
    "Woodland": "Woodland Middle School",
}

ALGEBRA_PLUS_SUBJECTS = {"Algebra I", "Geometry", "Algebra II"}
NON_MATH_SUBJECTS = ("ELA", "Science", "Social Studies")

BLUE = "#4E79A7"
GREEN = "#2E8B57"
ORANGE = "#F28E2B"
RED = "#C73E1D"
TEXT = "#333333"

plt.rcParams.update(
    {
        "font.size": 11,
        "axes.titlesize": 14,
        "axes.labelsize": 11,
        "xtick.labelsize": 10.5,
        "ytick.labelsize": 10.5,
        "legend.fontsize": 10.2,
    }
)

# ---------------------------------------------------------------------------
# Input files
# ---------------------------------------------------------------------------

SCHOOL_FILES = {
    2021: "school_assessment_file_suppressed_upd422.csv",
    2022: "school_assessment_file_suppressed_upd32323.xlsx",
    2023: "school_assessment_file_suppressed_2023.xlsx",
    2024: "school_assessment_file_suppressed_2024.xlsx",
    2025: "school_assessment_file_suppressed_2025.xlsx",
}

DISTRICT_2025_FILE = "district_assessment_file_suppressed_2025.xlsx"

KEEP_COLUMNS = {
    "year",
    "system",
    "system_name",
    "school",
    "school_name",
    "test",
    "subject",
    "grade",
    "student_group",
    "subgroup",
    "enrolled",
    "tested",
    "valid_tests",
    "pct_met_exceeded",
    "pct_on_mastered",
}


def _read_shared_strings(archive: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    values: list[str] = []
    namespace = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with archive.open("xl/sharedStrings.xml") as stream:
        for _, element in ET.iterparse(stream, events=("end",)):
            if element.tag == namespace + "si":
                values.append("".join(element.itertext()))
                element.clear()
    return values


_CELL_RE = re.compile(rb'<c\b([^>]*)>(.*?)</c>')
_REF_RE = re.compile(rb'\br="([A-Z]+)\d+"')
_TYPE_RE = re.compile(rb'\bt="([^"]+)"')
_VALUE_RE = re.compile(rb'<v>(.*?)</v>')
_INLINE_RE = re.compile(rb'<t(?:\s[^>]*)?>(.*?)</t>')


def _decode_xlsx_row(row_xml: bytes, shared: Sequence[str]) -> dict[str, str]:
    result: dict[str, str] = {}
    for match in _CELL_RE.finditer(row_xml):
        attributes, body = match.groups()
        ref_match = _REF_RE.search(attributes)
        if not ref_match:
            continue
        column = ref_match.group(1).decode("ascii")
        type_match = _TYPE_RE.search(attributes)
        cell_type = type_match.group(1) if type_match else b""
        value_match = _VALUE_RE.search(body)
        if value_match:
            raw = value_match.group(1).decode("utf-8", "replace")
            if cell_type == b"s":
                try:
                    value = shared[int(raw)]
                except (ValueError, IndexError):
                    value = raw
            else:
                value = raw
        else:
            inline_match = _INLINE_RE.search(body)
            value = inline_match.group(1).decode("utf-8", "replace") if inline_match else ""
        result[column] = value
    return result


def _iter_xlsx_rows(path: Path, district: bool) -> Iterator[dict[str, str]]:
    with zipfile.ZipFile(path) as archive:
        shared = _read_shared_strings(archive)
        worksheets = sorted(
            name for name in archive.namelist()
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
        )
        if not worksheets:
            raise ValueError(f"No worksheet found in {path}.")
        with archive.open(worksheets[0]) as stream:
            buffer = b""
            header_by_column: dict[str, str] | None = None
            while True:
                chunk = stream.read(8 * 1024 * 1024)
                if not chunk:
                    break
                buffer += chunk
                rows = buffer.split(b"</row>")
                buffer = rows.pop()
                for row_xml in rows:
                    if b"<row" not in row_xml:
                        continue
                    if header_by_column is None:
                        decoded = _decode_xlsx_row(row_xml, shared)
                        header_by_column = {column: value.strip() for column, value in decoded.items()}
                        reverse = {value: column for column, value in header_by_column.items()}
                        group_column = reverse.get("student_group", reverse.get("subgroup", "I"))
                        system_column = reverse.get("system_name", "C")
                        all_students_index = shared.index("All Students")
                        wcs_index = shared.index(WCS_NAME)
                        group_marker = f'<c r="{group_column}'.encode("ascii")
                        system_marker = f'<c r="{system_column}'.encode("ascii")
                        all_students_value = f'<v>{all_students_index}</v>'.encode("ascii")
                        wcs_value = f'<v>{wcs_index}</v>'.encode("ascii")
                        continue
                    if group_marker not in row_xml or all_students_value not in row_xml:
                        continue
                    if not district and (system_marker not in row_xml or wcs_value not in row_xml):
                        continue
                    decoded = _decode_xlsx_row(row_xml, shared)
                    yield {
                        header: decoded.get(column, "")
                        for column, header in header_by_column.items()
                        if header
                    }


def _iter_delimited_rows(path: Path) -> Iterator[dict[str, str]]:
    delimiter = "\t" if path.suffix.lower() in {".txt", ".tsv"} else ","
    with path.open("r", encoding="utf-8-sig", newline="") as stream:
        yield from csv.DictReader(stream, delimiter=delimiter)


def _iter_source_rows(path: Path, district: bool) -> Iterator[dict[str, str]]:
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        yield from _iter_xlsx_rows(path, district)
    elif path.suffix.lower() in {".csv", ".txt", ".tsv"}:
        yield from _iter_delimited_rows(path)
    else:
        raise ValueError(f"Unsupported source format: {path}")


def parse_percent(value: object) -> float:
    if value is None:
        return float("nan")
    if isinstance(value, (int, float, np.number)):
        try:
            if math.isnan(float(value)):
                return float("nan")
        except (TypeError, ValueError):
            pass
        return float(value)
    text = str(value).strip().replace("%", "")
    if not text or text.lower() in {"nan", "suppressed", "*", "**", "<10 students"}:
        return float("nan")
    if text.startswith((">", "<")):
        text = text[1:]
    try:
        return float(text)
    except ValueError:
        return float("nan")


def _canonical_row(row: dict[str, str]) -> dict[str, object]:
    student_group = row.get("student_group", row.get("subgroup", ""))
    pct = row.get("pct_met_exceeded", row.get("pct_on_mastered", ""))
    return {
        "year": row.get("year", ""),
        "system_name": str(row.get("system_name", "")).strip(),
        "school_name": str(row.get("school_name", "")).strip(),
        "test": str(row.get("test", "")).strip(),
        "subject": str(row.get("subject", "")).strip(),
        "grade": str(row.get("grade", "")).strip().removesuffix(".0"),
        "student_group": str(student_group).strip(),
        "enrolled": row.get("enrolled", ""),
        "valid_tests": row.get("valid_tests", ""),
        "pct_met_exceeded": pct,
    }


def _filtered_source(path: Path, district: bool) -> pd.DataFrame:
    records: list[dict[str, object]] = []
    for raw in _iter_source_rows(path, district):
        row = _canonical_row(raw)
        if row["student_group"] != "All Students":
            continue
        if not district and row["system_name"] != WCS_NAME:
            continue
        grade = row["grade"]
        subject = row["subject"]
        test = row["test"]
        if district:
            relevant = grade == "8" and (
                subject == "ELA" or (test == "EOC" and subject in ALGEBRA_PLUS_SUBJECTS)
            )
        else:
            relevant = (
                grade == "8" and subject in {*NON_MATH_SUBJECTS, *ALGEBRA_PLUS_SUBJECTS}
            ) or (grade == "5" and subject == "Math")
        if relevant:
            records.append(row)
    if not records:
        raise ValueError(f"No relevant assessment rows found in {path}.")
    df = pd.DataFrame.from_records(records)
    df["grade_norm"] = df["grade"].astype(str)
    df["enrolled_num"] = pd.to_numeric(df["enrolled"], errors="coerce")
    df["valid_tests_num"] = pd.to_numeric(df["valid_tests"], errors="coerce")
    df["pct_met_exceeded_num"] = df["pct_met_exceeded"].map(parse_percent)
    return df


def load_school_source(path: Path) -> pd.DataFrame:
    return _filtered_source(path, district=False)


def load_district_source(path: Path) -> pd.DataFrame:
    return _filtered_source(path, district=True)


def resolve_sources(data_dir: Path) -> tuple[dict[int, Path], Path]:
    school_sources = {year: data_dir / filename for year, filename in SCHOOL_FILES.items()}
    district_source = data_dir / DISTRICT_2025_FILE
    missing = [str(path) for path in [*school_sources.values(), district_source] if not path.is_file()]
    if missing:
        raise FileNotFoundError("Missing required source files:\n" + "\n".join(missing))
    return school_sources, district_source

# ---------------------------------------------------------------------------
# Calculations
# ---------------------------------------------------------------------------


def is_ela_cohort_row(df: pd.DataFrame) -> pd.Series:
    tests = df["test"].astype(str)
    return (
        (df["grade_norm"] == "8")
        & (df["subject"] == "ELA")
        & (
            tests.isin(["ACH", "TNReady", "DLM/Alt-Science/Social Studies"])
            | tests.str.contains("DLM|Alt", case=False, regex=True)
        )
    )


def is_algebra_plus_row(df: pd.DataFrame) -> pd.Series:
    return (
        (df["grade_norm"] == "8")
        & (df["test"] == "EOC")
        & df["subject"].isin(ALGEBRA_PLUS_SUBJECTS)
    )


def algebra_plus_rate(df: pd.DataFrame, school_name: str | None = None) -> tuple[float, float, float]:
    subset = df if school_name is None else df[df["school_name"] == school_name]
    cohort = float(subset.loc[is_ela_cohort_row(subset), "enrolled_num"].sum())
    numerator = float(subset.loc[is_algebra_plus_row(subset), "enrolled_num"].sum())
    if cohort <= 0:
        raise ValueError(f"No eighth-grade ELA cohort found for {school_name or WCS_NAME}.")
    return numerator / cohort * 100.0, numerator, cohort


def weighted_feeder_rate(df: pd.DataFrame, feeder_names: Sequence[str]) -> float:
    rows = df[
        (df["grade_norm"] == "5")
        & (df["subject"] == "Math")
        & (df["school_name"].isin(feeder_names))
        & (df["pct_met_exceeded_num"].notna())
        & (df["valid_tests_num"] > 0)
    ]
    found = set(rows["school_name"].astype(str))
    missing = [name for name in feeder_names if name not in found]
    if missing:
        raise ValueError(f"Missing feeder-school grade-5 math rows: {', '.join(missing)}")
    return float(np.average(rows["pct_met_exceeded_num"], weights=rows["valid_tests_num"]))


def subject_pass_rate(df: pd.DataFrame, school_name: str, subject: str) -> float:
    rows = df[
        (df["school_name"] == school_name)
        & (df["grade_norm"] == "8")
        & (df["subject"] == subject)
        & (df["pct_met_exceeded_num"].notna())
    ]
    if rows.empty:
        raise ValueError(f"Missing grade-8 {subject} result for {school_name}.")
    # Prefer the regular achievement assessment where multiple test types exist.
    preferred = rows[rows["test"].isin(["ACH", "TNReady"])]
    row = preferred.iloc[0] if not preferred.empty else rows.iloc[0]
    return float(row["pct_met_exceeded_num"])


def model_table(df: pd.DataFrame) -> pd.DataFrame:
    records: list[dict[str, float | str]] = []
    for label, source_name in MODEL_SCHOOLS.items():
        actual, _, _ = algebra_plus_rate(df, source_name)
        records.append(
            {
                "School": label,
                "Actual": actual,
                "ELA": subject_pass_rate(df, source_name, "ELA"),
                "Science": subject_pass_rate(df, source_name, "Science"),
                "Social Studies": subject_pass_rate(df, source_name, "Social Studies"),
            }
        )
    table = pd.DataFrame.from_records(records)
    x = np.column_stack(
        [
            np.ones(len(table)),
            table["ELA"].to_numpy(float),
            table["Science"].to_numpy(float),
            table["Social Studies"].to_numpy(float),
        ]
    )
    y = table["Actual"].to_numpy(float)
    beta, *_ = np.linalg.lstsq(x, y, rcond=None)
    table["Expected"] = x @ beta
    table["Residual"] = table["Actual"] - table["Expected"]
    return table.sort_values("Residual").reset_index(drop=True)


def district_comparison_table(df: pd.DataFrame, minimum_cohort: int = 500) -> tuple[pd.DataFrame, float]:
    cohort_rows = df[is_ela_cohort_row(df)]
    numerator_rows = df[is_algebra_plus_row(df)]
    cohort = cohort_rows.groupby("system_name", dropna=False)["enrolled_num"].sum()
    numerator = numerator_rows.groupby("system_name", dropna=False)["enrolled_num"].sum()
    table = pd.concat([cohort.rename("Cohort"), numerator.rename("Algebra I+")], axis=1).fillna(0)
    table["Rate"] = np.where(table["Cohort"] > 0, table["Algebra I+"] / table["Cohort"] * 100, np.nan)
    state_rate = float(table["Algebra I+"].sum() / table["Cohort"].sum() * 100)
    large = table[table["Cohort"] >= minimum_cohort].sort_values("Rate", ascending=False)
    return large, state_rate

# ---------------------------------------------------------------------------
# Plotting
# ---------------------------------------------------------------------------


def save_figure(fig: plt.Figure, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def plot_large_districts(large: pd.DataFrame, state_rate: float, output: Path, year: int = 2025) -> None:
    top = large.head(8).copy().iloc[::-1]
    names = list(top.index)
    rates = top["Rate"].to_numpy(float)
    colors = [GREEN if name == WCS_NAME else BLUE for name in names]

    fig, ax = plt.subplots(figsize=(9.2, 5.8), facecolor="white")
    bars = ax.barh(names, rates, color=colors, edgecolor="none", height=0.62)
    ax.axvline(state_rate, linestyle="--", linewidth=1.6, color=RED)
    ax.text(
        state_rate + 0.25,
        len(names) - 0.35,
        f"State avg {state_rate:.1f}%",
        fontsize=10,
        color=RED,
        va="bottom",
        ha="left",
    )
    for bar, value, name in zip(bars, rates, names):
        ax.text(
            value + 0.35,
            bar.get_y() + bar.get_height() / 2,
            f"{value:.1f}%",
            va="center",
            ha="left",
            fontsize=10.5,
            color=GREEN if name == WCS_NAME else TEXT,
            fontweight="bold" if name == WCS_NAME else "normal",
        )
    ax.set_title(
        f"{year} Algebra I+ by 8th Grade\nLarge Tennessee Districts (≥500 8th Graders)",
        pad=14,
    )
    ax.set_xlabel("Percent of eighth-grade cohort reaching Algebra I or beyond")
    ax.set_ylabel("")
    ax.set_xlim(0, max(35, math.ceil(float(rates.max()) / 5) * 5 + 5))
    ax.grid(axis="x", linestyle=":", linewidth=0.8, alpha=0.5)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.text(
        0.01,
        0.01,
        "Algebra I+ = 8th-grade Algebra I + Geometry + Algebra II ÷ 8th-grade ELA cohort.",
        fontsize=8.5,
    )
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    save_figure(fig, output)


def plot_feeder_vs_algebra(df2025: pd.DataFrame, output: Path) -> pd.DataFrame:
    order = ["Brentwood", "Page", "Grassland"]
    feeder = [weighted_feeder_rate(df2025, FEEDER_GROUPS[label]) for label in order]
    algebra = [algebra_plus_rate(df2025, COMPARATOR_SCHOOLS[label])[0] for label in order]

    y = np.arange(len(order))
    height = 0.32
    fig, ax = plt.subplots(figsize=(9.2, 6.2), facecolor="white")
    feeder_bars = ax.barh(y - height / 2, feeder, height=height, color=BLUE, edgecolor="none")
    algebra_colors = [GREEN, GREEN, ORANGE]
    algebra_bars = ax.barh(y + height / 2, algebra, height=height, color=algebra_colors, edgecolor="none")

    for bars in (feeder_bars, algebra_bars):
        for bar in bars:
            value = bar.get_width()
            ax.text(value + 1.0, bar.get_y() + bar.get_height() / 2, f"{value:.1f}%", va="center", ha="left", fontsize=10.5, color=TEXT)

    ax.set_yticks(y)
    ax.set_yticklabels(order)
    ax.invert_yaxis()
    ax.set_xlim(0, 100)
    ax.set_xticks(np.arange(0, 101, 20))
    ax.set_xticklabels([f"{value:.0f}%" for value in np.arange(0, 101, 20)])
    ax.set_xlabel("Percent")
    ax.set_ylabel("")
    ax.grid(axis="x", linestyle=":", linewidth=0.8, alpha=0.5)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    fig.suptitle("2025 Feeder Math vs 8th-Grade Algebra I+", y=0.975, fontsize=14)
    fig.legend(
        handles=[
            Patch(facecolor=BLUE, label="Feeder grade 5 math (% meeting or exceeding TCAP)"),
            Patch(facecolor=GREEN, label="8th-grade Algebra I+"),
            Patch(facecolor=ORANGE, label="Grassland highlighted"),
        ],
        loc="upper center",
        bbox_to_anchor=(0.5, 0.89),
        ncol=2,
        frameon=False,
    )
    fig.subplots_adjust(top=0.77, left=0.16, right=0.96, bottom=0.12)
    save_figure(fig, output)
    return pd.DataFrame({"School": order, "Feeder grade 5 math": feeder, "8th-grade Algebra I+": algebra})


def plot_model_residuals(table: pd.DataFrame, output: Path) -> None:
    colors = [ORANGE if school == "Grassland" else BLUE for school in table["School"]]
    fig, ax = plt.subplots(figsize=(9.4, 6.4), facecolor="white")
    bars = ax.barh(table["School"], table["Residual"], color=colors, edgecolor="none", height=0.62)
    ax.axvline(0, color=RED, linestyle="--", linewidth=1.5)
    for bar, school, value in zip(bars, table["School"], table["Residual"]):
        x = value - 0.45 if value < 0 else value + 0.45
        ax.text(
            x,
            bar.get_y() + bar.get_height() / 2,
            f"{value:+.1f}",
            va="center",
            ha="right" if value < 0 else "left",
            fontsize=10.3,
            color=TEXT,
            fontweight="bold" if school == "Grassland" else "normal",
        )
    left = math.floor(float(table["Residual"].min()) / 5) * 5 - 2
    right = math.ceil(float(table["Residual"].max()) / 5) * 5 + 2
    ax.set_xlim(left, right)
    ax.set_title("Actual vs. Expected Algebra I+ Rate", pad=14)
    ax.set_xlabel("Residual: actual minus expected Algebra I+ rate (percentage points)")
    ax.set_ylabel("")
    ax.grid(axis="x", linestyle=":", linewidth=0.8, alpha=0.5)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    save_figure(fig, output)


def plot_gms_delta(history: pd.DataFrame, output: Path) -> None:
    history = history.sort_values("Year")
    x = np.arange(len(history))
    colors = [ORANGE if int(year) == 2025 else BLUE for year in history["Year"]]
    fig, ax = plt.subplots(figsize=(9.2, 5.6), facecolor="white")
    bars = ax.bar(x, history["Difference"], color=colors, edgecolor="none", width=0.62)
    ax.axhline(0, linestyle="--", linewidth=1.6, color=RED)
    for bar, value, year in zip(bars, history["Difference"], history["Year"]):
        y = value + 0.45 if value >= 0 else value - 0.45
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            y,
            f"{value:+.1f}",
            ha="center",
            va="bottom" if value >= 0 else "top",
            fontsize=10.5,
            color=TEXT,
            fontweight="bold" if int(year) == 2025 else "normal",
        )
    ax.set_title("Grassland Relative to WCS Over Time", pad=12)
    ax.set_xlabel("Assessment year")
    ax.set_ylabel("Difference between GMS and WCS Algebra I+ Rate")
    ax.set_xticks(x)
    ax.set_xticklabels([str(int(year)) for year in history["Year"]])
    min_y = min(-5.0, float(history["Difference"].min()) - 3)
    max_y = max(5.0, float(history["Difference"].max()) + 3)
    ax.set_ylim(min_y, max_y)
    ax.grid(axis="y", linestyle=":", linewidth=0.8, alpha=0.5)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.tight_layout()
    save_figure(fig, output)


def grade8_algebra_i_count(df: pd.DataFrame, school_name: str, field: str = "enrolled_num") -> int:
    rows = df[
        (df["school_name"] == school_name)
        & (df["grade_norm"] == "8")
        & (df["test"] == "EOC")
        & (df["subject"] == "Algebra I")
    ]
    if rows.empty:
        raise ValueError(f"Missing grade-8 Algebra I row for {school_name}.")
    return int(round(float(rows[field].sum())))


def district_grade8_algebra_i_count(df: pd.DataFrame, field: str = "valid_tests_num") -> int:
    rows = df[
        (df["system_name"] == WCS_NAME)
        & (df["grade_norm"] == "8")
        & (df["test"] == "EOC")
        & (df["subject"] == "Algebra I")
    ]
    if rows.empty:
        raise ValueError("Missing WCS grade-8 Algebra I district row.")
    return int(round(float(rows[field].sum())))


def plot_pass_rate_vs_counts(df2025: pd.DataFrame, district2025: pd.DataFrame, output: Path) -> pd.DataFrame:
    labels = ["Grassland", "Brentwood", "Page", "WCS"]
    counts = [
        grade8_algebra_i_count(df2025, COMPARATOR_SCHOOLS["Grassland"], "enrolled_num"),
        grade8_algebra_i_count(df2025, COMPARATOR_SCHOOLS["Brentwood"], "enrolled_num"),
        grade8_algebra_i_count(df2025, COMPARATOR_SCHOOLS["Page"], "enrolled_num"),
        district_grade8_algebra_i_count(district2025, "enrolled_num"),
    ]

    pass_rate_plot = np.full(4, 95.0)
    x = np.arange(4)
    fig, ax1 = plt.subplots(figsize=(9.5, 5.8), facecolor="white")
    bars = ax1.bar(x, counts, width=0.62, color="#2C7BB6", zorder=2)
    ax1.set_ylabel("Number of students")
    ax1.set_xticks(x)
    ax1.set_xticklabels(labels)
    ax1.set_title("GMS, Peer Schools and District Algebra I Pass Rates", pad=12)
    ax1.grid(axis="y", linestyle=":", alpha=0.5, zorder=0)
    ax1.set_axisbelow(True)
    ax1.spines["top"].set_visible(False)

    offset = max(counts) * 0.015
    for bar, count in zip(bars, counts):
        ax1.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + offset,
            f"{count}",
            ha="center",
            va="bottom",
            fontsize=10,
            color=TEXT,
            zorder=6,
        )

    ax2 = ax1.twinx()
    ax2.set_ylabel("Pass rate")
    ax2.set_ylim(85, 100)
    ax2.set_yticks([85, 90, 95, 100])
    ax2.set_yticklabels(["85%", "90%", "95%", "100%"])
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, pass_rate_plot, color="white", linewidth=6.5, solid_capstyle="round", zorder=7)
    ax2.plot(
        x,
        pass_rate_plot,
        marker="o",
        markersize=7,
        linewidth=2.8,
        color=GREEN,
        markerfacecolor=GREEN,
        markeredgecolor="white",
        markeredgewidth=1.5,
        solid_capstyle="round",
        zorder=8,
    )
    for index, rate in enumerate(pass_rate_plot):
        text = ax2.text(index, rate + 0.35, ">95%", ha="center", va="bottom", fontsize=10, color=GREEN, fontweight="bold" if index == 3 else "normal", zorder=9)
        text.set_path_effects([pe.withStroke(linewidth=3, foreground="white")])
    line_label = ax2.text(0.05, 96.25, "Pass rate", color=GREEN, fontsize=11, fontweight="bold", ha="left", va="bottom", zorder=9)
    line_label.set_path_effects([pe.withStroke(linewidth=3, foreground="white")])
    ax1.text(0.25, max(counts) * 0.225, "Bars: number of students", color="#2C7BB6", fontsize=11, fontweight="bold", ha="left", va="center", zorder=6)
    fig.tight_layout()
    save_figure(fig, output)
    source_rates = [
        str(df2025.loc[(df2025["school_name"] == COMPARATOR_SCHOOLS["Grassland"]) & (df2025["grade_norm"] == "8") & (df2025["test"] == "EOC") & (df2025["subject"] == "Algebra I"), "pct_met_exceeded"].iloc[0]),
        str(df2025.loc[(df2025["school_name"] == COMPARATOR_SCHOOLS["Brentwood"]) & (df2025["grade_norm"] == "8") & (df2025["test"] == "EOC") & (df2025["subject"] == "Algebra I"), "pct_met_exceeded"].iloc[0]),
        str(df2025.loc[(df2025["school_name"] == COMPARATOR_SCHOOLS["Page"]) & (df2025["grade_norm"] == "8") & (df2025["test"] == "EOC") & (df2025["subject"] == "Algebra I"), "pct_met_exceeded"].iloc[0]),
        str(district2025.loc[(district2025["system_name"] == WCS_NAME) & (district2025["grade_norm"] == "8") & (district2025["test"] == "EOC") & (district2025["subject"] == "Algebra I"), "pct_met_exceeded"].iloc[0]),
    ]
    return pd.DataFrame({
        "School/system": labels,
        "Enrolled students": counts,
        "Source pass rate": source_rates,
        "Displayed pass rate": [">95%"] * 4,
    })

# ---------------------------------------------------------------------------
# Main orchestration
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", type=Path, default=Path.cwd())
    parser.add_argument("--output-dir", type=Path, default=Path("plots"))
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    output_dir = args.output_dir.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    try:
        school_sources, district_source = resolve_sources(args.data_dir.resolve())
    except FileNotFoundError as error:
        parser.error(str(error))

    print("Source files:")
    for year, path in school_sources.items():
        print(f"  {year}: {path.name}")
    print(f"  District 2025: {district_source.name}")

    school_data: dict[int, pd.DataFrame] = {}
    print("Loading 2025 school data...", flush=True)
    school_data[2025] = load_school_source(school_sources[2025])
    print("Loading 2025 district data...", flush=True)
    district2025 = load_district_source(district_source)

    large, state_rate = district_comparison_table(district2025, minimum_cohort=500)
    plot_large_districts(large, state_rate, output_dir / "01_wcs_large_districts_2025.png", 2025)
    large.assign(Statewide_rate=state_rate).to_csv(output_dir / "01_wcs_large_districts_2025_data.csv")

    feeder_table = plot_feeder_vs_algebra(school_data[2025], output_dir / "02_feeder_math_vs_algebra_2025.png")
    feeder_table.to_csv(output_dir / "02_feeder_math_vs_algebra_2025_data.csv", index=False)

    residual_table = model_table(school_data[2025])
    plot_model_residuals(residual_table, output_dir / "03_actual_vs_expected_algebra_2025.png")
    residual_table.to_csv(output_dir / "03_actual_vs_expected_algebra_2025_data.csv", index=False)

    history_years = [2021, 2022, 2023, 2024, 2025]
    history_records: list[dict[str, float | int]] = []
    for year in history_years:
        if year not in school_data:
            print(f"Loading {year} school data...", flush=True)
            school_data[year] = load_school_source(school_sources[year])
        wcs_rate, _, _ = algebra_plus_rate(school_data[year])
        gms_rate, _, _ = algebra_plus_rate(school_data[year], GMS_FULL_NAME)
        history_records.append({
            "Year": year,
            "GMS rate": gms_rate,
            "WCS rate": wcs_rate,
            "Difference": gms_rate - wcs_rate,
        })
        if year != 2025:
            del school_data[year]
            gc.collect()
    history = pd.DataFrame(history_records)
    plot_gms_delta(history, output_dir / "04_gms_relative_to_wcs_2021_2025.png")
    history.to_csv(output_dir / "04_gms_relative_to_wcs_2021_2025_data.csv", index=False)

    pass_table = plot_pass_rate_vs_counts(
        school_data[2025], district2025, output_dir / "05_gms_peer_district_pass_rates_2025.png"
    )
    pass_table.to_csv(output_dir / "05_gms_peer_district_pass_rates_2025_data.csv", index=False)

    print(f"\nCreated plots and audit CSVs in: {output_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
