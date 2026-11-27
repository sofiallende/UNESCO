#!/usr/bin/env python3
"""Public-data demonstration of an education survey review workflow.

Download published SDG 4.1.2 completion rates, write one demonstration Excel
workbook per country, read the workbooks back, validate observations, and produce
a consolidated review workbook. The source rates are already calculated by the
data providers. The differences reported here are illustrative review statistics.

Requires Python 3.10+ and openpyxl. Run:
    python3 education_data_example.py
    python3 education_data_example.py --countries 76 170 --start 2018 --end 2023

Output goes into a new run directory below education_example_output. The input
workbooks are simplified examples for this demonstration.
"""

# %% Configuration
import argparse
from collections import defaultdict
from datetime import datetime, timezone
from itertools import pairwise
import json
import math
from pathlib import Path
from tempfile import mkdtemp
from urllib.error import URLError
from urllib.parse import urlencode
from urllib.request import urlopen

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


API = "https://unstats.un.org/SDGAPI/v1/sdg/Series/Data"
SERIES = "SE_TOT_CPLR"
DIMENSIONS = {
    "level": "Education level", "location": "Location", "wealth": "Quantile",
    "reporting_type": "Reporting Type", "sex": "Sex",
}
STRATUM = ("country_code", "level", "location", "wealth", "reporting_type", "nature")
FIELDS = (
    "country_code", "country", "year", "level", "location", "wealth",
    "reporting_type", "nature", "sex", "unit", "completion_rate_pct", "source",
)


# %% Download and archive the source data
def download_country_year(country, year, raw_dir):
    params = {
        "seriesCode": SERIES, "areaCode": country,
        "timePeriodStart": year, "pageSize": 500,
    }
    observations = []
    page = 1
    while True:
        url = f"{API}?{urlencode(dict(params, page=page))}"
        with urlopen(url, timeout=30) as response:
            payload = json.load(response)
        archive = {
            "url": url, "downloaded_utc": datetime.now(timezone.utc).isoformat(),
            "response": payload,
        }
        (raw_dir / f"{country}_{year}_page_{page}.json").write_text(
            json.dumps(archive, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        if payload["totalPages"] and payload["pageNumber"] != page:
            raise ValueError(f"Unexpected page number in the response for {country}")
        for row in payload["data"]:
            if int(row["geoAreaCode"]) != country or row["series"] != SERIES:
                raise ValueError(f"Unexpected country or series in the response for {country}")
            if row["timePeriodStart"] != year:
                raise ValueError(f"Unexpected year in the response for {country}")
            dimensions = row["dimensions"]
            unexpected = set(dimensions) - set(DIMENSIONS.values())
            if unexpected:
                raise ValueError(f"Unmapped dimensions for {country}: {sorted(unexpected)}")
            attributes = row["attributes"]
            observation = {
                "country_code": country, "country": row["geoAreaName"],
                "year": row["timePeriodStart"], "nature": attributes.get("Nature"),
                "unit": attributes.get("Units"), "completion_rate_pct": row["value"],
                "source": row["source"],
            }
            observation.update({key: dimensions.get(label) for key, label in DIMENSIONS.items()})
            observations.append(observation)
        if page >= payload["totalPages"]:
            return observations
        page += 1


def add_sheet(book, title, fields, rows):
    sheet = book.create_sheet(title)
    sheet.append(fields)
    for row in rows:
        sheet.append([row.get(field) for field in fields])
        # Treat external text as literal text, including values starting with "=".
        for cell in sheet[sheet.max_row]:
            if cell.data_type == "f":
                cell.data_type = "s"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for index, field in enumerate(fields, 1):
        width = 55 if field in {"source", "detail"} else max(15, len(field) + 2)
        sheet.column_dimensions[get_column_letter(index)].width = width


# %% Read, validate and consolidate the country workbooks
def read_country(path, country, start, end):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        cells = workbook["Completion rates"].values
        if tuple(next(cells, ())) != FIELDS:
            raise ValueError(f"Unexpected column layout in {path.name}")
        rows = []
        issues = []
        groups = defaultdict(list)

        def flag(line, check, detail):
            issues.append(dict(country_code=country, workbook=path.name,
                               row=line, check=check, detail=detail))

        for line, values in enumerate(cells, 2):
            row = dict(zip(FIELDS, values))
            year = row["year"]
            if row["country_code"] != country or type(year) is not int or not start <= year <= end:
                flag(line, "country_or_year", "Unexpected country code or year")
                continue
            if row["unit"] != "PERCENT" or any(not row[field] for field in (*STRATUM, "sex")):
                flag(line, "unit_or_dimensions", "Expected percentage units and complete dimensions")
                continue
            key = tuple(row[field] for field in (*STRATUM, "year", "sex"))
            groups[key].append(line)
            if row["completion_rate_pct"] in (None, ""):
                flag(line, "missing_rate", "Blank completion rate")
                continue
            try:
                rate = float(row["completion_rate_pct"])
            except (TypeError, ValueError):
                flag(line, "invalid_rate", f"Non-numeric rate: {row['completion_rate_pct']!r}")
                continue
            if not math.isfinite(rate) or not 0 <= rate <= 100:
                flag(line, "invalid_rate", "Completion rate must be between 0 and 100")
                continue
            rows.append((key, dict(row, completion_rate_pct=rate)))

        for lines in groups.values():
            if len(lines) > 1:
                for line in lines:
                    flag(line, "duplicate_key", f"Matching keys on rows {lines}; all excluded")
        return [row for key, row in rows if len(groups[key]) == 1], issues
    finally:
        workbook.close()


# %% Calculate review statistics
def calculate_review(rows):
    by_year = defaultdict(dict)
    by_sex = defaultdict(list)
    for row in rows:
        stratum = tuple(row[field] for field in STRATUM)
        by_year[(*stratum, row["year"])][row["sex"]] = row
        by_sex[(*stratum, row["sex"])].append(row)

    gaps = []
    for key, group in sorted(by_year.items()):
        if {"FEMALE", "MALE"} <= group.keys():
            female, male = group["FEMALE"], group["MALE"]
            if female["source"] != male["source"]:
                continue
            f, m = female["completion_rate_pct"], male["completion_rate_pct"]
            gaps.append(dict(zip((*STRATUM, "year"), key), country=female["country"],
                             female_pct=f, male_pct=m, female_minus_male_pp=round(f - m, 6),
                             source=female["source"]))

    changes = []
    for group in by_sex.values():
        for previous, current in pairwise(sorted(group, key=lambda row: row["year"])):
            if current["year"] - previous["year"] == 1:
                change = current["completion_rate_pct"] - previous["completion_rate_pct"]
                changes.append(dict(current, previous_year=previous["year"],
                                    previous_rate_pct=previous["completion_rate_pct"],
                                    change_pp=round(change, 6), previous_source=previous["source"]))
    return gaps, changes


# %% Generate the country review workbook
def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--countries", type=int, nargs="+", default=[76, 170],
                        help="UN M49 country codes (default: Brazil and Colombia)")
    parser.add_argument("--start", type=int, default=2018)
    parser.add_argument("--end", type=int, default=2023)
    parser.add_argument("--output-dir", type=Path,
                        default=Path(__file__).resolve().parent / "education_example_output")
    args = parser.parse_args()
    if args.start > args.end:
        parser.error("--start must be no later than --end")
    args.output_dir.mkdir(parents=True, exist_ok=True)
    run_dir = Path(mkdtemp(prefix="run_", dir=args.output_dir))
    print(f"Run directory: {run_dir}", flush=True)
    raw_dir = run_dir / "raw"
    raw_dir.mkdir()
    rows, issues, coverage = [], [], []
    for country in dict.fromkeys(args.countries):
        observations = []
        # Series/Data treats timePeriodStart as an exact-year filter.
        for year in range(args.start, args.end + 1):
            observations.extend(download_country_year(country, year, raw_dir))
        input_book = Workbook()
        input_book.remove(input_book.active)
        add_sheet(input_book, "Completion rates", FIELDS, observations)
        path = run_dir / f"country_{country}.xlsx"
        input_book.save(path)

        accepted, flagged = read_country(path, country, args.start, args.end)
        rows.extend(accepted)
        issues.extend(flagged)
        for year in range(args.start, args.end + 1):
            count = sum(row["year"] == year for row in accepted)
            coverage.append(dict(country_code=country, year=year, accepted_rows=count))

    gaps, changes = calculate_review(rows)
    book = Workbook()
    book.active.title = "Read me"
    for line in [
        "SDG 4.1.2 | Demonstration country review", API, f"Series: {SERIES}",
        "Published completion rates are in percent. Derived differences are in percentage points.",
        "Comparisons match education level, location, wealth, reporting type and data nature.",
        "Female-minus-male gaps require both rates from the same named source.",
        "Annual changes use adjacent years only. Review both source fields for possible survey breaks.",
        "Coverage counts valid records. Zero records indicate missing coverage, never a zero rate.",
        "A missing or rejected observation is never imputed. See the raw responses and QC sheet.",
    ]:
        book.active.append([line])
    book.active.column_dimensions["A"].width = 105
    add_sheet(book, "Validated rates", FIELDS, rows)
    add_sheet(book, "Female minus male", (*STRATUM, "country", "year", "female_pct",
              "male_pct", "female_minus_male_pp", "source"), gaps)
    add_sheet(book, "Annual change", (*FIELDS, "previous_year", "previous_rate_pct",
              "change_pp", "previous_source"), changes)
    add_sheet(book, "Coverage", ("country_code", "year", "accepted_rows"), coverage)
    add_sheet(book, "QC issues", ("country_code", "workbook", "row", "check", "detail"), issues)
    book.save(run_dir / "education_review.xlsx")
    print(f"{len(rows)} validated rates, {len(gaps)} sex gaps, "
          f"{len(changes)} annual changes, {len(issues)} QC issues")


if __name__ == "__main__":
    try:
        main()
    except (URLError, ValueError, KeyError, OSError) as error:
        raise SystemExit(f"Education data example failed: {error}") from error
