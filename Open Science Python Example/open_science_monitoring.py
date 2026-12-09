#!/usr/bin/env python3
"""Turn UNESCO's published first-cycle counts into an accessible briefing chart."""
import argparse
import csv
from pathlib import Path
from xml.sax.saxutils import escape


REPORTING = "member_states_reporting_progress"
FRAMEWORK = "member_states_with_national_policy_or_legal_framework"
HERE = Path(__file__).resolve().parent


def read_counts(path):
    counts = {}
    with path.open(newline="", encoding="utf-8") as source:
        for row in csv.DictReader(source):
            metric = row["metric"]
            if metric in counts:
                raise ValueError(f"Duplicate metric: {metric}")
            counts[metric] = int(row["count"])

    if counts.keys() != {REPORTING, FRAMEWORK}:
        raise ValueError("Expected the reporting total and national-framework count")
    total, framework = counts[REPORTING], counts[FRAMEWORK]
    if total < 1 or not 0 <= framework <= total:
        raise ValueError("The framework count must be between zero and the reporting total")
    return total, framework


def chart(total, framework):
    unresolved = total - framework
    description = (
        f"{framework} of {total} reporting Member States had a national policy or legal "
        f"framework for open science. The aggregate update leaves the remaining {unresolved} "
        "unclassified between negative and missing responses."
    )
    lines = [
        '<svg xmlns="http://www.w3.org/2000/svg" width="900" height="305" viewBox="0 0 900 305" '
        'role="img" aria-labelledby="title description">',
        '<title id="title">National open science policy or legal framework</title>',
        f'<desc id="description">{escape(description)}</desc>',
        '<rect width="900" height="305" fill="#ffffff"/>',
        '<g font-family="DejaVu Sans" fill="#16293a">',
        '<text x="24" y="40" font-weight="bold" font-size="26">National open science policy or legal framework</text>',
        f'<text x="24" y="71" font-size="17">2025 reporting cycle · {total} Member States reported progress</text>',
    ]
    rows = (
        ("Framework identified", framework, "#17685c"),
        ("Status unspecified in aggregate update", unresolved, "#627387"),
    )
    for index, (label, count, colour) in enumerate(rows):
        y = 110 + index * 75
        share = count / total
        lines.extend((
            f'<text x="24" y="{y}" font-size="18">{label}</text>',
            f'<rect x="24" y="{y + 11}" width="700" height="24" rx="3" fill="#edf1f4"/>',
            f'<rect x="24" y="{y + 11}" width="{700 * share:.2f}" height="24" rx="3" fill="{colour}"/>',
            f'<text x="744" y="{y + 30}" font-weight="bold" font-size="18">{count} ({share:.0%})</text>',
        ))
    lines.extend((
        '<text x="24" y="256" font-size="15">Percentages use all reporting Member States as the denominator.</text>',
        '<text x="24" y="282" font-size="14">Source: UNESCO, 224 EX sector update, April 2026.</text>',
        '</g></svg>',
    ))
    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=HERE / "monitoring_counts.csv")
    parser.add_argument("--output", type=Path, default=HERE / "open_science_policy.svg")
    args = parser.parse_args()
    try:
        total, framework = read_counts(args.input)
    except (OSError, KeyError, ValueError) as error:
        parser.error(str(error))
    args.output.write_text(chart(total, framework), encoding="utf-8")
    print(f"Framework identified: {framework}/{total} ({framework / total:.1%})")
    print(f"Status unspecified in aggregate update: {total - framework}/{total}")
    print(f"Chart: {args.output}")


if __name__ == "__main__":
    main()
