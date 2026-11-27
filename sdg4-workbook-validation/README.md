# SDG 4.1.2 workbook validation

This Python example downloads published education completion rates for Brazil and Colombia from the [UN Statistics Division SDG API](https://unstats.un.org/sdgapi/swagger/). It creates simplified country workbooks, reads them back, validates the records, and consolidates the results into an Excel review workbook. The source rates are published observations. The script calculates review statistics from those rates.

## Run the example

Use Python 3.10 or later and install the dependency in your environment.

```bash
python -m pip install openpyxl
python education_data_example.py --countries 76 170 --start 2018 --end 2023
```

Each run creates a new directory under `education_example_output/` with the raw JSON responses, country workbooks, and consolidated workbook.

## Generated tables

The [consolidated workbook](example_output/education_review.xlsx) contains validated rates, female-minus-male gaps, annual changes, country-year coverage, and a quality-control log. The country workbooks are available for [Brazil](example_output/country_76.xlsx) and [Colombia](example_output/country_170.xlsx).

The included run produced 1,944 validated rates, 648 female-minus-male gaps, and 1,620 year-to-year changes. The quality-control log recorded zero issues for these inputs.

The following rows are from the workbook for national primary completion in the lowest wealth quintile. Differences are in percentage points (pp).

| Country | Female rate, 2023 (%) | Male rate, 2023 (%) | Female minus male (pp) | Female change, 2022–2023 (pp) |
| --- | ---: | ---: | ---: | ---: |
| Brazil | 96.5 | 94.0 | +2.5 | −0.8 |
| Colombia | 94.2 | 88.6 | +5.6 | +1.5 |
