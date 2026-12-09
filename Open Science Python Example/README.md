# Open science monitoring example

This Python example turns a published UNESCO count into a chart and a discussion prompt for a regional dialogue.

## Run

Use Python 3.10 or later. The script uses the standard library and runs offline. Run this from the example folder.

```bash
python3 open_science_monitoring.py
```

The script reads `monitoring_counts.csv`, checks that the counts are consistent, and regenerates `open_science_policy.svg`.

## What the chart shows

UNESCO's April 2026 update reports that 81 Member States reported progress in the first cycle and that 38 had a national open science policy or legal framework. That is about 47% of reporting Member States. The other 43 are the arithmetic remainder. The published aggregate update gives no breakdown of this remainder by negative and missing answers. The chart keeps their status unspecified. The denominator is all reporting Member States, and the share measures how many had a framework identified in the update. A reported framework also tells us little about implementation on its own. [UNESCO Executive Board sector update, April 2026, page 8](https://www.unesco.org/sites/default/files/medias/fichiers/2026/04/Update%20Sectors%20224%20EX%20Rev.pdf#page=8)

## Use in a regional dialogue

Ask participants which institutions are responsible for putting their frameworks into practice, what resources they have, and how they track progress. Before preparing regional shares, check the question-level data and coding guidance to distinguish explicit negative answers from unanswered items and show the reporting coverage for each region. [UNESCO first-cycle dataset](https://doi.org/10.5281/zenodo.22009984)
