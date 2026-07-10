# Contractor Performance & Bonus Dashboard

An Excel analytics dashboard built to automate a monthly performance incentive scheme, developed as part of my role as a Data Analyst and rebuilt here with fully synthetic data for public sharing.

## Why I built this

At work, our team runs a monthly incentive scheme for a group of Contractors ("RNIs"), scored across several weighted categories - claims restored, betterment income, private clean revenue, and a few others. Before this dashboard existed, working out the monthly rankings meant manually pulling numbers together from a raw claims export - slow, easy to get wrong, and needing redoing from scratch every month.

I built this to solve that properly: one dashboard that takes a raw data export, cleans it, calculates every category automatically, and produces a ranked leaderboard - plus a full statistical breakdown of what's actually driving performance, which became the analytical centrepiece of one of my apprenticeship case studies.

## What it does

- **Cleans and prepares raw claims data** - type casting, handling blanks and inconsistent formats, deriving fields like claim lifecycle duration and invoice outlier flags
- **Calculates descriptive statistics** per rep (mean, median, standard deviation, min/max invoice value)
- **Builds a frequency distribution** of invoice values, showing how skewed claim costs are in practice
- **Runs a correlation matrix** across invoice value, claim duration, excess amount, and rooms affected, to test whether any single factor really drives cost (spoiler: none of them strongly do)
- **Forecasts monthly claim volume and value** using Excel's `FORECAST.ETS`, so a quiet month can be checked against the expected trend rather than reacted to in isolation
- **Scores and ranks every rep automatically** each month via a weighted points system, spread across a quarterly and full-history view

## How it works

The dashboard is built entirely from native Excel formulas - no VBA or macros. The main moving parts:

- **`RNI Bonus Data`** - the raw (in this case, synthetic) claims export, one row per claim
- **`OVERVIEW` / `OVERVIEW (FULL)` / `By QTR` / `By QTR(Full)`** - monthly and quarterly rollups, built with `SORT`, `UNIQUE`, and spilled dynamic array formulas so the rep list and date columns regenerate automatically as new data is added, rather than needing manual upkeep
- **`STATS`** - per-rep aggregates (counts, sums, rates) that feed into scoring
- **`Bonus`** - the final weighted scoring table and overall ranking
- **`Sheet1`** - the statistical analysis layer: descriptive stats, frequency distribution, correlation matrix, and the time-series forecast

Because it leans on dynamic array formulas (`SORT`, `UNIQUE`, spilled ranges), it needs **Excel 365** to calculate correctly - it won't fully recalculate in older Excel versions or in other spreadsheet software like Google Sheets or LibreOffice Calc.

## How I've anonymised it

The real version of this dashboard runs on live claims data from my employer, which obviously can't be shared publicly. Everything in this repo has been rebuilt from scratch using a synthetic data generator I wrote in Python, designed to preserve the real dataset's structure and statistical behaviour while containing zero real information:

- **Every company name is fictional** - real insurers, suppliers, and claims handlers have all been replaced with made-up equivalents, in the same proportions as the real data (so the relative claim volumes and dashboard shape still look realistic)
- **Every customer name, postcode, and reference number is randomly generated** - none of it maps back to a real person or claim
- **Financial values are regenerated with random variation** rather than copied from real figures, while preserving the real relationships between them (so VAT, gross, and invoice totals still relate to each other sensibly)
- **Dates are compressed into a recent time window** while keeping each claim's realistic processing duration intact
- **Categorical patterns** (claim types, statuses, perils, outcomes) are sampled from the real data's actual frequency distribution, so the dashboard's charts and stats reflect a realistic spread rather than made-up guesses

The result is a dataset that *behaves* like the real thing statistically, without containing anything real.

## Using this yourself

Open `RNI_Bonus_Stats_portfolio.xlsx` in Excel 365 (desktop or web) and let it recalculate. Worth starting with the `OVERVIEW` and `Bonus` sheets to see the headline output, then `Sheet1` for the underlying statistical analysis.

## Skills demonstrated

Excel dynamic arrays · Power Query · descriptive & inferential statistics · correlation analysis · time-series forecasting · dashboard design · data anonymisation · Python (synthetic data generation)

---

Part of my data science portfolio: [datascienceportfol.io/jmeforward](https://datascienceportfol.io/jmeforward)
