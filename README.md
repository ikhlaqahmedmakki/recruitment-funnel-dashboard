# Recruitment Funnel Dashboard

## Overview
This repository provides an automated recruitment funnel analytics pipeline. It generates synthetic candidate lifecycle data, computes stage conversion rates across technical roles, and outputs a formatted Excel workbook complete with summary tables and embedded bar charts.

## Structure
- `scripts/build_dashboard.py`: Python script utilizing Pandas and OpenPyXL for data generation, KPI aggregation, and chart embedding.
- `recruitment_dashboard.xlsx`: Output workbook containing raw candidate records ("Data") and executive summary metrics with visual charts ("Dashboard").

## Usage
Run the dashboard generation script:
```bash
python scripts/build_dashboard.py
```
