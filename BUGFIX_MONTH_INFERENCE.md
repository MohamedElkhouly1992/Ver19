# Bugfix: KeyError: 'month'

This version fixes the Streamlit error:

```text
KeyError: 'month'
```

## Cause
Some HVAC v3/v3.1 solver exports do not contain an explicit `month` column. They may contain `year`, `day_of_year`, `elapsed_days`, `step`, or `Date` instead. The old function tried to run:

```python
sol.groupby("month")
```

before reconstructing the month column, so Streamlit failed when solver daily/hourly files were uploaded.

## Fix
`db_building_extractor.py` now automatically reconstructs `month` from:

- `Date`, `Date/Time`, `datetime`, or `time`
- `Month` or `month`
- `day_of_year`, `Sim_Day`, `day`, `elapsed_days`, or `step`
- simulation year counters such as `year = 1..5`

It also prefers `energy_kwh_period` for hourly/periodic solver outputs to avoid summing repeated `energy_kwh_day` values.

## Streamlit Cloud deployment
Upload this full folder to GitHub and set the Streamlit main file to:

```text
streamlit_app.py
```

