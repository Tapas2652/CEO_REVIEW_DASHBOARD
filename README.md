# Sadhna Shukla Performance Dashboard

Streamlit skeleton replicating the supplied dashboard's three-page layout. The UI is ready for raw data integration and KPI calculations.

## Run locally

```powershell
python -m pip install -r requirements.txt
streamlit run app.py
```

## Next phase

1. Replace `load_dashboard_data()` in `app.py` with the approved raw data source.
2. Add calculation functions for the executive, baseline, funnel, economics and closure KPIs.
3. Populate the controls, tables and charts from those calculated dataframes.
