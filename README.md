# Self-Pickup Operations & Forecast Dashboard

This portfolio project contains two Streamlit apps for daily self-pickup operations analytics and short-term pickup volume forecasting.

The included Excel workbooks are anonymized demo data. Merchant names, merchant IDs, source filenames, dates, and order volumes were transformed so the app can be demonstrated without exposing business data.

## Apps

- `app_pickup_workflow.py`: daily operations console for refreshing cleaned workbooks, running the forecast, and reviewing model validation.
- `app_unified_pickup_dashboard.py`: dashboard for self-pickup trends, merchant mix, regional views, and 7-day forecast output.
- `forecast.py`: feature engineering, Ridge regression backtesting, forecast generation, and forecast snapshot tracking.
- `pickup_cleaning.py`: Excel cleaning pipeline used by the operations console.

## Run Locally

```bash
python3 -m pip install -r requirements.txt
python3 -m streamlit run app_pickup_workflow.py --server.port 8502
python3 -m streamlit run app_unified_pickup_dashboard.py --server.port 8503
```

On macOS, you can also double-click:

```text
start_all_pages.command
```

## Demo Data

Included demo workbooks:

- `cleaned_pickup_merchant_share.xlsx`
- `merchant_share_cleaned.xlsx`

Included demo model outputs:

- `outputs/pickup_model/next_7_day_forecast.csv`
- `outputs/pickup_model/next_7_day_forecast_by_region.csv`
- `outputs/pickup_model/total_pickup_validation.csv`
- `outputs/pickup_model/forecast_snapshot_history.csv`

## Notes

The project demonstrates an internal analytics workflow pattern:

- clean daily Excel exports into structured tables
- track self-pickup volume and merchant concentration
- backtest total volume and warehouse allocation models
- save forecast snapshots so future actuals can be compared against the prediction made at the time

No real merchant names or real order volumes are included.
