from __future__ import annotations

import importlib.util
import json
import re
import sys
from contextlib import redirect_stdout
from dataclasses import dataclass
from datetime import datetime
from io import StringIO
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent


def ensure_runtime() -> None:
    required = ["pandas", "numpy", "openpyxl"]
    missing = [name for name in required if importlib.util.find_spec(name) is None]
    if missing:
        raise ModuleNotFoundError(
            f"Missing Python packages: {missing}. Install them with: python3 -m pip install -r requirements.txt"
        )


ensure_runtime()

import pandas as pd
import numpy as np


OUTPUT_DIR = BASE_DIR / "outputs" / "pickup_model"
SNAPSHOT_DIR = OUTPUT_DIR / "snapshots"
TARGET = "normalized_pickup_count"
TOTAL_TARGET = "confirmed_pickup_orders"


@dataclass
class RidgeModel:
    alpha: float
    feature_columns: list[str]
    numeric_columns: list[str]
    means: dict[str, float]
    stds: dict[str, float]
    coefficients: np.ndarray

    def transform(self, frame: pd.DataFrame) -> np.ndarray:
        x = frame.reindex(columns=self.feature_columns, fill_value=0.0).copy()
        for col in self.numeric_columns:
            x[col] = (x[col].astype(float) - self.means[col]) / self.stds[col]
        return np.column_stack([np.ones(len(x)), x.to_numpy(dtype=float)])

    def predict(self, frame: pd.DataFrame) -> np.ndarray:
        pred_log = self.transform(frame) @ self.coefficients
        return np.expm1(pred_log).clip(min=0)


DEFAULT_REGION_MAP = {
    "ATL": ["ATL", "BFM", "BHM", "BNA", "CAE", "CHS", "CLT", "GSP", "JAN", "RDU", "SAV", "TYS"],
    "BAY": ["BAY", "RNO", "SJC", "SMF"],
    "DEN": ["BOI", "DEN", "SLC"],
    "DFW": ["AUS", "DFW", "IAH", "LIT", "MCI", "MEM", "OKC", "SAT"],
    "JFK": ["ALB", "AVP", "BOS", "BUF", "DCA", "JFK", "MDT", "NJ", "PHL", "PIT", "PWM", "RIC", "SYR"],
    "LAX": ["ABQ", "LAS", "LAX", "PHX"],
    "MIA": ["GNV", "JAX", "MCO", "MIA", "TLH", "TPA"],
    "ORD": ["CLE", "CMH", "CVG", "DSM", "DTW", "FWA", "IND", "MSP", "OMA", "ORD", "SDF", "STL"],
    "SEA": ["BIL", "EUG", "GEG", "MSO", "PDX", "SEA"],
}


def extract_report_date(text: str) -> str | None:
    match = re.search(r"(\d{4}-\d{2}-\d{2})", str(text))
    return match.group(1) if match else None


def find_latest_source_file() -> Path | None:
    candidates = []
    for path in BASE_DIR.glob("*self_pickup_merchant_share*.xlsx"):
        if path.name.startswith(".~"):
            continue
        if path.name in {"cleaned_pickup_merchant_share.xlsx", "merchant_share_cleaned.xlsx"}:
            continue
        report_date = extract_report_date(path.name)
        if report_date:
            candidates.append((report_date, path))
    if not candidates:
        return None
    return sorted(candidates, key=lambda item: (item[0], item[1].name))[-1][1]


def import_module_from_file(module_name: str, file_path: Path):
    spec = importlib.util.spec_from_file_location(module_name, file_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Cannot import {file_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


def run_pickup_cleaning(source_file: Path | None) -> None:
    pickup = import_module_from_file("pickup_cleaning", BASE_DIR / "pickup_cleaning.py")
    if source_file is None:
        print("No raw source Excel found. Using existing cleaned workbook.")
        return
    pickup.EXCEL_PATH = str(source_file)
    print(f"Source: {source_file.name}")
    with redirect_stdout(StringIO()):
        pickup.main()


MERCHANT_FEATURE_COLUMNS = [
    "merchant_count",
    "merchant_top1_share",
    "merchant_top3_share",
    "merchant_top5_share",
    "merchant_top1_order_count",
    "merchant_total_order_count",
    "atl_local_merchant_count",
    "atl_local_top1_share",
    "atl_local_top3_share",
    "atl_local_avg_share",
    "atl_local_weighted_share",
]


def safe_divide(left: float, right: float) -> float:
    return float(left / right) if right else 0.0


def merchant_concentration_features(merchant: pd.DataFrame, prefix: str = "") -> pd.DataFrame:
    if merchant.empty:
        return pd.DataFrame(columns=["report_date", "warehouse", *[prefix + c for c in [
            "merchant_count", "merchant_top1_share", "merchant_top3_share",
            "merchant_top5_share", "merchant_top1_order_count", "merchant_total_order_count",
        ]]])

    merchant = merchant.copy()
    merchant["report_date"] = pd.to_datetime(merchant["report_date"])
    merchant["warehouse"] = merchant["warehouse"].astype(str).str.strip()
    merchant["order_count"] = pd.to_numeric(merchant["order_count"], errors="coerce").fillna(0)

    rows = []
    for (date, warehouse), group in merchant.groupby(["report_date", "warehouse"]):
        orders = group["order_count"].sort_values(ascending=False).to_numpy(dtype=float)
        total = float(orders.sum())
        rows.append({
            "report_date": date,
            "warehouse": warehouse,
            prefix + "merchant_count": int(len(group)),
            prefix + "merchant_top1_share": safe_divide(orders[:1].sum(), total),
            prefix + "merchant_top3_share": safe_divide(orders[:3].sum(), total),
            prefix + "merchant_top5_share": safe_divide(orders[:5].sum(), total),
            prefix + "merchant_top1_order_count": float(orders[:1].sum()) if len(orders) else 0.0,
            prefix + "merchant_total_order_count": total,
        })
    return pd.DataFrame(rows)


def atl_local_features(self_pickup_merchant: pd.DataFrame) -> pd.DataFrame:
    if self_pickup_merchant.empty:
        return pd.DataFrame(columns=[
            "report_date",
            "atl_local_merchant_count",
            "atl_local_top1_share",
            "atl_local_top3_share",
            "atl_local_avg_share",
            "atl_local_weighted_share",
        ])

    data = self_pickup_merchant.copy()
    data["report_date"] = pd.to_datetime(data["report_date"])
    for col in ["atl_local_190_199", "atl_total_190_199", "atl_local_share"]:
        data[col] = pd.to_numeric(data[col], errors="coerce").fillna(0)

    rows = []
    for date, group in data.groupby("report_date"):
        local_orders = group["atl_local_190_199"].sort_values(ascending=False).to_numpy(dtype=float)
        local_total = float(group["atl_local_190_199"].sum())
        atl_total = float(group["atl_total_190_199"].sum())
        rows.append({
            "report_date": date,
            "atl_local_merchant_count": int(len(group)),
            "atl_local_top1_share": safe_divide(local_orders[:1].sum(), local_total),
            "atl_local_top3_share": safe_divide(local_orders[:3].sum(), local_total),
            "atl_local_avg_share": float(group["atl_local_share"].mean()) if len(group) else 0.0,
            "atl_local_weighted_share": safe_divide(local_total, atl_total),
        })
    return pd.DataFrame(rows)


def build_merchant_features() -> tuple[pd.DataFrame, pd.DataFrame]:
    workbook = BASE_DIR / "cleaned_pickup_merchant_share.xlsx"
    region_merchant = pd.read_excel(workbook, sheet_name="region_merchant_share")
    atl_merchant = pd.read_excel(workbook, sheet_name="atl_merchant_share")
    self_pickup_merchant = pd.read_excel(workbook, sheet_name="self_pickup_merchant_share")

    region_features = merchant_concentration_features(region_merchant)
    atl_features = merchant_concentration_features(atl_merchant, prefix="atl_")
    atl_local_daily = atl_local_features(self_pickup_merchant)

    # ATL sheet only covers ATL-region warehouses. Use it as additional signal where available.
    atl_features = atl_features.rename(columns={
        "atl_merchant_count": "merchant_count_atl_sheet",
        "atl_merchant_top1_share": "merchant_top1_share_atl_sheet",
        "atl_merchant_top3_share": "merchant_top3_share_atl_sheet",
        "atl_merchant_top5_share": "merchant_top5_share_atl_sheet",
        "atl_merchant_top1_order_count": "merchant_top1_order_count_atl_sheet",
        "atl_merchant_total_order_count": "merchant_total_order_count_atl_sheet",
    })

    merchant_features = region_features.merge(atl_features, on=["report_date", "warehouse"], how="left")
    for base_col, atl_col in [
        ("merchant_count", "merchant_count_atl_sheet"),
        ("merchant_top1_share", "merchant_top1_share_atl_sheet"),
        ("merchant_top3_share", "merchant_top3_share_atl_sheet"),
        ("merchant_top5_share", "merchant_top5_share_atl_sheet"),
        ("merchant_top1_order_count", "merchant_top1_order_count_atl_sheet"),
        ("merchant_total_order_count", "merchant_total_order_count_atl_sheet"),
    ]:
        merchant_features[base_col] = merchant_features[atl_col].fillna(merchant_features[base_col])

    merchant_features = merchant_features[[
        "report_date", "warehouse",
        "merchant_count", "merchant_top1_share", "merchant_top3_share",
        "merchant_top5_share", "merchant_top1_order_count", "merchant_total_order_count",
    ]]

    return merchant_features, atl_local_daily


def build_model_frame(summary: pd.DataFrame, region: pd.DataFrame) -> pd.DataFrame:
    daily = summary[["report_date", "total_orders", "candidate_199_orders", "confirmed_pickup_orders", "pickup_rate"]].copy()
    df = region.merge(daily, on="report_date", how="left")
    merchant_features, atl_local_daily = build_merchant_features()
    df = df.merge(merchant_features, on=["report_date", "warehouse"], how="left")
    df = df.merge(atl_local_daily, on="report_date", how="left")
    daily_region_sum = df.groupby("report_date")["pickup_count"].transform("sum").replace(0, np.nan)
    df["raw_pickup_count"] = df["pickup_count"]
    df[TARGET] = df["pickup_count"] * df["confirmed_pickup_orders"] / daily_region_sum
    df = df.sort_values(["warehouse", "report_date"]).reset_index(drop=True)

    min_date = df["report_date"].min()
    df["day_index"] = (df["report_date"] - min_date).dt.days
    df["day_of_week"] = df["report_date"].dt.dayofweek
    df["is_weekend"] = df["day_of_week"].isin([5, 6]).astype(int)
    df["day_of_month"] = df["report_date"].dt.day

    grouped = df.groupby("warehouse", sort=False)[TARGET]
    df["lag_1_pickup"] = grouped.shift(1)
    df["lag_7_pickup"] = grouped.shift(7)
    df["roll_7_pickup_mean"] = grouped.shift(1).rolling(7, min_periods=2).mean().reset_index(level=0, drop=True)

    daily_sorted = daily.sort_values("report_date").copy()
    daily_sorted["lag_1_total_orders"] = daily_sorted["total_orders"].shift(1)
    daily_sorted["lag_1_candidate_199_orders"] = daily_sorted["candidate_199_orders"].shift(1)
    daily_sorted["lag_1_pickup_rate"] = daily_sorted["pickup_rate"].shift(1)
    df = df.merge(
        daily_sorted[["report_date", "lag_1_total_orders", "lag_1_candidate_199_orders", "lag_1_pickup_rate"]],
        on="report_date",
        how="left",
    )

    warehouse_mean = df.groupby("warehouse")[TARGET].transform("mean")
    for col in ["lag_1_pickup", "lag_7_pickup", "roll_7_pickup_mean"]:
        df[col] = df[col].fillna(df["lag_1_pickup"]).fillna(warehouse_mean)
    for col in ["lag_1_total_orders", "lag_1_candidate_199_orders", "lag_1_pickup_rate"]:
        df[col] = df[col].fillna(df[col].median())
    for col in MERCHANT_FEATURE_COLUMNS:
        if col not in df.columns:
            df[col] = 0.0
        df[col] = pd.to_numeric(df[col], errors="coerce")
        df[col] = df.groupby("warehouse")[col].transform(lambda s: s.fillna(s.median()))
        df[col] = df[col].fillna(df[col].median()).fillna(0.0)
    return df


def make_features(frame: pd.DataFrame, include_merchant: bool = False) -> pd.DataFrame:
    numeric = [
        "day_index", "day_of_week", "is_weekend", "day_of_month",
        "lag_1_pickup", "lag_7_pickup", "roll_7_pickup_mean",
        "lag_1_total_orders", "lag_1_candidate_199_orders", "lag_1_pickup_rate",
        "confirmed_pickup_orders",
    ]
    if include_merchant:
        numeric.extend(MERCHANT_FEATURE_COLUMNS)
    warehouse_features = pd.get_dummies(frame["warehouse"], prefix="warehouse", dtype=float)
    return pd.concat([frame[numeric].astype(float).reset_index(drop=True), warehouse_features.reset_index(drop=True)], axis=1)


def fit_ridge(x: pd.DataFrame, y: pd.Series, alpha: float) -> RidgeModel:
    numeric_columns = [c for c in x.columns if not c.startswith("warehouse_")]
    means = {c: float(x[c].mean()) for c in numeric_columns}
    stds = {c: float(x[c].std(ddof=0)) or 1.0 for c in numeric_columns}
    x_scaled = x.copy()
    for col in numeric_columns:
        x_scaled[col] = (x_scaled[col].astype(float) - means[col]) / stds[col]

    matrix = np.column_stack([np.ones(len(x_scaled)), x_scaled.to_numpy(dtype=float)])
    y_log = np.log1p(y.to_numpy(dtype=float))
    penalty = np.eye(matrix.shape[1])
    penalty[0, 0] = 0.0
    coefficients = np.linalg.solve(matrix.T @ matrix + alpha * penalty, matrix.T @ y_log)
    return RidgeModel(alpha, list(x.columns), numeric_columns, means, stds, coefficients)


def metrics(actual: np.ndarray, predicted: np.ndarray) -> dict[str, float]:
    error = predicted - actual
    return {
        "mae": float(np.mean(np.abs(error))),
        "rmse": float(np.sqrt(np.mean(error**2))),
        "wmape": float(np.sum(np.abs(error)) / np.maximum(np.sum(actual), 1)),
        "mape": float(np.mean(np.abs(error) / np.maximum(actual, 1))),
    }


def choose_alpha(train_frame: pd.DataFrame, feature_frame: pd.DataFrame) -> float:
    dates = sorted(train_frame["report_date"].unique())
    if len(dates) < 12:
        return 10.0
    validation_dates = dates[-5:]
    train_mask = ~train_frame["report_date"].isin(validation_dates)
    val_mask = train_frame["report_date"].isin(validation_dates)
    scored = []
    for alpha in [0.1, 1.0, 10.0, 100.0, 500.0, 1000.0]:
        model = fit_ridge(feature_frame.loc[train_mask], train_frame.loc[train_mask, TARGET], alpha)
        pred = model.predict(feature_frame.loc[val_mask])
        scored.append((metrics(train_frame.loc[val_mask, TARGET].to_numpy(dtype=float), pred)["wmape"], alpha))
    return min(scored)[1]


def build_total_model_frame(summary: pd.DataFrame) -> pd.DataFrame:
    df = summary[["report_date", "total_orders", "candidate_199_orders", "confirmed_pickup_orders", "pickup_rate"]].copy()
    df = df.drop_duplicates("report_date", keep="last").sort_values("report_date").reset_index(drop=True)
    df["report_date"] = pd.to_datetime(df["report_date"])
    for col in ["total_orders", "candidate_199_orders", "confirmed_pickup_orders", "pickup_rate"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    min_date = df["report_date"].min()
    df["day_index"] = (df["report_date"] - min_date).dt.days
    df["day_of_week"] = df["report_date"].dt.dayofweek
    df["is_weekend"] = df["day_of_week"].isin([5, 6]).astype(int)
    df["day_of_month"] = df["report_date"].dt.day

    df["lag_1_pickup"] = df[TOTAL_TARGET].shift(1)
    df["lag_7_pickup"] = df[TOTAL_TARGET].shift(7)
    df["roll_7_pickup_mean"] = df[TOTAL_TARGET].shift(1).rolling(7, min_periods=2).mean()
    df["lag_1_total_orders"] = df["total_orders"].shift(1)
    df["lag_7_total_orders"] = df["total_orders"].shift(7)
    df["roll_7_total_orders_mean"] = df["total_orders"].shift(1).rolling(7, min_periods=2).mean()
    df["lag_1_candidate_199_orders"] = df["candidate_199_orders"].shift(1)
    df["lag_7_candidate_199_orders"] = df["candidate_199_orders"].shift(7)
    df["roll_7_candidate_199_orders_mean"] = df["candidate_199_orders"].shift(1).rolling(7, min_periods=2).mean()
    df["lag_1_pickup_rate"] = df["pickup_rate"].shift(1)
    df["lag_7_pickup_rate"] = df["pickup_rate"].shift(7)

    weekday_medians = []
    for idx, row in df.iterrows():
        prior_same_weekday = df.loc[: idx - 1]
        prior_same_weekday = prior_same_weekday[prior_same_weekday["day_of_week"] == row["day_of_week"]].tail(4)
        weekday_medians.append(float(prior_same_weekday[TOTAL_TARGET].median()) if not prior_same_weekday.empty else np.nan)
    df["same_weekday_4_pickup_median"] = weekday_medians

    fill_cols = [
        "lag_1_pickup", "lag_7_pickup", "roll_7_pickup_mean",
        "lag_1_total_orders", "lag_7_total_orders", "roll_7_total_orders_mean",
        "lag_1_candidate_199_orders", "lag_7_candidate_199_orders", "roll_7_candidate_199_orders_mean",
        "lag_1_pickup_rate", "lag_7_pickup_rate", "same_weekday_4_pickup_median",
    ]
    for col in fill_cols:
        df[col] = df[col].fillna(df[col].median()).fillna(df[TOTAL_TARGET].median())
    return df.dropna(subset=[TOTAL_TARGET]).reset_index(drop=True)


def make_total_features(frame: pd.DataFrame, include_current_inputs: bool = False) -> pd.DataFrame:
    numeric = [
        "day_index", "day_of_week", "is_weekend", "day_of_month",
        "lag_1_pickup", "lag_7_pickup", "roll_7_pickup_mean", "same_weekday_4_pickup_median",
        "lag_1_total_orders", "lag_7_total_orders", "roll_7_total_orders_mean",
        "lag_1_candidate_199_orders", "lag_7_candidate_199_orders", "roll_7_candidate_199_orders_mean",
        "lag_1_pickup_rate", "lag_7_pickup_rate",
    ]
    if include_current_inputs:
        numeric[4:4] = ["total_orders", "candidate_199_orders"]
    return frame[numeric].astype(float).reset_index(drop=True)


def choose_total_alpha(train_frame: pd.DataFrame, feature_frame: pd.DataFrame) -> float:
    if len(train_frame) < 14:
        return 10.0
    validation_idx = train_frame.tail(min(7, max(3, len(train_frame) // 5))).index
    train_idx = train_frame.index.difference(validation_idx)
    scored = []
    for alpha in [0.1, 1.0, 10.0, 100.0, 500.0, 1000.0]:
        model = fit_ridge(feature_frame.loc[train_idx], train_frame.loc[train_idx, TOTAL_TARGET], alpha)
        pred = model.predict(feature_frame.loc[validation_idx])
        scored.append((metrics(train_frame.loc[validation_idx, TOTAL_TARGET].to_numpy(dtype=float), pred)["wmape"], alpha))
    return min(scored)[1]


def estimate_future_input_value(history: pd.DataFrame, column: str, forecast_date: pd.Timestamp) -> float:
    same_weekday = history[history["report_date"].dt.dayofweek == forecast_date.dayofweek].tail(4)
    if not same_weekday.empty:
        return float(same_weekday[column].median())
    return float(history[column].tail(7).median())


def create_future_total_forecast(
    model: RidgeModel,
    total_frame: pd.DataFrame,
    days: int = 7,
    include_current_inputs: bool = False,
) -> pd.DataFrame:
    history = total_frame[["report_date", "total_orders", "candidate_199_orders", TOTAL_TARGET, "pickup_rate"]].copy()
    history = history.sort_values("report_date").reset_index(drop=True)
    min_date = history["report_date"].min()
    forecasts = []

    for step in range(1, days + 1):
        forecast_date = history["report_date"].max() + pd.Timedelta(days=1)
        lag_1 = float(history.iloc[-1][TOTAL_TARGET])
        lag_7_match = history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), TOTAL_TARGET]
        lag_7 = float(lag_7_match.iloc[0]) if len(lag_7_match) else lag_1
        same_weekday = history[history["report_date"].dt.dayofweek == forecast_date.dayofweek].tail(4)
        same_weekday_median = float(same_weekday[TOTAL_TARGET].median()) if not same_weekday.empty else float(history[TOTAL_TARGET].tail(7).median())
        estimated_total_orders = estimate_future_input_value(history, "total_orders", forecast_date)
        estimated_candidate_199_orders = estimate_future_input_value(history, "candidate_199_orders", forecast_date)
        row = {
            "report_date": forecast_date,
            "day_index": (forecast_date - min_date).days,
            "day_of_week": forecast_date.dayofweek,
            "is_weekend": int(forecast_date.dayofweek in [5, 6]),
            "day_of_month": forecast_date.day,
            "total_orders": estimated_total_orders,
            "candidate_199_orders": estimated_candidate_199_orders,
            "lag_1_pickup": lag_1,
            "lag_7_pickup": lag_7,
            "roll_7_pickup_mean": float(history[TOTAL_TARGET].tail(7).mean()),
            "same_weekday_4_pickup_median": same_weekday_median,
            "lag_1_total_orders": float(history.iloc[-1]["total_orders"]),
            "lag_7_total_orders": float(history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), "total_orders"].iloc[0]) if len(history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), "total_orders"]) else float(history["total_orders"].tail(7).median()),
            "roll_7_total_orders_mean": float(history["total_orders"].tail(7).mean()),
            "lag_1_candidate_199_orders": float(history.iloc[-1]["candidate_199_orders"]),
            "lag_7_candidate_199_orders": float(history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), "candidate_199_orders"].iloc[0]) if len(history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), "candidate_199_orders"]) else float(history["candidate_199_orders"].tail(7).median()),
            "roll_7_candidate_199_orders_mean": float(history["candidate_199_orders"].tail(7).mean()),
            "lag_1_pickup_rate": float(history.iloc[-1]["pickup_rate"]),
            "lag_7_pickup_rate": float(history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), "pickup_rate"].iloc[0]) if len(history.loc[history["report_date"] == forecast_date - pd.Timedelta(days=7), "pickup_rate"]) else float(history["pickup_rate"].tail(7).median()),
        }
        features = make_total_features(pd.DataFrame([row]), include_current_inputs=include_current_inputs).reindex(columns=model.feature_columns, fill_value=0.0)
        predicted = int(round(float(model.predict(features)[0])))
        row[TOTAL_TARGET] = max(predicted, 0)
        row["pickup_rate"] = safe_divide(row[TOTAL_TARGET], row["total_orders"])
        forecasts.append({"report_date": forecast_date, "predicted_total_pickup": row[TOTAL_TARGET]})
        history = pd.concat([history, pd.DataFrame([{
            "report_date": row["report_date"],
            "total_orders": row["total_orders"],
            "candidate_199_orders": row["candidate_199_orders"],
            TOTAL_TARGET: row[TOTAL_TARGET],
            "pickup_rate": row["pickup_rate"],
        }])], ignore_index=True)

    return pd.DataFrame(forecasts)


def train_one_total_model(total_frame: pd.DataFrame, include_current_inputs: bool) -> dict[str, object]:
    test_dates = sorted(total_frame["report_date"].unique())[-7:]
    train_mask = ~total_frame["report_date"].isin(test_dates)
    features = make_total_features(total_frame, include_current_inputs=include_current_inputs)
    alpha = choose_total_alpha(total_frame.loc[train_mask], features.loc[train_mask])
    eval_model = fit_ridge(features.loc[train_mask], total_frame.loc[train_mask, TOTAL_TARGET], alpha)
    validation = total_frame.loc[~train_mask, ["report_date", "total_orders", "candidate_199_orders", TOTAL_TARGET]].copy()
    validation["predicted_total_pickup"] = eval_model.predict(features.loc[~train_mask]).round().astype(int)
    validation["error"] = validation["predicted_total_pickup"] - validation[TOTAL_TARGET]
    validation["abs_error"] = validation["error"].abs()
    validation["ape"] = validation["abs_error"] / validation[TOTAL_TARGET].clip(lower=1)
    total_metrics = metrics(validation[TOTAL_TARGET].to_numpy(dtype=float), validation["predicted_total_pickup"].to_numpy(dtype=float))
    total_metrics.update({
        "alpha": alpha,
        "model_variant": "with_current_candidate_199" if include_current_inputs else "history_only",
        "uses_current_candidate_199": include_current_inputs,
        "train_start": str(total_frame.loc[train_mask, "report_date"].min().date()),
        "train_end": str(total_frame.loc[train_mask, "report_date"].max().date()),
        "test_start": str(min(test_dates).date()),
        "test_end": str(max(test_dates).date()),
        "feature_count": len(features.columns),
    })
    final_model = fit_ridge(features, total_frame[TOTAL_TARGET], alpha)
    future_total = create_future_total_forecast(final_model, total_frame, days=7, include_current_inputs=include_current_inputs)
    return {
        "model": final_model,
        "frame": total_frame,
        "validation": validation,
        "metrics": total_metrics,
        "future": future_total,
    }


def train_total_model(summary: pd.DataFrame) -> dict[str, object]:
    total_frame = build_total_model_frame(summary)
    candidates = [
        train_one_total_model(total_frame, include_current_inputs=False),
        train_one_total_model(total_frame, include_current_inputs=True),
    ]
    chosen = min(candidates, key=lambda item: item["metrics"]["wmape"])
    chosen["comparison"] = pd.DataFrame([candidate["metrics"] for candidate in candidates]).sort_values("wmape")
    return chosen


def collect_forecast_snapshots() -> pd.DataFrame:
    frames = []
    if not SNAPSHOT_DIR.exists():
        return pd.DataFrame()
    for path in sorted(SNAPSHOT_DIR.glob("forecast_as_of_*.csv")):
        try:
            snapshot = pd.read_csv(path)
        except Exception:
            continue
        snapshot["snapshot_file"] = path.name
        frames.append(snapshot)
    if not frames:
        return pd.DataFrame()
    combined = pd.concat(frames, ignore_index=True)
    if {"generated_at", "as_of_date", "report_date", "warehouse"}.issubset(combined.columns):
        combined = combined.drop_duplicates(
            ["generated_at", "as_of_date", "report_date", "warehouse"],
            keep="last",
        )
    return combined


def write_total_forecast_accuracy(summary: pd.DataFrame) -> None:
    snapshots = collect_forecast_snapshots()
    if snapshots.empty:
        return
    required = {"as_of_date", "report_date", "warehouse", "predicted_pickup_count"}
    if not required.issubset(snapshots.columns):
        return

    actual = summary[["report_date", TOTAL_TARGET]].copy()
    actual["report_date"] = pd.to_datetime(actual["report_date"])
    actual = actual.drop_duplicates("report_date", keep="last")

    total = snapshots[snapshots["warehouse"] == "TOTAL"].copy()
    if total.empty:
        return
    total["as_of_date"] = pd.to_datetime(total["as_of_date"])
    total["report_date"] = pd.to_datetime(total["report_date"])
    total["predicted_pickup_count"] = pd.to_numeric(total["predicted_pickup_count"], errors="coerce")
    total = total.merge(actual, on="report_date", how="inner")
    total = total[total["as_of_date"] < total["report_date"]].copy()
    if total.empty:
        return

    total["horizon_days"] = (total["report_date"] - total["as_of_date"]).dt.days
    total["error"] = total["predicted_pickup_count"] - total[TOTAL_TARGET]
    total["abs_error"] = total["error"].abs()
    total["ape"] = total["abs_error"] / total[TOTAL_TARGET].clip(lower=1)
    keep_cols = [
        "generated_at", "as_of_date", "report_date", "horizon_days",
        "predicted_pickup_count", TOTAL_TARGET, "error", "abs_error", "ape",
        "model_variant", "total_model_variant", "snapshot_file",
    ]
    keep_cols = [col for col in keep_cols if col in total.columns]
    total[keep_cols].sort_values(["report_date", "horizon_days", "generated_at"]).to_csv(
        OUTPUT_DIR / "total_forecast_accuracy_history.csv",
        index=False,
    )


def write_forecast_snapshot(
    summary: pd.DataFrame,
    future: pd.DataFrame,
    overall: dict[str, object],
    total_metrics: dict[str, object],
) -> None:
    SNAPSHOT_DIR.mkdir(parents=True, exist_ok=True)
    as_of_date = pd.to_datetime(summary["report_date"]).max().date().isoformat()
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")

    snapshot = future.copy()
    snapshot["report_date"] = pd.to_datetime(snapshot["report_date"])
    snapshot["as_of_date"] = as_of_date
    snapshot["generated_at"] = generated_at
    snapshot["forecast_horizon_days"] = (
        snapshot["report_date"] - pd.Timestamp(as_of_date)
    ).dt.days
    snapshot["model_variant"] = overall.get("model_variant", "")
    snapshot["total_model_variant"] = total_metrics.get("model_variant", "")
    snapshot["report_date"] = snapshot["report_date"].dt.strftime("%Y-%m-%d")

    snapshot_path = SNAPSHOT_DIR / f"forecast_as_of_{as_of_date}_run_{run_id}.csv"
    snapshot.to_csv(snapshot_path, index=False)

    all_snapshots = collect_forecast_snapshots()
    if not all_snapshots.empty:
        all_snapshots.to_csv(OUTPUT_DIR / "forecast_snapshot_history.csv", index=False)

    write_total_forecast_accuracy(summary)


def estimate_future_total_pickup(frame: pd.DataFrame, forecast_date: pd.Timestamp) -> float:
    daily = frame[["report_date", "confirmed_pickup_orders"]].drop_duplicates().sort_values("report_date")
    same_weekday = daily[daily["report_date"].dt.dayofweek == forecast_date.dayofweek].tail(4)
    if not same_weekday.empty:
        return float(same_weekday["confirmed_pickup_orders"].median())
    return float(daily["confirmed_pickup_orders"].tail(7).median())


def estimate_future_merchant_features(frame: pd.DataFrame, warehouse: str, forecast_date: pd.Timestamp) -> dict[str, float]:
    warehouse_history = frame[frame["warehouse"] == warehouse].sort_values("report_date")
    same_weekday = warehouse_history[warehouse_history["report_date"].dt.dayofweek == forecast_date.dayofweek].tail(4)
    source = same_weekday if not same_weekday.empty else warehouse_history.tail(7)

    values = {}
    for col in MERCHANT_FEATURE_COLUMNS:
        if col in source.columns and not source[col].dropna().empty:
            values[col] = float(source[col].median())
        elif col in warehouse_history.columns and not warehouse_history[col].dropna().empty:
            values[col] = float(warehouse_history[col].tail(7).median())
        else:
            values[col] = 0.0
    return values


def create_future_forecast(
    model: RidgeModel,
    frame: pd.DataFrame,
    days: int = 7,
    include_merchant: bool = False,
    total_forecast: pd.DataFrame | None = None,
) -> pd.DataFrame:
    history = frame[["report_date", "warehouse", TARGET]].copy()
    latest_date = history["report_date"].max()
    warehouses = sorted(history["warehouse"].unique())
    min_date = frame["report_date"].min()
    total_forecast_map = {}
    if total_forecast is not None and not total_forecast.empty:
        total_forecast = total_forecast.copy()
        total_forecast["report_date"] = pd.to_datetime(total_forecast["report_date"])
        total_forecast_map = dict(zip(total_forecast["report_date"], total_forecast["predicted_total_pickup"]))
    forecasts = []

    for step in range(1, days + 1):
        forecast_date = latest_date + pd.Timedelta(days=step)
        rows = []
        for warehouse in warehouses:
            wh_history = history[history["warehouse"] == warehouse].sort_values("report_date")
            lag_1 = float(wh_history.iloc[-1][TARGET])
            lag_7_values = wh_history.loc[wh_history["report_date"] == forecast_date - pd.Timedelta(days=7), TARGET]
            rows.append({
                "report_date": forecast_date,
                "warehouse": warehouse,
                "day_index": (forecast_date - min_date).days,
                "day_of_week": forecast_date.dayofweek,
                "is_weekend": int(forecast_date.dayofweek in [5, 6]),
                "day_of_month": forecast_date.day,
                "lag_1_pickup": lag_1,
                "lag_7_pickup": float(lag_7_values.iloc[0]) if len(lag_7_values) else lag_1,
                "roll_7_pickup_mean": float(wh_history.tail(7)[TARGET].mean()),
                "lag_1_total_orders": frame["total_orders"].iloc[-1],
                "lag_1_candidate_199_orders": frame["candidate_199_orders"].iloc[-1],
                "lag_1_pickup_rate": frame["pickup_rate"].iloc[-1],
                "confirmed_pickup_orders": float(total_forecast_map.get(forecast_date, estimate_future_total_pickup(frame, forecast_date))),
                **estimate_future_merchant_features(frame, warehouse, forecast_date),
            })

        future = pd.DataFrame(rows)
        future_features = make_features(future, include_merchant=include_merchant).reindex(columns=model.feature_columns, fill_value=0.0)
        future["predicted_pickup_count"] = model.predict(future_features)
        total_prediction = future["predicted_pickup_count"].sum()
        scenario_total = future["confirmed_pickup_orders"].iloc[0]
        if total_prediction > 0:
            future["predicted_pickup_count"] = future["predicted_pickup_count"] * scenario_total / total_prediction
        future["predicted_pickup_count"] = future["predicted_pickup_count"].round().astype(int)
        forecasts.append(
            future[["report_date", "warehouse", "confirmed_pickup_orders", "predicted_pickup_count"]]
            .rename(columns={"confirmed_pickup_orders": "scenario_confirmed_pickup_orders"})
        )
        history = pd.concat(
            [history, future.rename(columns={"predicted_pickup_count": TARGET})[["report_date", "warehouse", TARGET]]],
            ignore_index=True,
        )

    forecast = pd.concat(forecasts, ignore_index=True)
    totals = forecast.groupby("report_date", as_index=False).agg(
        scenario_confirmed_pickup_orders=("scenario_confirmed_pickup_orders", "first"),
        predicted_pickup_count=("predicted_pickup_count", "sum"),
    ).assign(warehouse="TOTAL")
    return pd.concat(
        [forecast, totals[["report_date", "warehouse", "scenario_confirmed_pickup_orders", "predicted_pickup_count"]]],
        ignore_index=True,
    ).sort_values(["report_date", "warehouse"])


def train_and_backtest(frame: pd.DataFrame, include_merchant: bool) -> dict[str, object]:
    features = make_features(frame, include_merchant=include_merchant)
    unique_dates = sorted(frame["report_date"].unique())
    test_dates = unique_dates[-7:]
    train_mask = ~frame["report_date"].isin(test_dates)
    test_mask = frame["report_date"].isin(test_dates)
    alpha = choose_alpha(frame.loc[train_mask], features.loc[train_mask])
    eval_model = fit_ridge(features.loc[train_mask], frame.loc[train_mask, TARGET], alpha)

    validation_predictions = frame.loc[
        test_mask,
        ["report_date", "warehouse", "confirmed_pickup_orders", "raw_pickup_count", TARGET],
    ].copy()
    validation_predictions["predicted_pickup_count"] = eval_model.predict(features.loc[test_mask])
    predicted_total = validation_predictions.groupby("report_date")["predicted_pickup_count"].transform("sum")
    validation_predictions["predicted_pickup_count"] = (
        validation_predictions["predicted_pickup_count"]
        * validation_predictions["confirmed_pickup_orders"]
        / predicted_total.replace(0, np.nan)
    ).fillna(0)
    validation_predictions["error"] = validation_predictions["predicted_pickup_count"] - validation_predictions[TARGET]
    validation_predictions["abs_error"] = validation_predictions["error"].abs()
    validation_predictions["ape"] = validation_predictions["abs_error"] / validation_predictions[TARGET].clip(lower=1)

    overall = metrics(
        validation_predictions[TARGET].to_numpy(dtype=float),
        validation_predictions["predicted_pickup_count"].to_numpy(dtype=float),
    )
    overall.update({
        "alpha": alpha,
        "model_variant": "merchant_features" if include_merchant else "baseline",
        "merchant_features_used": include_merchant,
        "feature_count": len(features.columns),
        "train_start": str(frame.loc[train_mask, "report_date"].min().date()),
        "train_end": str(frame.loc[train_mask, "report_date"].max().date()),
        "test_start": str(min(test_dates).date()),
        "test_end": str(max(test_dates).date()),
    })

    warehouse_metrics = validation_predictions.groupby("warehouse").apply(
        lambda g: pd.Series({
            "actual_total": g[TARGET].sum(),
            "predicted_total": g["predicted_pickup_count"].sum(),
            "mae": np.mean(np.abs(g["error"])),
            "wmape": np.sum(np.abs(g["error"])) / max(g[TARGET].sum(), 1),
        }),
        include_groups=False,
    ).reset_index().sort_values("actual_total", ascending=False)

    final_model = fit_ridge(features, frame[TARGET], alpha)
    return {
        "final_model": final_model,
        "validation_predictions": validation_predictions,
        "warehouse_metrics": warehouse_metrics,
        "overall": overall,
        "include_merchant": include_merchant,
    }


def run_forecast_model() -> None:
    summary = pd.read_excel(BASE_DIR / "cleaned_pickup_merchant_share.xlsx", sheet_name="self_pickup_summary")
    region = pd.read_excel(BASE_DIR / "cleaned_pickup_merchant_share.xlsx", sheet_name="self_pickup_region_share")
    summary["report_date"] = pd.to_datetime(summary["report_date"])
    region["report_date"] = pd.to_datetime(region["report_date"])
    region["warehouse"] = region["warehouse"].astype(str).str.strip()

    total_model = train_total_model(summary)
    frame = build_model_frame(summary, region)
    candidates = [
        train_and_backtest(frame, include_merchant=False),
        train_and_backtest(frame, include_merchant=True),
    ]
    chosen = min(candidates, key=lambda item: item["overall"]["wmape"])

    final_model = chosen["final_model"]
    validation_predictions = chosen["validation_predictions"]
    warehouse_metrics = chosen["warehouse_metrics"]
    overall = chosen["overall"]
    include_merchant = bool(chosen["include_merchant"])
    future = create_future_forecast(
        final_model,
        frame,
        days=7,
        include_merchant=include_merchant,
        total_forecast=total_model["future"],
    )
    comparison = pd.DataFrame([candidate["overall"] for candidate in candidates]).sort_values("wmape")

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    write_forecast_snapshot(summary, future, overall, total_model["metrics"])
    validation_predictions.to_csv(OUTPUT_DIR / "validation_predictions.csv", index=False)
    warehouse_metrics.to_csv(OUTPUT_DIR / "warehouse_validation_metrics.csv", index=False)
    future.to_csv(OUTPUT_DIR / "next_7_day_forecast.csv", index=False)
    pd.DataFrame([overall]).to_csv(OUTPUT_DIR / "overall_metrics.csv", index=False)
    comparison.to_csv(OUTPUT_DIR / "model_comparison.csv", index=False)
    total_model["validation"].to_csv(OUTPUT_DIR / "total_pickup_validation.csv", index=False)
    total_model["future"].to_csv(OUTPUT_DIR / "next_7_day_total_pickup_forecast.csv", index=False)
    pd.DataFrame([total_model["metrics"]]).to_csv(OUTPUT_DIR / "total_pickup_metrics.csv", index=False)
    total_model["comparison"].to_csv(OUTPUT_DIR / "total_pickup_model_comparison.csv", index=False)
    np.savez(OUTPUT_DIR / "pickup_ridge_model.npz", coefficients=final_model.coefficients, alpha=np.array([final_model.alpha]))
    (OUTPUT_DIR / "pickup_ridge_model_metadata.json").write_text(
        json.dumps({
            "alpha": final_model.alpha,
            "model_variant": overall["model_variant"],
            "merchant_features_used": include_merchant,
            "merchant_feature_columns": MERCHANT_FEATURE_COLUMNS if include_merchant else [],
            "feature_columns": final_model.feature_columns,
            "numeric_columns": final_model.numeric_columns,
            "means": final_model.means,
            "stds": final_model.stds,
            "target": TARGET,
            "source_file": "cleaned_pickup_merchant_share.xlsx",
        }, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def build_region_mapping() -> pd.DataFrame:
    previous_detail = OUTPUT_DIR / "next_7_day_forecast_by_region_detail.csv"
    if previous_detail.exists():
        detail = pd.read_csv(previous_detail)
        if {"warehouse", "region"}.issubset(detail.columns):
            mapping = detail[["warehouse", "region"]].dropna().drop_duplicates("warehouse", keep="first")
            if not mapping.empty:
                return mapping

    rows = []
    for region, warehouses in DEFAULT_REGION_MAP.items():
        for warehouse in warehouses:
            rows.append({"warehouse": warehouse, "region": region})
    return pd.DataFrame(rows)


def run_region_aggregation(source_file: Path | None) -> None:
    mapping = build_region_mapping()
    forecast = pd.read_csv(OUTPUT_DIR / "next_7_day_forecast.csv", parse_dates=["report_date"])
    forecast = forecast[forecast["warehouse"] != "TOTAL"].copy()
    detail = forecast.merge(mapping, on="warehouse", how="left")
    missing = sorted(detail.loc[detail["region"].isna(), "warehouse"].unique())
    if missing:
        raise ValueError(f"These warehouses are missing region mapping: {missing}")

    detail = detail[["report_date", "region", "warehouse", "scenario_confirmed_pickup_orders", "predicted_pickup_count"]].sort_values(["report_date", "region", "warehouse"])
    by_region = detail.groupby(["report_date", "region"], as_index=False).agg(
        scenario_confirmed_pickup_orders=("scenario_confirmed_pickup_orders", "first"),
        predicted_pickup_count=("predicted_pickup_count", "sum"),
    )
    by_region["share_of_daily_total"] = by_region["predicted_pickup_count"] / by_region["scenario_confirmed_pickup_orders"]
    totals = by_region.groupby("report_date", as_index=False).agg(
        scenario_confirmed_pickup_orders=("scenario_confirmed_pickup_orders", "first"),
        predicted_pickup_count=("predicted_pickup_count", "sum"),
    ).assign(region="TOTAL", share_of_daily_total=1.0)
    by_region = pd.concat([by_region, totals], ignore_index=True).sort_values(["report_date", "region"])
    by_region.to_csv(OUTPUT_DIR / "next_7_day_forecast_by_region.csv", index=False)
    detail.to_csv(OUTPUT_DIR / "next_7_day_forecast_by_region_detail.csv", index=False)


def read_latest_summary() -> tuple[str, int]:
    summary = pd.read_excel(BASE_DIR / "cleaned_pickup_merchant_share.xlsx", sheet_name="self_pickup_summary")
    summary["report_date"] = pd.to_datetime(summary["report_date"])
    latest_date = summary["report_date"].max().strftime("%m-%d")
    return latest_date, len(summary)


def print_terminal_tables() -> None:
    output_dir = BASE_DIR / "outputs" / "pickup_model"
    metrics = pd.read_csv(output_dir / "overall_metrics.csv")
    total_metrics_path = output_dir / "total_pickup_metrics.csv"
    total_metrics = pd.read_csv(total_metrics_path) if total_metrics_path.exists() else pd.DataFrame()
    comparison_path = output_dir / "model_comparison.csv"
    comparison = pd.read_csv(comparison_path) if comparison_path.exists() else pd.DataFrame()

    total = pd.read_csv(output_dir / "next_7_day_forecast.csv")
    total = total[total["warehouse"] == "TOTAL"].copy()
    total["report_date"] = pd.to_datetime(total["report_date"]).dt.strftime("%m-%d")
    total = total[["report_date", "predicted_pickup_count"]].rename(
        columns={"report_date": "Date", "predicted_pickup_count": "Total forecast"}
    )

    region = pd.read_csv(output_dir / "next_7_day_forecast_by_region.csv")
    region["report_date"] = pd.to_datetime(region["report_date"]).dt.strftime("%m-%d")
    region = region[region["region"] != "TOTAL"].copy()
    region_wide = (
        region.pivot_table(
            index="report_date",
            columns="region",
            values="predicted_pickup_count",
            aggfunc="sum",
            fill_value=0,
        )
        .reset_index()
        .rename(columns={"report_date": "Date"})
    )
    preferred_regions = ["ATL", "MIA", "JFK", "DFW", "ORD", "LAX", "BAY", "DEN", "SEA"]
    region_columns = [col for col in preferred_regions if col in region_wide.columns]
    other_columns = [col for col in region_wide.columns if col not in ["Date", *region_columns]]
    region_wide = region_wide[["Date", *region_columns, *other_columns]]

    latest_date, summary_rows = read_latest_summary()

    print("\n" + "=" * 64)
    print("Self-pickup next 7-day forecast")
    print("=" * 64)
    model_variant = metrics.loc[0, "model_variant"] if "model_variant" in metrics.columns else "baseline"
    print(f"Latest data: {latest_date} | Data days: {summary_rows} | Model: {model_variant} | WMAPE: {float(metrics.loc[0, 'wmape']) * 100:.2f}%")
    if not total_metrics.empty:
        total_variant = total_metrics.loc[0, "model_variant"] if "model_variant" in total_metrics.columns else "history_only"
        print(f"Total model: {total_variant} Ridge | Recent 7-day WMAPE: {float(total_metrics.loc[0, 'wmape']) * 100:.2f}% | MAE: {float(total_metrics.loc[0, 'mae']):.0f}")

    if not comparison.empty:
        compare_display = comparison[["model_variant", "feature_count", "wmape", "mae", "rmse"]].copy()
        compare_display["wmape"] = (compare_display["wmape"] * 100).map(lambda value: f"{value:.2f}%")
        compare_display["mae"] = compare_display["mae"].round(2)
        compare_display["rmse"] = compare_display["rmse"].round(2)
        compare_display = compare_display.rename(columns={
            "model_variant": "Candidate model",
            "feature_count": "Feature count",
            "wmape": "WMAPE",
            "mae": "MAE",
            "rmse": "RMSE",
        })
        print("\nModel comparison")
        print("-" * 64)
        print(compare_display.to_string(index=False))

    print("\nTotal forecast")
    print("-" * 64)
    print(total.to_string(index=False))

    print("\nRegional forecast")
    print("-" * 64)
    print(region_wide.to_string(index=False))


def main() -> None:
    source_file = find_latest_source_file()
    run_pickup_cleaning(source_file)
    run_forecast_model()
    run_region_aggregation(source_file)
    print_terminal_tables()


if __name__ == "__main__":
    main()
