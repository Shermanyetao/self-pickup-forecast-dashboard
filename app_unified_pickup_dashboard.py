from __future__ import annotations

import importlib.util
import sys
import traceback
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st


BASE_DIR = Path(__file__).resolve().parent
MAIN_WORKBOOK = BASE_DIR / "整理后_自提货与商家占比.xlsx"
MERCHANT_WORKBOOK = BASE_DIR / "商家占比_整理结果.xlsx"
MODEL_OUTPUT_DIR = BASE_DIR / "outputs" / "pickup_model"

REGION_MAP = {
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
WAREHOUSE_TO_REGION = {warehouse: region for region, warehouses in REGION_MAP.items() for warehouse in warehouses}


def file_mtime(path: Path) -> float:
    return path.stat().st_mtime if path.exists() else 0.0


@st.cache_data(show_spinner=False)
def read_workbooks(main_mtime: float, merchant_mtime: float) -> dict[str, pd.DataFrame]:
    del main_mtime, merchant_mtime
    data: dict[str, pd.DataFrame] = {}
    if MAIN_WORKBOOK.exists():
        data["summary"] = pd.read_excel(MAIN_WORKBOOK, sheet_name="self_pickup_summary")
        data["region"] = pd.read_excel(MAIN_WORKBOOK, sheet_name="self_pickup_region_share")
        data["main_region_merchant"] = pd.read_excel(MAIN_WORKBOOK, sheet_name="region_merchant_share")
        data["main_atl_merchant"] = pd.read_excel(MAIN_WORKBOOK, sheet_name="atl_merchant_share")
        data["main_self_pickup_merchant"] = pd.read_excel(MAIN_WORKBOOK, sheet_name="self_pickup_merchant_share")
    if MERCHANT_WORKBOOK.exists():
        data["region_merchant"] = pd.read_excel(MERCHANT_WORKBOOK, sheet_name="region_merchant_share")
        data["atl_merchant"] = pd.read_excel(MERCHANT_WORKBOOK, sheet_name="atl_merchant_share")
        data["self_pickup_merchant"] = pd.read_excel(MERCHANT_WORKBOOK, sheet_name="self_pickup_merchant_share")
    return normalize_data(data)


@st.cache_data(show_spinner=False)
def read_model_outputs(output_mtimes: tuple[float, ...]) -> dict[str, pd.DataFrame]:
    del output_mtimes
    files = {
        "future": MODEL_OUTPUT_DIR / "next_7_day_forecast.csv",
        "future_region": MODEL_OUTPUT_DIR / "next_7_day_forecast_by_region.csv",
        "overall_metrics": MODEL_OUTPUT_DIR / "overall_metrics.csv",
        "total_metrics": MODEL_OUTPUT_DIR / "total_pickup_metrics.csv",
        "model_comparison": MODEL_OUTPUT_DIR / "model_comparison.csv",
    }
    data = {}
    for key, path in files.items():
        if path.exists():
            data[key] = pd.read_csv(path)
    return data


def normalize_data(data: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    for key, frame in list(data.items()):
        frame = frame.copy()
        if "report_date" in frame.columns:
            frame["report_date"] = pd.to_datetime(frame["report_date"], errors="coerce")
            frame = frame.dropna(subset=["report_date"])
            frame["date_label"] = frame["report_date"].dt.strftime("%m-%d")
        if "warehouse" in frame.columns:
            frame["warehouse"] = frame["warehouse"].astype(str).str.strip()
            frame["region"] = frame["warehouse"].map(WAREHOUSE_TO_REGION).fillna(frame["warehouse"])
        for col in [
            "total_orders", "candidate_199_orders", "confirmed_pickup_orders", "pickup_rate",
            "pickup_count", "share_of_total_orders", "share_of_total_pickup", "share",
            "order_count", "atl_local_190_199", "atl_total_190_199", "atl_local_share",
        ]:
            if col in frame.columns:
                frame[col] = pd.to_numeric(frame[col], errors="coerce").fillna(0)
        data[key] = frame
    return data


def latest_raw_file() -> Path | None:
    candidates = []
    for path in BASE_DIR.glob("*自提货占比*商家占比*.xlsx"):
        if path.name.startswith(".~"):
            continue
        if path.name in {MAIN_WORKBOOK.name, MERCHANT_WORKBOOK.name}:
            continue
        candidates.append(path)
    return max(candidates, key=lambda p: p.stat().st_mtime) if candidates else None


def import_module_from_file(module_name: str, file_path: Path):
    spec = importlib.util.spec_from_file_location(module_name, file_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Cannot import {file_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


def run_daily_update(source_file: Path | None) -> str:
    log = StringIO()
    with redirect_stdout(log):
        if source_file is not None:
            pickup = import_module_from_file("pickup_cleaning_dashboard", BASE_DIR / "Pick up.py")
            pickup.EXCEL_PATH = str(source_file)
            pickup.OUTPUT_PATH = str(MAIN_WORKBOOK)
            pickup.MERCHANT_ONLY_OUTPUT_PATH = str(MERCHANT_WORKBOOK)
            pickup.APPEND_MODE = True
            pickup.main()

        forecast = import_module_from_file("forecast_dashboard", BASE_DIR / "forcast.py")
        forecast.run_forecast_model()
        forecast.run_region_aggregation(source_file)
        forecast.print_terminal_tables()
    read_workbooks.clear()
    read_model_outputs.clear()
    return log.getvalue()


def fmt_int(value) -> str:
    return "-" if pd.isna(value) else f"{float(value):,.0f}"


def fmt_pct(value) -> str:
    return "-" if pd.isna(value) else f"{float(value) * 100:.2f}%"


def latest_date_filter(frame: pd.DataFrame, date) -> pd.DataFrame:
    return frame[frame["report_date"] == date].copy()


def base_chart_theme(chart: alt.Chart, height: int = 280) -> alt.Chart:
    return chart.properties(height=height).configure_axis(labelFontSize=12, titleFontSize=12).configure_legend(labelFontSize=12, titleFontSize=12)


def labeled_line(data: pd.DataFrame, y_col: str, y_title: str, label_col: str, color_col: str | None = None, height: int = 280) -> alt.Chart:
    encoding = {
        "x": alt.X("report_date:T", title="日期"),
        "y": alt.Y(f"{y_col}:Q", title=y_title),
        "tooltip": [
            alt.Tooltip("date_label:N", title="日期"),
            alt.Tooltip(f"{label_col}:N", title="数值"),
        ],
    }
    if color_col:
        encoding["color"] = alt.Color(f"{color_col}:N", title="类型")

    line = alt.Chart(data).mark_line(point=True).encode(**encoding)
    text = alt.Chart(data).mark_text(dy=-12, fontSize=11, fontWeight="bold").encode(
        x=alt.X("report_date:T"),
        y=alt.Y(f"{y_col}:Q"),
        text=alt.Text(f"{label_col}:N"),
        color=alt.Color(f"{color_col}:N", legend=None) if color_col else alt.value("#2f3b52"),
    )
    return base_chart_theme(line + text, height)


def end_labeled_line(data: pd.DataFrame, y_col: str, y_title: str, label_col: str, color_col: str, height: int = 280) -> alt.Chart:
    line = alt.Chart(data).mark_line(point=True).encode(
        x=alt.X("report_date:T", title="日期"),
        y=alt.Y(f"{y_col}:Q", title=y_title),
        color=alt.Color(f"{color_col}:N", title="类型"),
        tooltip=[
            alt.Tooltip("date_label:N", title="日期"),
            alt.Tooltip(f"{color_col}:N", title="类型"),
            alt.Tooltip(f"{label_col}:N", title="数值"),
        ],
    )
    last_points = data.loc[data.groupby(color_col)["report_date"].idxmax()].copy()
    text = alt.Chart(last_points).mark_text(dx=8, align="left", fontSize=12, fontWeight="bold").encode(
        x=alt.X("report_date:T"),
        y=alt.Y(f"{y_col}:Q"),
        text=alt.Text(f"{label_col}:N"),
        color=alt.Color(f"{color_col}:N", legend=None),
    )
    return base_chart_theme(line + text, height)


def labeled_vertical_bar(data: pd.DataFrame, x_col: str, y_col: str, y_title: str, label_col: str, color_col: str | None = None, height: int = 280) -> alt.Chart:
    encoding = {
        "x": alt.X(f"{x_col}:N", title="日期" if x_col == "date_label" else x_col, sort=None),
        "y": alt.Y(f"{y_col}:Q", title=y_title),
        "tooltip": [
            alt.Tooltip(f"{x_col}:N", title="类别"),
            alt.Tooltip(f"{label_col}:N", title="数值"),
        ],
    }
    if color_col:
        encoding["color"] = alt.Color(f"{color_col}:N", title=color_col)

    bar = alt.Chart(data).mark_bar().encode(**encoding)
    text = alt.Chart(data).mark_text(dy=-7, fontSize=11, fontWeight="bold").encode(
        x=alt.X(f"{x_col}:N", sort=None),
        y=alt.Y(f"{y_col}:Q"),
        text=alt.Text(f"{label_col}:N"),
        color=alt.value("#1f2937"),
    )
    return base_chart_theme(bar + text, height)


def render_top_metrics(data: dict[str, pd.DataFrame], model_data: dict[str, pd.DataFrame]) -> None:
    summary = data.get("summary", pd.DataFrame())
    if summary.empty:
        st.warning("没有找到整理后数据，请先运行每日更新。")
        return

    latest = summary.sort_values("report_date").iloc[-1]
    latest_date = latest["report_date"]
    raw = latest_raw_file()

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("最新数据日期", latest_date.strftime("%m-%d"))
    c2.metric("总货量", fmt_int(latest["total_orders"]))
    c3.metric("自提货量", fmt_int(latest["confirmed_pickup_orders"]))
    c4.metric("自提占比", fmt_pct(latest["pickup_rate"]))
    c5.metric("候选199单量", fmt_int(latest["candidate_199_orders"]))

    model_text = []
    overall = model_data.get("overall_metrics", pd.DataFrame())
    total_metrics = model_data.get("total_metrics", pd.DataFrame())
    if not overall.empty:
        model_text.append(f"仓库模型 WMAPE {fmt_pct(overall.loc[0, 'wmape'])}")
    if not total_metrics.empty:
        model_text.append(f"总量模型 WMAPE {fmt_pct(total_metrics.loc[0, 'wmape'])}, MAE {fmt_int(total_metrics.loc[0, 'mae'])}")
    source_text = f"最新原始文件: {raw.name}" if raw else "没有识别到原始 Excel"
    st.caption(f"{source_text} | " + " | ".join(model_text))


def render_pickup_overview(data: dict[str, pd.DataFrame]) -> None:
    summary = data.get("summary", pd.DataFrame())
    region = data.get("region", pd.DataFrame())
    if summary.empty or region.empty:
        st.info("自提货数据不足。")
        return

    latest_date = summary["report_date"].max()
    latest_region = latest_date_filter(region, latest_date)

    left, right = st.columns([1.15, 1])
    with left:
        trend = summary.sort_values("report_date")
        trend_long = trend.melt(
            id_vars=["report_date", "date_label"],
            value_vars=["total_orders", "confirmed_pickup_orders"],
            var_name="type",
            value_name="orders",
        )
        trend_long["type"] = trend_long["type"].replace({
            "total_orders": "总货量",
            "confirmed_pickup_orders": "自提货量",
        })
        trend_long["label"] = trend_long["orders"].map(lambda value: f"{value:,.0f}")
        st.altair_chart(end_labeled_line(trend_long, "orders", "单量", "label", color_col="type"), width="stretch")

    with right:
        rate_data = summary.sort_values("report_date").copy()
        rate_data["label"] = rate_data["pickup_rate"].map(lambda value: f"{value * 100:.1f}%")
        rate_bar = alt.Chart(rate_data).mark_line(point=True).encode(
            x=alt.X("report_date:T", title="日期"),
            y=alt.Y("pickup_rate:Q", title="自提占比", axis=alt.Axis(format="%")),
            tooltip=[alt.Tooltip("date_label:N", title="日期"), alt.Tooltip("label:N", title="自提占比")],
        )
        rate_last = rate_data[rate_data["report_date"] == rate_data["report_date"].max()]
        rate_text = alt.Chart(rate_last).mark_text(dx=8, align="left", fontSize=12, fontWeight="bold").encode(
            x=alt.X("report_date:T"),
            y=alt.Y("pickup_rate:Q"),
            text=alt.Text("label:N"),
            color=alt.value("#1f2937"),
        )
        st.altair_chart(base_chart_theme(rate_bar + rate_text), width="stretch")

    by_region = latest_region.groupby("region", as_index=False).agg(pickup_count=("pickup_count", "sum"))
    by_region["share"] = by_region["pickup_count"] / max(by_region["pickup_count"].sum(), 1)
    by_region["label"] = by_region["pickup_count"].map(lambda value: f"{value:,.0f}")
    by_region = by_region.sort_values("pickup_count", ascending=False)
    chart = alt.Chart(by_region).mark_bar().encode(
        y=alt.Y("region:N", title="大区", sort="-x"),
        x=alt.X("pickup_count:Q", title="自提货量"),
        color=alt.Color("region:N", title="大区", legend=None),
        tooltip=[
            alt.Tooltip("region:N", title="大区"),
            alt.Tooltip("pickup_count:Q", title="自提货量", format=",.0f"),
            alt.Tooltip("share:Q", title="占比", format=".2%"),
        ],
    )
    text = alt.Chart(by_region).mark_text(dx=5, align="left", baseline="middle", fontSize=12, fontWeight="bold").encode(
        y=alt.Y("region:N", sort="-x"),
        x=alt.X("pickup_count:Q"),
        text=alt.Text("label:N"),
        color=alt.value("#1f2937"),
    )
    st.altair_chart(base_chart_theme(chart + text, 330), width="stretch")

    display = latest_region.sort_values("pickup_count", ascending=False)[[
        "region", "warehouse", "pickup_count", "share_of_total_pickup", "share_of_total_orders"
    ]].rename(columns={
        "region": "大区",
        "warehouse": "仓库",
        "pickup_count": "自提货量",
        "share_of_total_pickup": "自提内占比",
        "share_of_total_orders": "总货量占比",
    })
    st.dataframe(display, width="stretch", hide_index=True)


def merchant_rank_frame(frame: pd.DataFrame, latest_only: bool, selected_region: str | None = None) -> pd.DataFrame:
    if frame.empty:
        return frame
    data = frame.copy()
    if latest_only:
        data = latest_date_filter(data, data["report_date"].max())
    if selected_region and selected_region != "全部":
        data = data[data["region"] == selected_region]
    grouped = data.groupby(["merchant_name", "merchant_id"], as_index=False).agg(
        order_count=("order_count", "sum"),
        share=("share", "mean"),
    )
    return grouped.sort_values("order_count", ascending=False)


def merchant_option_labels(rank: pd.DataFrame) -> pd.DataFrame:
    if rank.empty:
        return pd.DataFrame(columns=["merchant_name", "merchant_id", "label"])
    return (
        rank[["merchant_name", "merchant_id"]]
        .drop_duplicates()
        .assign(label=lambda df: df["merchant_name"].astype(str) + " (" + df["merchant_id"].astype(str) + ")")
    )


def selected_merchant_id(options: pd.DataFrame, label: str) -> str:
    row = options.loc[options["label"] == label].iloc[0]
    return str(row["merchant_id"])


def merchant_history_frame(frame: pd.DataFrame, merchant_id: str, selected_region: str | None = None) -> pd.DataFrame:
    if frame.empty:
        return frame
    scope = frame.copy()
    if selected_region and selected_region != "全部" and "region" in scope.columns:
        scope = scope[scope["region"] == selected_region]
    daily_total = scope.groupby("report_date", as_index=False).agg(scope_orders=("order_count", "sum"))
    merchant = scope[scope["merchant_id"].astype(str) == str(merchant_id)].groupby("report_date", as_index=False).agg(
        order_count=("order_count", "sum"),
    )
    history = daily_total.merge(merchant, on="report_date", how="left")
    history["order_count"] = history["order_count"].fillna(0)
    history["share"] = history["order_count"] / history["scope_orders"].replace(0, pd.NA)
    history["date_label"] = history["report_date"].dt.strftime("%m-%d")
    history["order_label"] = history["order_count"].map(lambda value: f"{value:,.0f}")
    history["share_label"] = history["share"].map(lambda value: f"{value * 100:.1f}%" if pd.notna(value) else "-")
    return history.sort_values("report_date")


def merchant_rank_chart(rank: pd.DataFrame, height: int = 360) -> alt.Chart:
    chart = alt.Chart(rank).mark_bar().encode(
        y=alt.Y("merchant_name:N", title="商家", sort="-x"),
        x=alt.X("order_count:Q", title="单量"),
        tooltip=[
            alt.Tooltip("merchant_name:N", title="商家"),
            alt.Tooltip("merchant_id:N", title="Merchant ID"),
            alt.Tooltip("order_count:Q", title="单量", format=",.0f"),
            alt.Tooltip("share:Q", title="占比", format=".2%"),
        ],
    )
    text = alt.Chart(rank).mark_text(dx=4, align="left", baseline="middle", fontSize=11, fontWeight="bold").encode(
        y=alt.Y("merchant_name:N", sort="-x"),
        x=alt.X("order_count:Q"),
        text=alt.Text("label:N"),
        color=alt.value("#1f2937"),
    )
    return base_chart_theme(chart + text, height)


def merchant_trend_charts(history: pd.DataFrame, height: int = 250) -> tuple[alt.Chart, alt.Chart]:
    share_line = alt.Chart(history).mark_line(point=True, color="#2563eb").encode(
        x=alt.X("report_date:T", title="日期"),
        y=alt.Y("share:Q", title="占比", axis=alt.Axis(format="%")),
        tooltip=[
            alt.Tooltip("date_label:N", title="日期"),
            alt.Tooltip("order_count:Q", title="单量", format=",.0f"),
            alt.Tooltip("share_label:N", title="占比"),
        ],
    )
    share_text = alt.Chart(history).mark_text(dy=-12, fontSize=11, fontWeight="bold", color="#2563eb").encode(
        x=alt.X("report_date:T"),
        y=alt.Y("share:Q"),
        text=alt.Text("share_label:N"),
    )
    order_bar = alt.Chart(history).mark_bar(color="#7c3aed").encode(
        x=alt.X("date_label:N", title="日期", sort=None),
        y=alt.Y("order_count:Q", title="单量"),
        tooltip=[
            alt.Tooltip("date_label:N", title="日期"),
            alt.Tooltip("order_label:N", title="单量"),
        ],
    )
    return base_chart_theme(share_line + share_text, height), base_chart_theme(order_bar, height)


def render_merchant_dashboard(data: dict[str, pd.DataFrame]) -> None:
    atl = data.get("atl_merchant", data.get("main_atl_merchant", pd.DataFrame()))
    region = data.get("region_merchant", data.get("main_region_merchant", pd.DataFrame()))
    pickup_merchant = data.get("self_pickup_merchant", data.get("main_self_pickup_merchant", pd.DataFrame()))

    if atl.empty and region.empty and pickup_merchant.empty:
        st.info("商家数据不足。")
        return

    control_left, control_right = st.columns([1, 2])
    with control_left:
        top_n = st.slider("图表显示 Top N 商家", min_value=5, max_value=100, value=20, step=5)
    with control_right:
        regions = ["全部"] + sorted(region["region"].dropna().unique().tolist()) if not region.empty else ["全部"]
        selected_region = st.selectbox("大区范围", regions)

    top_atl = merchant_rank_frame(atl, True).head(top_n) if not atl.empty else pd.DataFrame()
    top_region = merchant_rank_frame(region, True, selected_region).head(top_n) if not region.empty else pd.DataFrame()
    if not top_atl.empty:
        top_atl["label"] = top_atl["order_count"].map(lambda value: f"{value:,.0f}")
    if not top_region.empty:
        top_region["label"] = top_region["order_count"].map(lambda value: f"{value:,.0f}")

    st.subheader("最新商家排行")
    rank_left, rank_right = st.columns(2)
    with rank_left:
        st.markdown("**ATL 商家**")
        if not top_atl.empty:
            st.altair_chart(merchant_rank_chart(top_atl), width="stretch")
        else:
            st.info("ATL 商家数据不足。")
    with rank_right:
        st.markdown("**大区**")
        if not top_region.empty:
            st.altair_chart(merchant_rank_chart(top_region), width="stretch")
        else:
            st.info("大区数据不足。")

    st.subheader("商家历史趋势")
    trend_left, trend_right = st.columns(2)
    with trend_left:
        atl_options = merchant_option_labels(top_atl)
        if not atl_options.empty:
            atl_label = st.selectbox("ATL 商家", atl_options["label"].tolist())
            atl_history = merchant_history_frame(atl, selected_merchant_id(atl_options, atl_label))
            atl_share_chart, atl_order_chart = merchant_trend_charts(atl_history)
            st.altair_chart(atl_share_chart, width="stretch")
            st.altair_chart(atl_order_chart, width="stretch")
        else:
            st.info("没有可选的 ATL 商家。")

    with trend_right:
        region_options = merchant_option_labels(top_region)
        if not region_options.empty:
            region_label = st.selectbox("大区", region_options["label"].tolist())
            region_history = merchant_history_frame(region, selected_merchant_id(region_options, region_label), selected_region)
            region_share_chart, region_order_chart = merchant_trend_charts(region_history)
            st.altair_chart(region_share_chart, width="stretch")
            st.altair_chart(region_order_chart, width="stretch")
        else:
            st.info("没有可选的大区。")

    if not pickup_merchant.empty:
        st.subheader("具体商家 ATL 本地趋势")
        latest = latest_date_filter(pickup_merchant, pickup_merchant["report_date"].max())
        latest = latest.sort_values("atl_local_190_199", ascending=False)
        merchant_options = (
            latest[["merchant_name", "merchant_id"]]
            .drop_duplicates()
            .assign(label=lambda df: df["merchant_name"].astype(str) + " (" + df["merchant_id"].astype(str) + ")")
        )

        selected_label = st.selectbox("选择商家查看趋势", merchant_options["label"].tolist())
        selected_merchant = merchant_options.loc[merchant_options["label"] == selected_label].iloc[0]
        merchant_history = pickup_merchant[
            pickup_merchant["merchant_id"].astype(str) == str(selected_merchant["merchant_id"])
        ].copy()
        merchant_history["date_label"] = merchant_history["report_date"].dt.strftime("%m-%d")
        merchant_history["share_label"] = merchant_history["atl_local_share"].map(lambda value: f"{value * 100:.1f}%" if pd.notna(value) else "-")

        trend_col, volume_col = st.columns(2)
        with trend_col:
            share_line = alt.Chart(merchant_history).mark_line(point=True, color="#0f766e").encode(
                x=alt.X("report_date:T", title="日期"),
                y=alt.Y("atl_local_share:Q", title="本地占比", axis=alt.Axis(format="%")),
                tooltip=[
                    alt.Tooltip("date_label:N", title="日期"),
                    alt.Tooltip("atl_local_190_199:Q", title="ATL 本地", format=",.0f"),
                    alt.Tooltip("atl_total_190_199:Q", title="ATL 总量", format=",.0f"),
                    alt.Tooltip("share_label:N", title="本地占比"),
                ],
            )
            share_text = alt.Chart(merchant_history).mark_text(dy=-12, fontSize=11, fontWeight="bold", color="#0f766e").encode(
                x=alt.X("report_date:T"),
                y=alt.Y("atl_local_share:Q"),
                text=alt.Text("share_label:N"),
            )
            st.altair_chart(base_chart_theme(share_line + share_text, 300), width="stretch")

        with volume_col:
            volume = merchant_history.melt(
                id_vars=["report_date", "date_label"],
                value_vars=["atl_local_190_199", "atl_total_190_199"],
                var_name="type",
                value_name="orders",
            )
            volume["type"] = volume["type"].replace({
                "atl_local_190_199": "ATL 本地",
                "atl_total_190_199": "ATL 总量",
            })
            volume_chart = alt.Chart(volume).mark_bar().encode(
                x=alt.X("date_label:N", title="日期", sort=None),
                y=alt.Y("orders:Q", title="单量"),
                color=alt.Color("type:N", title="类型"),
                tooltip=[
                    alt.Tooltip("date_label:N", title="日期"),
                    alt.Tooltip("type:N", title="类型"),
                    alt.Tooltip("orders:Q", title="单量", format=",.0f"),
                ],
            )
            st.altair_chart(base_chart_theme(volume_chart, 300), width="stretch")

        st.dataframe(
            merchant_history[[
                "date_label", "merchant_name", "merchant_id",
                "atl_local_190_199", "atl_total_190_199", "atl_local_share",
            ]].rename(columns={
                "date_label": "日期",
                "merchant_name": "商家",
                "merchant_id": "Merchant ID",
                "atl_local_190_199": "ATL 本地",
                "atl_total_190_199": "ATL 总量",
                "atl_local_share": "本地占比",
            }),
            width="stretch",
            hide_index=True,
        )


def render_forecast(model_data: dict[str, pd.DataFrame]) -> None:
    future = model_data.get("future", pd.DataFrame())
    region = model_data.get("future_region", pd.DataFrame())
    if future.empty:
        st.info("还没有 forecast 输出，先在左侧运行每日更新。")
        return

    future = future.copy()
    future["report_date"] = pd.to_datetime(future["report_date"])
    future["date_label"] = future["report_date"].dt.strftime("%m-%d")
    total = future[future["warehouse"] == "TOTAL"]
    if not total.empty:
        total = total.copy()
        total["label"] = total["predicted_pickup_count"].map(lambda value: f"{value:,.0f}")
        chart = labeled_vertical_bar(
            total,
            "date_label",
            "predicted_pickup_count",
            "预测自提货量",
            "label",
            height=280,
        )
        st.altair_chart(chart, width="stretch")

    if not region.empty:
        region = region.copy()
        region["report_date"] = pd.to_datetime(region["report_date"])
        region["date_label"] = region["report_date"].dt.strftime("%m-%d")
        region = region[region["region"] != "TOTAL"]
        region["label"] = region["predicted_pickup_count"].map(lambda value: f"{value:,.0f}")

        st.subheader("大区预测")
        selected_date = st.selectbox(
            "选择日期查看大区预测",
            region["date_label"].drop_duplicates().tolist(),
            index=0,
        )
        one_day = region[region["date_label"] == selected_date].sort_values("predicted_pickup_count", ascending=False).copy()
        chart = alt.Chart(one_day).mark_bar().encode(
            y=alt.Y("region:N", title="大区", sort="-x"),
            x=alt.X("predicted_pickup_count:Q", title="预测自提货量"),
            color=alt.Color("region:N", title="大区", legend=None),
            tooltip=[
                alt.Tooltip("date_label:N", title="日期"),
                alt.Tooltip("region:N", title="大区"),
                alt.Tooltip("predicted_pickup_count:Q", title="预测自提货量", format=",.0f"),
                alt.Tooltip("share_of_daily_total:Q", title="占比", format=".2%"),
            ],
        )
        text = alt.Chart(one_day).mark_text(dx=5, align="left", baseline="middle", fontSize=12, fontWeight="bold").encode(
            y=alt.Y("region:N", sort="-x"),
            x=alt.X("predicted_pickup_count:Q"),
            text=alt.Text("label:N"),
            color=alt.value("#1f2937"),
        )
        st.altair_chart(base_chart_theme(chart + text, 360), width="stretch")

        heatmap_data = region.copy()
        heatmap_data["share_label"] = heatmap_data["share_of_daily_total"].map(lambda value: f"{value * 100:.1f}%")
        heatmap = alt.Chart(heatmap_data).mark_rect().encode(
            x=alt.X("date_label:N", title="日期", sort=None),
            y=alt.Y("region:N", title="大区"),
            color=alt.Color("predicted_pickup_count:Q", title="预测量", scale=alt.Scale(scheme="blues")),
            tooltip=[
                alt.Tooltip("date_label:N", title="日期"),
                alt.Tooltip("region:N", title="大区"),
                alt.Tooltip("predicted_pickup_count:Q", title="预测量", format=",.0f"),
                alt.Tooltip("share_label:N", title="占比"),
            ],
        )
        heat_text = alt.Chart(heatmap_data).mark_text(fontSize=10, fontWeight="bold").encode(
            x=alt.X("date_label:N", sort=None),
            y=alt.Y("region:N"),
            text=alt.Text("label:N"),
            color=alt.condition("datum.predicted_pickup_count > 5500", alt.value("white"), alt.value("#1f2937")),
        )
        st.altair_chart(base_chart_theme(heatmap + heat_text, 330), width="stretch")

        pivot = region.pivot_table(index="date_label", columns="region", values="predicted_pickup_count", aggfunc="sum", fill_value=0).reset_index()
        st.dataframe(pivot, width="stretch", hide_index=True)

    comparison = model_data.get("model_comparison", pd.DataFrame())
    if not comparison.empty:
        st.subheader("模型对比")
        display = comparison.copy()
        for col in ["wmape", "mape"]:
            if col in display.columns:
                display[col] = display[col].map(lambda x: f"{x * 100:.2f}%")
        st.dataframe(display, width="stretch", hide_index=True)


def render_status(data: dict[str, pd.DataFrame], model_data: dict[str, pd.DataFrame]) -> None:
    rows = []
    for path in [MAIN_WORKBOOK, MERCHANT_WORKBOOK]:
        rows.append({
            "文件": path.name,
            "存在": "是" if path.exists() else "否",
            "更新时间": pd.to_datetime(file_mtime(path), unit="s").strftime("%Y-%m-%d %H:%M:%S") if path.exists() else "-",
        })
    for path in [
        MODEL_OUTPUT_DIR / "next_7_day_forecast.csv",
        MODEL_OUTPUT_DIR / "next_7_day_forecast_by_region.csv",
        MODEL_OUTPUT_DIR / "overall_metrics.csv",
        MODEL_OUTPUT_DIR / "total_pickup_metrics.csv",
    ]:
        rows.append({
            "文件": path.name,
            "存在": "是" if path.exists() else "否",
            "更新时间": pd.to_datetime(file_mtime(path), unit="s").strftime("%Y-%m-%d %H:%M:%S") if path.exists() else "-",
        })
    st.dataframe(rows, width="stretch", hide_index=True)

    st.subheader("已载入数据行数")
    counts = [{"数据表": key, "行数": len(frame)} for key, frame in {**data, **model_data}.items()]
    st.dataframe(counts, width="stretch", hide_index=True)


def main() -> None:
    st.set_page_config(page_title="自提货 & 商家占比 Dashboard", layout="wide")
    st.title("自提货 & 商家占比 Dashboard")

    model_paths = [
        MODEL_OUTPUT_DIR / "next_7_day_forecast.csv",
        MODEL_OUTPUT_DIR / "next_7_day_forecast_by_region.csv",
        MODEL_OUTPUT_DIR / "overall_metrics.csv",
        MODEL_OUTPUT_DIR / "total_pickup_metrics.csv",
        MODEL_OUTPUT_DIR / "model_comparison.csv",
    ]
    data = read_workbooks(file_mtime(MAIN_WORKBOOK), file_mtime(MERCHANT_WORKBOOK))
    model_data = read_model_outputs(tuple(file_mtime(path) for path in model_paths))

    with st.sidebar:
        st.header("更新")
        raw_file = latest_raw_file()
        st.write("识别到的最新原始文件")
        st.code(str(raw_file) if raw_file else "没有找到")
        if st.button("运行每日更新", type="primary", width="stretch", disabled=raw_file is None):
            with st.spinner("正在清洗 Excel、写入整理文件并刷新 forecast..."):
                try:
                    st.session_state["daily_update_log"] = run_daily_update(raw_file)
                    st.success("更新完成")
                    st.rerun()
                except Exception as exc:
                    st.error(f"更新失败: {exc}")
                    st.code(traceback.format_exc())
        if st.button("只刷新页面数据", width="stretch"):
            read_workbooks.clear()
            read_model_outputs.clear()
            st.rerun()

        st.divider()
        st.caption("数据缓存跟随文件更新时间变化。Excel 或 forecast CSV 被更新后，刷新页面就会读取新数据。")

    render_top_metrics(data, model_data)

    tab1, tab2, tab3, tab4, tab5 = st.tabs(["自提货总览", "商家占比", "未来预测", "数据状态", "运行日志"])
    with tab1:
        render_pickup_overview(data)
    with tab2:
        render_merchant_dashboard(data)
    with tab3:
        render_forecast(model_data)
    with tab4:
        render_status(data, model_data)
    with tab5:
        log = st.session_state.get("daily_update_log", "")
        st.code(log or "还没有在这个页面运行过每日更新。", language="text")


if __name__ == "__main__":
    main()
