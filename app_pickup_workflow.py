from __future__ import annotations

import importlib.util
import json
import shutil
import sys
import traceback
from contextlib import redirect_stdout
from datetime import datetime
from io import StringIO
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_WORKBOOK = BASE_DIR / "整理后_自提货与商家占比.xlsx"
MODEL_OUTPUT_DIR = BASE_DIR / "outputs" / "pickup_model"
UPLOAD_DIR = BASE_DIR / "uploads"


def import_module_from_file(module_name: str, file_path: Path):
    spec = importlib.util.spec_from_file_location(module_name, file_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Cannot import {file_path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


@st.cache_data(show_spinner=False)
def read_excel_sheet(path: str, sheet_name: str) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name=sheet_name)


@st.cache_data(show_spinner=False)
def read_csv(path: str) -> pd.DataFrame:
    return pd.read_csv(path)


def clear_dashboard_cache() -> None:
    read_excel_sheet.clear()
    read_csv.clear()


def latest_raw_files() -> list[Path]:
    files = []
    for path in BASE_DIR.glob("*自提货占比*商家占比*.xlsx"):
        if path.name.startswith(".~"):
            continue
        if path.name in {"整理后_自提货与商家占比.xlsx", "商家占比_整理结果.xlsx"}:
            continue
        files.append(path)
    return sorted(files, key=lambda item: item.stat().st_mtime, reverse=True)


def save_upload(uploaded_file) -> Path | None:
    if uploaded_file is None:
        return None
    UPLOAD_DIR.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = UPLOAD_DIR / f"{timestamp}_{uploaded_file.name}"
    with target.open("wb") as handle:
        shutil.copyfileobj(uploaded_file, handle)
    return target


def run_pickup_cleaning(source_file: Path) -> str:
    pickup = import_module_from_file("pickup_cleaning_app", BASE_DIR / "Pick up.py")
    pickup.EXCEL_PATH = str(source_file)
    pickup.OUTPUT_PATH = str(OUTPUT_WORKBOOK)
    pickup.APPEND_MODE = True

    buffer = StringIO()
    with redirect_stdout(buffer):
        pickup.main()
    clear_dashboard_cache()
    return buffer.getvalue()


def run_forecast(source_file: Path | None = None) -> str:
    forecast = import_module_from_file("pickup_forecast_app", BASE_DIR / "forcast.py")
    buffer = StringIO()
    with redirect_stdout(buffer):
        forecast.run_forecast_model()
        forecast.run_region_aggregation(source_file)
        forecast.print_terminal_tables()
    clear_dashboard_cache()
    return buffer.getvalue()


def run_full_workflow(source_file: Path) -> str:
    cleaning_log = run_pickup_cleaning(source_file)
    forecast_log = run_forecast(source_file)
    return cleaning_log + "\n" + forecast_log


def format_int(value) -> str:
    if pd.isna(value):
        return "-"
    return f"{float(value):,.0f}"


def format_percent(value) -> str:
    if pd.isna(value):
        return "-"
    return f"{float(value) * 100:.2f}%"


def load_dashboard_data() -> dict[str, pd.DataFrame]:
    data = {}
    if OUTPUT_WORKBOOK.exists():
        data["summary"] = read_excel_sheet(str(OUTPUT_WORKBOOK), "self_pickup_summary")
        data["region_history"] = read_excel_sheet(str(OUTPUT_WORKBOOK), "self_pickup_region_share")

    files = {
        "future": MODEL_OUTPUT_DIR / "next_7_day_forecast.csv",
        "future_region": MODEL_OUTPUT_DIR / "next_7_day_forecast_by_region.csv",
        "future_region_detail": MODEL_OUTPUT_DIR / "next_7_day_forecast_by_region_detail.csv",
        "validation": MODEL_OUTPUT_DIR / "validation_predictions.csv",
        "warehouse_metrics": MODEL_OUTPUT_DIR / "warehouse_validation_metrics.csv",
        "overall_metrics": MODEL_OUTPUT_DIR / "overall_metrics.csv",
        "total_metrics": MODEL_OUTPUT_DIR / "total_pickup_metrics.csv",
        "model_comparison": MODEL_OUTPUT_DIR / "model_comparison.csv",
        "total_validation": MODEL_OUTPUT_DIR / "total_pickup_validation.csv",
        "total_future": MODEL_OUTPUT_DIR / "next_7_day_total_pickup_forecast.csv",
        "forecast_snapshots": MODEL_OUTPUT_DIR / "forecast_snapshot_history.csv",
        "total_forecast_accuracy": MODEL_OUTPUT_DIR / "total_forecast_accuracy_history.csv",
    }
    for key, path in files.items():
        if path.exists():
            data[key] = read_csv(str(path))
    return data


def prepare_dates(frame: pd.DataFrame, column: str = "report_date") -> pd.DataFrame:
    copy = frame.copy()
    copy[column] = pd.to_datetime(copy[column])
    copy["date_label"] = copy[column].dt.strftime("%m-%d")
    return copy


def render_metric_cards(data: dict[str, pd.DataFrame]) -> None:
    summary = data.get("summary", pd.DataFrame()).copy()
    overall = data.get("overall_metrics", pd.DataFrame())
    total_metrics = data.get("total_metrics", pd.DataFrame())

    latest_date = "-"
    latest_pickup = "-"
    latest_rate = "-"
    days = "-"
    if not summary.empty:
        summary["report_date"] = pd.to_datetime(summary["report_date"])
        latest = summary.sort_values("report_date").iloc[-1]
        latest_date = latest["report_date"].strftime("%m-%d")
        latest_pickup = format_int(latest.get("confirmed_pickup_orders"))
        latest_rate = format_percent(latest.get("pickup_rate"))
        days = f"{summary['report_date'].nunique():,}"

    model_wmape = "-"
    model_variant = "-"
    if not overall.empty:
        model_wmape = format_percent(overall.loc[0, "wmape"])
        model_variant = str(overall.loc[0].get("model_variant", "-"))

    total_wmape = "-"
    total_mae = "-"
    if not total_metrics.empty:
        total_wmape = format_percent(total_metrics.loc[0, "wmape"])
        total_mae = format_int(total_metrics.loc[0, "mae"])

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("最新日期", latest_date)
    c2.metric("最新自提总量", latest_pickup)
    c3.metric("最新自提占比", latest_rate)
    c4.metric("数据天数", days)
    c5.metric("仓库模型 WMAPE", model_wmape)
    c6.metric("总量模型 MAE", total_mae)

    st.caption(f"当前仓库模型: {model_variant} | 总量模型 WMAPE: {total_wmape}")


def render_history(data: dict[str, pd.DataFrame]) -> None:
    summary = data.get("summary", pd.DataFrame())
    if summary.empty:
        st.info("还没有找到整理后的历史数据。")
        return

    summary = prepare_dates(summary)
    chart_frame = summary[["report_date", "date_label", "confirmed_pickup_orders", "pickup_rate"]].copy()
    pickup_chart = (
        alt.Chart(chart_frame)
        .mark_line(point=True)
        .encode(
            x=alt.X("report_date:T", title="日期"),
            y=alt.Y("confirmed_pickup_orders:Q", title="自提货量"),
            tooltip=[
                alt.Tooltip("date_label:N", title="日期"),
                alt.Tooltip("confirmed_pickup_orders:Q", title="自提货量", format=",.0f"),
                alt.Tooltip("pickup_rate:Q", title="自提占比", format=".2%"),
            ],
        )
        .properties(height=260)
    )
    rate_chart = (
        alt.Chart(chart_frame)
        .mark_bar(opacity=0.55)
        .encode(
            x=alt.X("report_date:T", title="日期"),
            y=alt.Y("pickup_rate:Q", title="自提占比", axis=alt.Axis(format="%")),
            tooltip=[
                alt.Tooltip("date_label:N", title="日期"),
                alt.Tooltip("pickup_rate:Q", title="自提占比", format=".2%"),
            ],
        )
        .properties(height=220)
    )
    st.altair_chart(pickup_chart, width="stretch")
    st.altair_chart(rate_chart, width="stretch")


def render_forecast(data: dict[str, pd.DataFrame]) -> None:
    future = data.get("future", pd.DataFrame())
    future_region = data.get("future_region", pd.DataFrame())
    if future.empty:
        st.info("还没有预测结果，先运行 forecast。")
        return

    future = prepare_dates(future)
    total = future[future["warehouse"] == "TOTAL"].copy()
    if not total.empty:
        total_chart = (
            alt.Chart(total)
            .mark_bar()
            .encode(
                x=alt.X("date_label:N", title="日期", sort=None),
                y=alt.Y("predicted_pickup_count:Q", title="预测自提货量"),
                tooltip=[
                    alt.Tooltip("date_label:N", title="日期"),
                    alt.Tooltip("predicted_pickup_count:Q", title="预测自提货量", format=",.0f"),
                ],
            )
            .properties(height=260)
        )
        st.altair_chart(total_chart, width="stretch")

    if not future_region.empty:
        region = prepare_dates(future_region)
        region = region[region["region"] != "TOTAL"].copy()
        region_chart = (
            alt.Chart(region)
            .mark_bar()
            .encode(
                x=alt.X("date_label:N", title="日期", sort=None),
                y=alt.Y("predicted_pickup_count:Q", title="预测自提货量"),
                color=alt.Color("region:N", title="大区"),
                tooltip=[
                    alt.Tooltip("date_label:N", title="日期"),
                    alt.Tooltip("region:N", title="大区"),
                    alt.Tooltip("predicted_pickup_count:Q", title="预测自提货量", format=",.0f"),
                    alt.Tooltip("share_of_daily_total:Q", title="占比", format=".2%"),
                ],
            )
            .properties(height=320)
        )
        st.altair_chart(region_chart, width="stretch")

        pivot = region.pivot_table(
            index="date_label",
            columns="region",
            values="predicted_pickup_count",
            aggfunc="sum",
            fill_value=0,
        ).reset_index()
        st.dataframe(pivot, width="stretch", hide_index=True)

    warehouse = future[future["warehouse"] != "TOTAL"].copy()
    st.dataframe(
        warehouse[["date_label", "warehouse", "predicted_pickup_count"]]
        .rename(columns={"date_label": "日期", "warehouse": "仓库", "predicted_pickup_count": "预测自提货量"}),
        width="stretch",
        hide_index=True,
    )


def render_validation(data: dict[str, pd.DataFrame]) -> None:
    validation = data.get("validation", pd.DataFrame())
    warehouse_metrics = data.get("warehouse_metrics", pd.DataFrame())
    model_comparison = data.get("model_comparison", pd.DataFrame())
    total_validation = data.get("total_validation", pd.DataFrame())
    total_forecast_accuracy = data.get("total_forecast_accuracy", pd.DataFrame())

    st.subheader("真实预测误差")
    if total_forecast_accuracy.empty:
        st.info("还没有可对账的预测快照。今天开始每次预测都会保存快照；等下一天实际数据导入后，这里会自动显示“当时预测 vs 实际”的真实误差。")
    else:
        accuracy = total_forecast_accuracy.copy()
        accuracy["as_of_date"] = pd.to_datetime(accuracy["as_of_date"])
        accuracy["report_date"] = pd.to_datetime(accuracy["report_date"])
        accuracy["预测生成日"] = accuracy["as_of_date"].dt.strftime("%m-%d")
        accuracy["预测目标日"] = accuracy["report_date"].dt.strftime("%m-%d")
        display = accuracy.rename(
            columns={
                "horizon_days": "提前天数",
                "predicted_pickup_count": "当时预测总量",
                "confirmed_pickup_orders": "实际总量",
                "error": "误差",
                "abs_error": "绝对误差",
                "ape": "误差率",
            }
        )[["预测生成日", "预测目标日", "提前天数", "当时预测总量", "实际总量", "误差", "绝对误差", "误差率"]].copy()
        for col in ["当时预测总量", "实际总量", "误差", "绝对误差"]:
            display[col] = display[col].map(format_int)
        display["误差率"] = display["误差率"].map(format_percent)
        st.dataframe(display, width="stretch", hide_index=True)

    if not total_validation.empty:
        total_validation = prepare_dates(total_validation)
        st.subheader("最新模型回测误差")
        st.caption("这不是历史当天真实预测误差。这里用的是本次重新训练后的最新模型，对最近7天做回测；每次加入新数据重训后，预测线都会变化。真实误差请看上面的“真实预测误差”。")
        actual_col = "confirmed_pickup_orders"
        pred_col = "predicted_total_pickup"
        line_frame = total_validation[["report_date", "date_label", actual_col, pred_col]].melt(
            id_vars=["report_date", "date_label"],
            value_vars=[actual_col, pred_col],
            var_name="type",
            value_name="orders",
        )
        line_frame["type"] = line_frame["type"].replace({
            actual_col: "实际总量",
            pred_col: "预测总量",
        })
        chart = (
            alt.Chart(line_frame)
            .mark_line(point=True)
            .encode(
                x=alt.X("report_date:T", title="日期"),
                y=alt.Y("orders:Q", title="自提货量"),
                color=alt.Color("type:N", title="类型"),
                tooltip=[
                    alt.Tooltip("date_label:N", title="日期"),
                    alt.Tooltip("type:N", title="类型"),
                    alt.Tooltip("orders:Q", title="自提货量", format=",.0f"),
                ],
            )
            .properties(height=280)
        )
        st.altair_chart(chart, width="stretch")

        total_display = total_validation.rename(
            columns={
                "date_label": "日期",
                "confirmed_pickup_orders": "实际总量",
                "predicted_total_pickup": "预测总量",
                "error": "误差",
                "abs_error": "绝对误差",
                "ape": "误差率",
            }
        )[["日期", "实际总量", "预测总量", "误差", "绝对误差", "误差率"]].copy()
        for col in ["实际总量", "预测总量", "误差", "绝对误差"]:
            total_display[col] = total_display[col].map(format_int)
        total_display["误差率"] = total_display["误差率"].map(format_percent)
        st.dataframe(total_display, width="stretch", hide_index=True)

    if not validation.empty:
        validation = prepare_dates(validation)
        st.subheader("仓库分配模型误差")
        daily = validation.groupby("report_date", as_index=False).agg(
            actual_normalized=("normalized_pickup_count", "sum"),
            predicted_allocated=("predicted_pickup_count", "sum"),
            abs_error=("abs_error", "sum"),
        )
        daily["date_label"] = daily["report_date"].dt.strftime("%m-%d")
        for col in ["actual_normalized", "predicted_allocated", "abs_error"]:
            daily[col] = daily[col].map(format_int)
        st.dataframe(
            daily.rename(
                columns={
                    "date_label": "日期",
                    "actual_normalized": "实际分配量(归一化)",
                    "predicted_allocated": "预测分配量",
                    "abs_error": "绝对误差",
                }
            )[
                ["日期", "实际分配量(归一化)", "预测分配量", "绝对误差"]
            ],
            width="stretch",
            hide_index=True,
        )

    if not model_comparison.empty:
        comparison = model_comparison.copy()
        for col in ["wmape", "mape"]:
            if col in comparison.columns:
                comparison[col] = comparison[col].map(lambda value: f"{value * 100:.2f}%")
        for col in ["mae", "rmse"]:
            if col in comparison.columns:
                comparison[col] = comparison[col].round(2)
        st.dataframe(comparison, width="stretch", hide_index=True)

    if not warehouse_metrics.empty:
        top_error = warehouse_metrics.sort_values("wmape", ascending=False).copy()
        top_error["wmape"] = top_error["wmape"].map(lambda value: f"{value * 100:.2f}%")
        st.dataframe(top_error, width="stretch", hide_index=True)


def render_outputs(data: dict[str, pd.DataFrame]) -> None:
    st.write("主要输出文件")
    outputs = [
        OUTPUT_WORKBOOK,
        MODEL_OUTPUT_DIR / "next_7_day_forecast.csv",
        MODEL_OUTPUT_DIR / "forecast_snapshot_history.csv",
        MODEL_OUTPUT_DIR / "total_forecast_accuracy_history.csv",
        MODEL_OUTPUT_DIR / "next_7_day_forecast_by_region.csv",
        MODEL_OUTPUT_DIR / "overall_metrics.csv",
        MODEL_OUTPUT_DIR / "total_pickup_metrics.csv",
    ]
    rows = []
    for path in outputs:
        rows.append({
            "文件": path.name,
            "路径": str(path),
            "存在": "是" if path.exists() else "否",
            "更新时间": datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S") if path.exists() else "-",
        })
    st.dataframe(rows, width="stretch", hide_index=True)

    if OUTPUT_WORKBOOK.exists():
        with OUTPUT_WORKBOOK.open("rb") as handle:
            st.download_button(
                "下载整理后 Excel",
                handle,
                file_name=OUTPUT_WORKBOOK.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


def main() -> None:
    st.set_page_config(page_title="自提货每日预测操作台", layout="wide")
    st.title("自提货每日预测操作台")

    raw_files = latest_raw_files()
    selected_file = raw_files[0] if raw_files else None

    with st.sidebar:
        st.header("每日流程")
        uploaded = st.file_uploader("上传当天原始 Excel", type=["xlsx"])
        if uploaded is not None and st.button("保存上传文件", width="stretch"):
            selected_file = save_upload(uploaded)
            st.session_state["selected_source_file"] = str(selected_file)
            st.success(f"已保存: {selected_file.name}")

        if "selected_source_file" in st.session_state:
            selected_file = Path(st.session_state["selected_source_file"])
        elif raw_files:
            options = {path.name: path for path in raw_files}
            choice = st.selectbox("选择本地原始文件", list(options.keys()))
            selected_file = options[choice]

        st.divider()
        st.write("当前原始文件")
        st.code(str(selected_file) if selected_file else "未选择")

        run_all = st.button("一键清洗并预测", type="primary", width="stretch", disabled=selected_file is None)
        run_clean = st.button("只清洗写入 Excel", width="stretch", disabled=selected_file is None)
        run_model = st.button("只重新预测", width="stretch", disabled=not OUTPUT_WORKBOOK.exists())

        if run_all and selected_file is not None:
            with st.spinner("正在清洗并训练预测模型..."):
                try:
                    st.session_state["workflow_log"] = run_full_workflow(selected_file)
                    st.success("流程完成")
                except Exception as exc:
                    st.error(f"流程失败: {exc}")
                    st.code(traceback.format_exc())

        if run_clean and selected_file is not None:
            with st.spinner("正在清洗原始文件..."):
                try:
                    st.session_state["workflow_log"] = run_pickup_cleaning(selected_file)
                    st.success("清洗完成")
                except Exception as exc:
                    st.error(f"清洗失败: {exc}")
                    st.code(traceback.format_exc())

        if run_model:
            with st.spinner("正在训练模型并生成预测..."):
                try:
                    st.session_state["workflow_log"] = run_forecast(selected_file)
                    st.success("预测完成")
                except Exception as exc:
                    st.error(f"预测失败: {exc}")
                    st.code(traceback.format_exc())

    data = load_dashboard_data()
    render_metric_cards(data)

    tabs = st.tabs(["未来预测", "历史趋势", "模型误差", "输出文件", "运行日志"])
    with tabs[0]:
        render_forecast(data)
    with tabs[1]:
        render_history(data)
    with tabs[2]:
        render_validation(data)
    with tabs[3]:
        render_outputs(data)
    with tabs[4]:
        log = st.session_state.get("workflow_log", "")
        if log:
            st.code(log, language="text")
        else:
            st.info("运行后这里会显示清洗和预测日志。")

    metadata_path = MODEL_OUTPUT_DIR / "pickup_ridge_model_metadata.json"
    if metadata_path.exists():
        with st.expander("模型 metadata"):
            st.json(json.loads(metadata_path.read_text(encoding="utf-8")))


if __name__ == "__main__":
    main()
