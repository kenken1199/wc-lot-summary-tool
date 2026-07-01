"""ロットサマリー生成ライブラリ。"""

from __future__ import annotations

import platform
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any

import matplotlib.dates as mdates
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def _setup_japanese_font() -> None:
    candidates = {
        "Windows": ["MS Gothic", "Yu Gothic", "Meiryo"],
        "Darwin": ["Hiragino Sans", "Hiragino Maru Gothic Pro", "AppleGothic"],
        "Linux": ["Noto Sans CJK JP", "IPAGothic", "IPAPGothic"],
    }.get(platform.system(), [])
    available = {font.name for font in fm.fontManager.ttflist}
    for font in candidates:
        if font in available:
            plt.rcParams["font.family"] = font
            return


_setup_japanese_font()


@dataclass
class LotSummary:
    product_no: int
    product_code: str
    product_name: str
    lot_id: str
    date: str
    start_time: pd.Timestamp | None
    end_time: pd.Timestamp | None
    duration_minutes: float | None
    total_count: int
    pure_ok_count: int
    reference_value: float | None
    actual_mean: float | None
    mean_diff: float | None
    sigma: float | None
    light_ng: int
    over_ng: int
    twostack: int
    device_abnormal: int
    light_ng_rate: float
    over_ng_rate: float
    twostack_rate: float
    device_abnormal_rate: float
    baseline: dict[str, Any]
    judgments: dict[str, str]
    ratios: dict[str, float | None]
    overall: str
    comment: str
    actions: list[str]
    baseline_note: str



def assign_lots(df: pd.DataFrame, target_date: str, daily_cfg: dict[str, Any]) -> dict[str, pd.DataFrame]:
    """時間ギャップからロットを推定し、最小件数未満を除外する。"""
    gap_seconds = int(daily_cfg.get("lot_gap_threshold_seconds", 1800))
    min_records = int(daily_cfg.get("min_records_per_lot", 50))
    sorted_df = df.dropna(subset=["日付時刻"]).sort_values("日付時刻").copy()
    if sorted_df.empty:
        return {}

    gap = sorted_df["日付時刻"].diff().dt.total_seconds().fillna(0)
    sorted_df["_lot_seq"] = (gap >= gap_seconds).cumsum() + 1

    lots: dict[str, pd.DataFrame] = {}
    skipped = 0
    seq = 1
    for _, group in sorted_df.groupby("_lot_seq"):
        if len(group) < min_records:
            skipped += 1
            continue
        lot_id = f"L{target_date}-{seq:03d}"
        lots[lot_id] = group.drop(columns=["_lot_seq"]).copy()
        seq += 1
    df.attrs["skipped_lots"] = skipped
    return lots



def summarize_lot(
    lot_df: pd.DataFrame,
    product_no: int,
    product_code: str,
    product_name: str,
    lot_id: str,
    date_str: str,
    baseline: dict[str, Any],
    config: dict[str, Any],
    reference_value: float | None = None,
) -> LotSummary:
    daily_cfg = config.get("daily_summary", {})
    thresholds = _thresholds_for_product(daily_cfg, product_code)
    baseline = dict(baseline)
    product_info = config.get("products", {}).get(product_no, {})
    reject_limit = (
        float(product_info["reject_limit_g"])
        if "reject_limit_g" in product_info
        else float(daily_cfg.get("reject_limit_g", 1.2))
    )
    baseline["reject_limit_g"] = reject_limit
    metrics = _lot_raw_metrics(lot_df)
    if reference_value is not None:
        metrics["reference_value"] = float(reference_value)

    mean_diff = None
    if metrics["reference_value"] is not None and metrics["actual_mean"] is not None:
        mean_diff = metrics["actual_mean"] - metrics["reference_value"]

    default_thr = config.get("default_thresholds", {})
    ratios: dict[str, float | None] = {}
    _default_items: list[str] = []

    ratios["sigma"], j_sigma = _resolve_metric(
        metrics["sigma"],
        baseline.get("sigma"),
        _float_or_none(product_info.get("normal_sigma")),
        thresholds["sigma_ratio_warn"], thresholds["sigma_ratio_alert"],
        default_thr.get("sigma_warn_g", 0.4),
        default_thr.get("sigma_alert_g", 0.6),
    )
    if baseline.get("sigma") is None and _float_or_none(product_info.get("normal_sigma")) is None:
        _default_items.append("σ")

    ratios["light_ng"], j_light = _resolve_metric(
        metrics["light_ng_rate"],
        baseline.get("light_ng_rate"),
        _float_or_none(product_info.get("normal_light_ng_rate")),
        thresholds["ng_rate_ratio_warn"], thresholds["ng_rate_ratio_alert"],
        default_thr.get("light_ng_rate_warn", 0.003),
        default_thr.get("light_ng_rate_alert", 0.010),
    )
    if baseline.get("light_ng_rate") is None and _float_or_none(product_info.get("normal_light_ng_rate")) is None:
        _default_items.append("軽量NG率")

    ratios["over_ng"], j_over = _resolve_metric(
        metrics["over_ng_rate"],
        baseline.get("over_ng_rate"),
        _float_or_none(product_info.get("normal_heavy_ng_rate")),
        thresholds["ng_rate_ratio_warn"], thresholds["ng_rate_ratio_alert"],
        default_thr.get("heavy_ng_rate_warn", 0.003),
        default_thr.get("heavy_ng_rate_alert", 0.010),
    )
    if baseline.get("over_ng_rate") is None and _float_or_none(product_info.get("normal_heavy_ng_rate")) is None:
        _default_items.append("過量NG率")

    cfg_twostack = _float_or_none(product_info.get("normal_twostack_rate"))
    if cfg_twostack is not None:
        r = _ratio(metrics["twostack_rate"], cfg_twostack)
        ratios["twostack"] = r
        j_twostack = _judge_ratio(r, 1.5, 3.0)
    else:
        ratios["twostack"] = None
        j_twostack = _judge_abs(
            metrics["twostack_rate"],
            thresholds["twostack_rate_warn"],
            thresholds["twostack_rate_alert"],
        )

    cfg_device = _float_or_none(product_info.get("normal_device_abnormal_rate"))
    if cfg_device is not None:
        r = _ratio(metrics["device_abnormal_rate"], cfg_device)
        ratios["device_abnormal"] = r
        j_device = _judge_ratio(r, 1.5, 3.0)
    else:
        ratios["device_abnormal"] = None
        j_device = _judge_abs(
            metrics["device_abnormal_rate"],
            thresholds["device_abnormal_rate_warn"],
            thresholds["device_abnormal_rate_alert"],
        )

    judgments = {
        "mean_diff": _judge_abs(mean_diff, thresholds["mean_diff_warn_g"], thresholds["mean_diff_alert_g"]),
        "sigma": j_sigma,
        "light_ng": j_light,
        "over_ng": j_over,
        "twostack": j_twostack,
        "device_abnormal": j_device,
    }
    overall = _overall_judgment(judgments)
    actions = _recommended_actions(judgments, mean_diff, config.get("recommended_actions", {}))
    comment = _summary_comment(overall, judgments, mean_diff)

    notes: list[str] = []
    if baseline.get("days", 0) > 0 and baseline.get("note"):
        notes.append(baseline["note"])
    if _default_items:
        notes.append(f"固定閾値で判定（{' / '.join(_default_items)}は通常値未登録）")
    baseline_note = "\n".join(notes)

    _print_judgment_debug(
        product_code, metrics, baseline, product_info, ratios,
        {
            "mean_diff": _judge_abs(mean_diff, thresholds["mean_diff_warn_g"], thresholds["mean_diff_alert_g"]),
            "sigma": j_sigma, "light_ng": j_light, "over_ng": j_over,
            "twostack": j_twostack, "device_abnormal": j_device,
        },
    )

    start = lot_df["日付時刻"].dropna().min()
    end = lot_df["日付時刻"].dropna().max()
    duration = None
    if pd.notna(start) and pd.notna(end):
        duration = float((end - start).total_seconds() / 60)

    return LotSummary(
        product_no=product_no,
        product_code=product_code,
        product_name=product_name,
        lot_id=lot_id,
        date=date_str,
        start_time=start if pd.notna(start) else None,
        end_time=end if pd.notna(end) else None,
        duration_minutes=duration,
        total_count=metrics["total_count"],
        pure_ok_count=metrics["pure_ok_count"],
        reference_value=metrics["reference_value"],
        actual_mean=metrics["actual_mean"],
        mean_diff=mean_diff,
        sigma=metrics["sigma"],
        light_ng=metrics["light_ng"],
        over_ng=metrics["over_ng"],
        twostack=metrics["twostack"],
        device_abnormal=metrics["device_abnormal"],
        light_ng_rate=metrics["light_ng_rate"],
        over_ng_rate=metrics["over_ng_rate"],
        twostack_rate=metrics["twostack_rate"],
        device_abnormal_rate=metrics["device_abnormal_rate"],
        baseline=baseline,
        judgments=judgments,
        ratios=ratios,
        overall=overall,
        comment=comment,
        actions=actions,
        baseline_note=baseline_note,
    )


def write_workbook(path: Path, summaries: list[tuple[LotSummary, pd.DataFrame]], per_day: bool) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    if per_day:
        _write_index_sheet(wb, summaries)
    for idx, (summary, lot_df) in enumerate(summaries, start=1):
        suffix = f"{idx:03d}" if per_day else ""
        _write_summary_sheet(wb, summary, suffix)
        _write_chart_sheet(wb, summary, lot_df, suffix)
        _write_ok_timeseries_sheet(wb, summary, lot_df, suffix)
        _write_ok_histogram_sheet(wb, summary, lot_df, suffix)
        _write_detail_sheet(wb, lot_df, suffix)
    wb.save(path)


def _write_index_sheet(wb: Workbook, summaries: list[tuple[LotSummary, pd.DataFrame]]) -> None:
    ws = wb.create_sheet("一覧")
    headers = ["ロット番号", "製品コード", "製品名", "開始", "終了", "総測定数", "純粋OK", "判定", "総評"]
    ws.append(headers)
    for summary, _ in summaries:
        ws.append([
            summary.lot_id,
            summary.product_code,
            summary.product_name,
            _fmt_dt(summary.start_time),
            _fmt_dt(summary.end_time),
            summary.total_count,
            summary.pure_ok_count,
            summary.overall,
            summary.comment,
        ])
    _style_table(ws, 1, len(headers))
    for row in range(2, ws.max_row + 1):
        _style_status_cell(ws.cell(row=row, column=8), ws.cell(row=row, column=8).value)
    _set_widths(ws, {"A": 18, "B": 12, "C": 24, "D": 20, "E": 20, "F": 12, "G": 12, "H": 12, "I": 60})


def _write_summary_sheet(wb: Workbook, s: LotSummary, suffix: str) -> None:
    ws = wb.create_sheet(_sheet_name("サマリー", suffix))
    ws.sheet_view.showGridLines = False
    _set_widths(ws, {"A": 24, "B": 26, "C": 18, "D": 14, "E": 14})

    title_fill = PatternFill("solid", fgColor="1F4E78")
    title_font = Font(color="FFFFFF", bold=True, size=13)
    section_fill = PatternFill("solid", fgColor="D9EAF7")
    border = Border(bottom=Side(style="thin", color="B7B7B7"))

    def section(row: int, title: str) -> None:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        c = ws.cell(row=row, column=1, value=title)
        c.fill = section_fill
        c.font = Font(bold=True, color="1F4E78")
        c.border = border

    ws.merge_cells("A1:E1")
    ws["A1"] = f"ロットサマリー {s.lot_id}"
    ws["A1"].fill = title_fill
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center")

    section(2, "ロット情報")
    rows = [
        (3, "製品名", s.product_name),
        (4, "製品コード", s.product_code),
        (5, "ロット番号", s.lot_id),
        (6, "製造日", s.date),
        (7, "製造時間", f"{_fmt_dt(s.start_time)} ～ {_fmt_dt(s.end_time)} ({_fmt_num(s.duration_minutes, 1)}分)"),
    ]
    _write_pairs(ws, rows)

    section(9, "基本数値")
    rows = [
        (10, "基準値", f"{_fmt_num(s.reference_value, 3)} g"),
        (11, "実際の平均", f"{_fmt_num(s.actual_mean, 3)} g  差: {_fmt_signed(s.mean_diff, 3)} g", s.judgments["mean_diff"]),
        (12, "σ", f"{_fmt_num(s.sigma, 4)} g  通常比: {_fmt_ratio(s.ratios['sigma'])}", s.judgments["sigma"]),
        (13, "総測定数", f"{s.total_count:,} 件"),
        (14, "純粋OK", f"{s.pure_ok_count:,} 件"),
    ]
    _write_pairs(ws, rows)

    section(16, "NG件数")
    rows = [
        (17, "軽量NG", f"{s.light_ng:,} 件 ({s.light_ng_rate * 100:.3f}%)  通常比: {_fmt_ratio(s.ratios['light_ng'])}", s.judgments["light_ng"]),
        (18, "過量NG", f"{s.over_ng:,} 件 ({s.over_ng_rate * 100:.3f}%)  通常比: {_fmt_ratio(s.ratios['over_ng'])}", s.judgments["over_ng"]),
        (19, "二個乗り", f"{s.twostack:,} 件 ({s.twostack_rate * 100:.3f}%)  通常比: {_fmt_ratio(s.ratios['twostack'])}", s.judgments["twostack"]),
        (20, "装置異常", f"{s.device_abnormal:,} 件 ({s.device_abnormal_rate * 100:.3f}%)  通常比: {_fmt_ratio(s.ratios['device_abnormal'])}", s.judgments["device_abnormal"]),
    ]
    _write_pairs(ws, rows)

    section(22, "判定結果")
    ws["A23"] = s.overall
    ws["A23"].font = Font(bold=True, size=16)
    _style_status_cell(ws["A23"], s.overall)
    ws.merge_cells("B23:E25")
    ws["B23"] = s.comment + (f"\n{s.baseline_note}" if s.baseline_note else "")
    ws["B23"].alignment = Alignment(wrap_text=True, vertical="top")

    section(27, "推奨アクション（異常時のみ）")
    if s.actions:
        for idx, action in enumerate(s.actions, start=1):
            ws.cell(row=27 + idx, column=1, value=f"{idx}. {action}")
            ws.merge_cells(start_row=27 + idx, start_column=1, end_row=27 + idx, end_column=5)
    else:
        ws["A28"] = "なし"

    for row in range(1, 36):
        ws.row_dimensions[row].height = 22


def _write_chart_sheet(wb: Workbook, s: LotSummary, lot_df: pd.DataFrame, suffix: str) -> None:
    ws = wb.create_sheet(_sheet_name("時系列", suffix))
    ws["A1"] = f"{s.lot_id} 時系列グラフ"
    ws["A1"].font = Font(bold=True, size=14)
    img = _make_lot_timeseries(lot_df, s)
    if img is not None:
        ws.add_image(XLImage(img), "A3")
    ws["A32"] = "灰色: OK品 / 色付き: NG・装置異常 / 赤破線: 基準値±排除限界 / 緑線: 平均±2σ"
    _set_widths(ws, {"A": 120})


def _write_ok_timeseries_sheet(wb: Workbook, s: LotSummary, lot_df: pd.DataFrame, suffix: str) -> None:
    ws = wb.create_sheet(_sheet_name("OK時系列", suffix))
    ws["A1"] = f"{s.lot_id} OK品 時系列グラフ"
    ws["A1"].font = Font(bold=True, size=14)
    img = _make_ok_timeseries(lot_df, s)
    if img is not None:
        ws.add_image(XLImage(img), "A3")
    ws["A32"] = "OK品（純粋OK）の重量推移 / 緑線: 平均 / 緑点線: ±2σ / 赤破線: 基準値±排除限界"
    _set_widths(ws, {"A": 120})


def _write_ok_histogram_sheet(wb: Workbook, s: LotSummary, lot_df: pd.DataFrame, suffix: str) -> None:
    ws = wb.create_sheet(_sheet_name("OKヒストグラム", suffix))
    ws["A1"] = f"{s.lot_id} OK品 重量分布"
    ws["A1"].font = Font(bold=True, size=14)
    img = _make_ok_histogram(lot_df, s)
    if img is not None:
        ws.add_image(XLImage(img), "A3")
    ws["A32"] = "OK品（純粋OK）の重量ヒストグラム / 赤線: 基準値 / 緑線: 平均 / 緑点線: ±2σ"
    _set_widths(ws, {"A": 120})


def _make_ok_timeseries(lot_df: pd.DataFrame, s: LotSummary) -> BytesIO | None:
    df = lot_df.dropna(subset=["測定値(g)"]).sort_values("日付時刻").copy()
    if df.empty:
        return None
    labels = _kind_labels(df)
    ok_df = df[labels == "OK"]
    if ok_df.empty:
        return None

    fig, ax = plt.subplots(figsize=(13, 6))
    ax.scatter(ok_df["日付時刻"], ok_df["測定値(g)"], s=8, color="#2F75B5", alpha=0.5, label="OK品")

    if s.reference_value is not None:
        reject = float(s.baseline.get("reject_limit_g", 1.2) or 1.2)
        ax.axhline(s.reference_value, color="#C00000", linestyle="-", linewidth=1.5, label="基準値")
        ax.axhline(s.reference_value + reject, color="#C00000", linestyle="--", linewidth=1.2, label=f"+{reject}g")
        ax.axhline(s.reference_value - reject, color="#C00000", linestyle="--", linewidth=1.2, label=f"-{reject}g")
    if s.actual_mean is not None:
        ax.axhline(s.actual_mean, color="#548235", linestyle="-", linewidth=1.5, label=f"平均 {s.actual_mean:.3f}g")
    if s.actual_mean is not None and s.sigma is not None:
        ax.axhline(s.actual_mean + 2 * s.sigma, color="#548235", linestyle=":", linewidth=1.1, label=f"+2σ ({s.actual_mean + 2 * s.sigma:.3f}g)")
        ax.axhline(s.actual_mean - 2 * s.sigma, color="#548235", linestyle=":", linewidth=1.1, label=f"-2σ ({s.actual_mean - 2 * s.sigma:.3f}g)")

    ax.set_title(f"{s.product_name} {s.lot_id} OK品 時系列", fontsize=13, fontweight="bold")
    ax.set_xlabel("日付時刻")
    ax.set_ylabel("重量(g)")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M"))
    ax.xaxis.set_major_locator(mdates.AutoDateLocator())
    plt.setp(ax.xaxis.get_majorticklabels(), rotation=30, ha="right")
    ax.grid(True, alpha=0.25)
    ax.legend(loc="best", fontsize=9)
    fig.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=110, bbox_inches="tight")
    buf.seek(0)
    plt.close(fig)
    return buf


def _make_ok_histogram(lot_df: pd.DataFrame, s: LotSummary) -> BytesIO | None:
    df = lot_df.dropna(subset=["測定値(g)"]).copy()
    if df.empty:
        return None
    labels = _kind_labels(df)
    ok_weights = pd.to_numeric(df.loc[labels == "OK", "測定値(g)"], errors="coerce").dropna()
    if ok_weights.empty:
        return None

    fig, ax = plt.subplots(figsize=(13, 6))
    n_bins = min(max(int(np.sqrt(len(ok_weights))), 20), 100)
    ax.hist(ok_weights, bins=n_bins, color="#2F75B5", alpha=0.7, edgecolor="white", linewidth=0.5, label="OK品")

    if s.reference_value is not None:
        ax.axvline(s.reference_value, color="#C00000", linestyle="-", linewidth=1.8, label=f"基準値 {s.reference_value:.3f}g")
        reject = float(s.baseline.get("reject_limit_g", 1.2) or 1.2)
        ax.axvline(s.reference_value + reject, color="#C00000", linestyle="--", linewidth=1.2, label=f"+{reject}g")
        ax.axvline(s.reference_value - reject, color="#C00000", linestyle="--", linewidth=1.2, label=f"-{reject}g")
    if s.actual_mean is not None:
        ax.axvline(s.actual_mean, color="#548235", linestyle="-", linewidth=1.8, label=f"平均 {s.actual_mean:.3f}g")
    if s.actual_mean is not None and s.sigma is not None:
        ax.axvline(s.actual_mean + 2 * s.sigma, color="#548235", linestyle=":", linewidth=1.2, label=f"+2σ ({s.actual_mean + 2 * s.sigma:.3f}g)")
        ax.axvline(s.actual_mean - 2 * s.sigma, color="#548235", linestyle=":", linewidth=1.2, label=f"-2σ ({s.actual_mean - 2 * s.sigma:.3f}g)")

    count = len(ok_weights)
    ax.set_title(f"{s.product_name} {s.lot_id} OK品 重量分布  N={count:,}", fontsize=13, fontweight="bold")
    ax.set_xlabel("重量(g)")
    ax.set_ylabel("件数")
    ax.grid(True, alpha=0.25, axis="y")
    ax.legend(loc="best", fontsize=9)
    fig.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=110, bbox_inches="tight")
    buf.seek(0)
    plt.close(fig)
    return buf


def _write_detail_sheet(wb: Workbook, lot_df: pd.DataFrame, suffix: str) -> None:
    ws = wb.create_sheet(_sheet_name("詳細", suffix))
    detail = lot_df.copy().sort_values("日付時刻")
    detail["種別ラベル"] = _kind_labels(detail)
    cols = ["日付時刻", "測定値出力No.", "測定値(g)", "ランクコード", "選別確認結果", "種別ラベル"]
    for col in cols:
        if col not in detail.columns:
            detail[col] = ""
    detail = detail[cols].rename(columns={"測定値出力No.": "出力No", "測定値(g)": "重量(g)"})
    ws.append(list(detail.columns))
    for row in detail.itertuples(index=False):
        ws.append(list(row))
    _style_table(ws, 1, len(detail.columns))
    _set_widths(ws, {"A": 22, "B": 12, "C": 12, "D": 12, "E": 16, "F": 18})
    ws.auto_filter.ref = ws.dimensions


def _lot_raw_metrics(lot_df: pd.DataFrame) -> dict[str, Any]:
    total = len(lot_df)
    rank = lot_df["ランクコード"].astype(str).str.strip()
    has_senbetsu = "選別確認結果" in lot_df.columns
    if has_senbetsu:
        senbetsu = lot_df["選別確認結果"].astype(str).str.strip()
    else:
        senbetsu = pd.Series([""] * len(lot_df), index=lot_df.index)

    ok_mask = rank == "2"
    pure_ok_mask = ok_mask & (senbetsu.isin(["1"]) if has_senbetsu else True)
    pure_ok_weights = pd.to_numeric(lot_df.loc[pure_ok_mask, "測定値(g)"], errors="coerce").dropna()
    first5 = pure_ok_weights.head(5)
    reference = float(first5.mean()) if len(first5) > 0 else None
    actual_mean = float(pure_ok_weights.mean()) if len(pure_ok_weights) > 0 else None
    sigma = float(pure_ok_weights.std(ddof=1)) if len(pure_ok_weights) >= 2 else None

    light = int((rank == "1").sum())
    over = int((rank == "E").sum())
    twostack = int((rank == "0").sum())
    device_mask = senbetsu.isin(["2", "3", "4", "5"]) | (ok_mask & (senbetsu == "0"))
    device = int(device_mask.sum()) if has_senbetsu else 0

    denom = total if total > 0 else 1
    return {
        "total_count": total,
        "pure_ok_count": int(len(pure_ok_weights)),
        "reference_value": reference,
        "actual_mean": actual_mean,
        "sigma": sigma,
        "light_ng": light,
        "over_ng": over,
        "twostack": twostack,
        "device_abnormal": device,
        "light_ng_rate": light / denom,
        "over_ng_rate": over / denom,
        "twostack_rate": twostack / denom,
        "device_abnormal_rate": device / denom,
    }


def _make_lot_timeseries(lot_df: pd.DataFrame, s: LotSummary) -> BytesIO | None:
    df = lot_df.dropna(subset=["測定値(g)"]).sort_values("日付時刻").copy()
    if df.empty:
        return None
    df["種別ラベル"] = _kind_labels(df)

    fig, ax = plt.subplots(figsize=(13, 6))
    ok = df[df["種別ラベル"] == "OK"]
    others = df[df["種別ラベル"] != "OK"]
    ax.scatter(ok["日付時刻"], ok["測定値(g)"], s=8, color="#808080", alpha=0.45, label="OK")

    colors = {
        "軽量NG": "#2F75B5",
        "過量NG": "#C00000",
        "二個乗り": "#7030A0",
        "装置異常": "#ED7D31",
    }
    for label, group in others.groupby("種別ラベル"):
        ax.scatter(group["日付時刻"], group["測定値(g)"], s=34, color=colors.get(label, "#000000"), label=label)

    if s.reference_value is not None:
        reject = float(s.baseline.get("reject_limit_g", 1.2) or 1.2)
        ax.axhline(s.reference_value, color="#C00000", linestyle="-", linewidth=1.5, label="基準値")
        ax.axhline(s.reference_value + reject, color="#C00000", linestyle="--", linewidth=1.2, label="+1.2g")
        ax.axhline(s.reference_value - reject, color="#C00000", linestyle="--", linewidth=1.2, label="-1.2g")
    if s.actual_mean is not None:
        ax.axhline(s.actual_mean, color="#548235", linestyle="-", linewidth=1.2, label="平均")
    if s.actual_mean is not None and s.sigma is not None:
        ax.axhline(s.actual_mean + 2 * s.sigma, color="#548235", linestyle=":", linewidth=1.1, label="±2σ")
        ax.axhline(s.actual_mean - 2 * s.sigma, color="#548235", linestyle=":", linewidth=1.1)

    ax.set_title(f"{s.product_name} {s.lot_id} 時系列", fontsize=13, fontweight="bold")
    ax.set_xlabel("日付時刻")
    ax.set_ylabel("重量(g)")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M"))
    ax.xaxis.set_major_locator(mdates.AutoDateLocator())
    plt.setp(ax.xaxis.get_majorticklabels(), rotation=30, ha="right")
    ax.grid(True, alpha=0.25)
    ax.legend(loc="best", fontsize=9)
    fig.tight_layout()
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=110, bbox_inches="tight")
    buf.seek(0)
    plt.close(fig)
    return buf



def _kind_labels(df: pd.DataFrame) -> pd.Series:
    rank = df["ランクコード"].astype(str).str.strip()
    labels = pd.Series("OK", index=df.index)
    labels[rank == "1"] = "軽量NG"
    labels[rank == "E"] = "過量NG"
    labels[rank == "0"] = "二個乗り"
    if "選別確認結果" in df.columns:
        senbetsu = df["選別確認結果"].astype(str).str.strip()
        labels[senbetsu.isin(["2", "3", "4", "5"]) | ((rank == "2") & (senbetsu == "0"))] = "装置異常"
    return labels


def _recommended_actions(judgments: dict[str, str], mean_diff: float | None, mapping: dict[str, list[str]]) -> list[str]:
    keys: list[str] = []
    if judgments.get("light_ng") == "✕":
        keys.append("軽量NG率_異常")
    if judgments.get("over_ng") == "✕":
        keys.append("過量NG率_異常")
    if judgments.get("mean_diff") == "✕" and mean_diff is not None:
        keys.append("平均下振れ_異常" if mean_diff < 0 else "平均上振れ_異常")
    if judgments.get("sigma") == "✕":
        keys.append("シグマ増大_異常")
    if judgments.get("twostack") == "✕":
        keys.append("二個乗り_異常")
    if judgments.get("device_abnormal") == "✕":
        keys.append("装置異常_異常")

    actions: list[str] = []
    for key in keys:
        for action in mapping.get(key, []):
            if action not in actions:
                actions.append(action)
    return actions


def _summary_comment(overall: str, judgments: dict[str, str], mean_diff: float | None) -> str:
    bad = [k for k, v in judgments.items() if v == "✕"]
    warn = [k for k, v in judgments.items() if v == "⚠"]
    names = {
        "mean_diff": "平均差",
        "sigma": "σ",
        "light_ng": "軽量NG率",
        "over_ng": "過量NG率",
        "twostack": "二個乗り率",
        "device_abnormal": "装置異常率",
    }
    if overall == "正常":
        return "全項目が通常範囲内です。翌朝チェックは確認のみで問題ありません。"
    if bad:
        return "異常項目: " + "、".join(names[x] for x in bad) + "。推奨アクションに沿って確認してください。"
    return "要確認項目: " + "、".join(names[x] for x in warn) + "。時系列と詳細データを確認してください。"


def _thresholds_for_product(daily_cfg: dict[str, Any], product_code: str) -> dict[str, float]:
    thresholds = dict(daily_cfg.get("thresholds", {}))
    overrides = daily_cfg.get("product_thresholds", {}).get(product_code, {})
    thresholds.update(overrides)
    return {k: float(v) for k, v in thresholds.items()}


def _judge_abs(value: float | None, warn: float, alert: float) -> str:
    if value is None or pd.isna(value):
        return "⚠"
    val = abs(float(value))
    if val <= warn:
        return "◯"
    if val <= alert:
        return "⚠"
    return "✕"


def _judge_ratio(value: float | None, warn: float, alert: float) -> str:
    if value is None or pd.isna(value):
        return "⚠"
    if value <= warn:
        return "◯"
    if value <= alert:
        return "⚠"
    return "✕"


def _overall_judgment(judgments: dict[str, str]) -> str:
    if any(v == "✕" for v in judgments.values()):
        return "異常"
    if any(v == "⚠" for v in judgments.values()):
        return "要確認"
    return "正常"


def _ratio(value: float | None, baseline: float | None) -> float | None:
    if value is None or pd.isna(value):
        return None
    if baseline is None or pd.isna(baseline):
        return None
    if float(baseline) == 0:
        return 1.0 if float(value) == 0 else float("inf")
    return float(value) / float(baseline)


def _float_or_none(value: Any) -> float | None:
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _resolve_metric(
    actual: float | None,
    hist_baseline: float | None,
    config_normal: float | None,
    hist_warn: float,
    hist_alert: float,
    default_warn: float,
    default_alert: float,
) -> tuple[float | None, str]:
    """ratio と判定記号を返す。優先順位: 過去CSV > config 通常値 > 固定閾値。

    ratio が None のときは固定閾値で絶対値判定している。
    """
    if hist_baseline is not None:
        r = _ratio(actual, hist_baseline)
        return r, _judge_ratio(r, hist_warn, hist_alert)
    if config_normal is not None:
        r = _ratio(actual, config_normal)
        return r, _judge_ratio(r, 1.5, 3.0)
    return None, _judge_abs(actual, default_warn, default_alert)


def _print_judgment_debug(
    product_code: str,
    metrics: dict[str, Any],
    baseline: dict[str, Any],
    product_info: dict[str, Any],
    ratios: dict[str, float | None],
    judgments: dict[str, str],
) -> None:
    has_any_normal = (
        baseline.get("sigma") is not None
        or _float_or_none(product_info.get("normal_sigma")) is not None
        or baseline.get("light_ng_rate") is not None
        or _float_or_none(product_info.get("normal_light_ng_rate")) is not None
    )
    using_ratio = any(r is not None for r in ratios.values())
    print(f"[判定] 製品コード: {product_code}")
    print(f"[判定] 通常値の有無: {'あり' if has_any_normal else 'なし'}")
    print(f"[判定] 使用する閾値: {'通常値ベース' if using_ratio else '固定閾値'}")
    print("[判定] 各項目の判定詳細:")

    def _rs(r: float | None) -> str:
        if r is None:
            return "固定閾値"
        return "∞倍" if np.isinf(r) else f"{r:.2f}倍"

    items = [
        ("σ", metrics.get("sigma"), "g", 4,
         baseline.get("sigma"), _float_or_none(product_info.get("normal_sigma")),
         ratios.get("sigma"), judgments.get("sigma", "?")),
        ("軽量NG率", metrics.get("light_ng_rate"), "%", 3,
         baseline.get("light_ng_rate"), _float_or_none(product_info.get("normal_light_ng_rate")),
         ratios.get("light_ng"), judgments.get("light_ng", "?")),
        ("過量NG率", metrics.get("over_ng_rate"), "%", 3,
         baseline.get("over_ng_rate"), _float_or_none(product_info.get("normal_heavy_ng_rate")),
         ratios.get("over_ng"), judgments.get("over_ng", "?")),
        ("二個乗り", metrics.get("twostack_rate"), "%", 3,
         None, _float_or_none(product_info.get("normal_twostack_rate")),
         ratios.get("twostack"), judgments.get("twostack", "?")),
        ("装置異常", metrics.get("device_abnormal_rate"), "%", 3,
         None, _float_or_none(product_info.get("normal_device_abnormal_rate")),
         ratios.get("device_abnormal"), judgments.get("device_abnormal", "?")),
    ]
    for name, actual, unit, prec, hist_val, cfg_val, ratio, judg in items:
        normal_val = hist_val if hist_val is not None else cfg_val
        src = "過去CSV" if hist_val is not None else ("config" if cfg_val is not None else None)
        if unit == "g":
            actual_str = f"{actual:.{prec}f}g" if actual is not None else "N/A"
            normal_str = f"{normal_val:.{prec}f}g [{src}]" if normal_val is not None else "なし"
        else:
            actual_str = f"{actual * 100:.{prec}f}%" if actual is not None else "N/A"
            normal_str = f"{normal_val * 100:.{prec}f}% [{src}]" if normal_val is not None else "なし"
        print(f"  {name}: {actual_str} / 通常値 {normal_str} / 比率 {_rs(ratio)} → {judg}")



def _write_pairs(ws, rows: list[tuple]) -> None:
    for row in rows:
        r, label, value = row[:3]
        mark = row[3] if len(row) >= 4 else None
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)
        ws.cell(row=r, column=2, value=value)
        if mark:
            ws.cell(row=r, column=4, value=mark)
            _style_status_cell(ws.cell(row=r, column=4), mark)


def _style_table(ws, header_row: int, max_col: int) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    border = Border(bottom=Side(style="thin", color="B7B7B7"))
    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = Alignment(horizontal="center")


def _style_status_cell(cell, status: str | None) -> None:
    colors = {
        "◯": ("C6EFCE", "006100"),
        "正常": ("C6EFCE", "006100"),
        "⚠": ("FFEB9C", "9C6500"),
        "要確認": ("FFEB9C", "9C6500"),
        "✕": ("FFC7CE", "9C0006"),
        "異常": ("FFC7CE", "9C0006"),
    }
    fill, color = colors.get(str(status), ("FFFFFF", "000000"))
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(color=color, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _set_widths(ws, widths: dict[str, float]) -> None:
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def _sheet_name(base: str, suffix: str) -> str:
    name = f"{base}_{suffix}" if suffix else base
    return name[:31]


def _fmt_dt(value: pd.Timestamp | None) -> str:
    if value is None or pd.isna(value):
        return "-"
    return pd.Timestamp(value).strftime("%Y-%m-%d %H:%M:%S")


def _fmt_num(value: float | None, digits: int) -> str:
    if value is None or pd.isna(value):
        return "-"
    return f"{float(value):.{digits}f}"


def _fmt_signed(value: float | None, digits: int) -> str:
    if value is None or pd.isna(value):
        return "-"
    return f"{float(value):+.{digits}f}"


def _fmt_ratio(value: float | None) -> str:
    if value is None or pd.isna(value):
        return "-"
    if np.isinf(value):
        return "∞"
    return f"{float(value):.2f}倍"


def _nan_to_none(value: Any) -> Any:
    if value is None or pd.isna(value):
        return None
    return value


def _product_code(product_no: int) -> str:
    return f"P{product_no:03d}" if product_no >= 0 else "P不明"


