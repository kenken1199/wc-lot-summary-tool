"""
WC ロットサマリーツール v1.0

起動方法:
    python wc_summary_tool.py

画面フロー:
    データフォルダを選択（INDIV*.csvが入ったフォルダ）
    → ロット読み込み（時間ギャップで自動推定）
    → ロット一覧からクリックして選択
    → 製品名・ロット番号・基準値を手入力
    → サマリー生成 → 結果表示 → 次のロットへ
"""

from __future__ import annotations

import copy
import datetime as dt
import math
import os
import re
import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import pandas as pd
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.figure import Figure
import matplotlib.dates as mdates

from config_loader import load_config, save_products
from csv_normalizer import normalize_columns
from daily_summary import (
    LotSummary,
    assign_lots,
    summarize_lot,
    write_workbook,
    _kind_labels,
    _product_code,
)

# ─── 定数 ────────────────────────────────────────────────────────────────────

INDIV_PATTERN = re.compile(r"^INDIV(_\d+)?\.csv$", re.IGNORECASE)
DATE_PATTERN = re.compile(r"^\d{8}$")

APP_VERSION = "1.0"
REJECT_LIMIT_DEFAULT = 1.2

C_OK = "#28A745"
C_WARN = "#B8860B"
C_ALERT = "#DC3545"
C_ACCENT = "#0066CC"
C_BG = "#F5F5F5"

FONT_STD = ("メイリオ", 10)
FONT_BOLD = ("メイリオ", 10, "bold")
FONT_TITLE = ("メイリオ", 14, "bold")
FONT_JUDGMENT = ("メイリオ", 20, "bold")


def _dominant_product_no(lot_df: pd.DataFrame) -> int:
    """ロットデータから最頻出の品種番号を返す。不明な場合は -1。"""
    if "品種番号" not in lot_df.columns:
        return -1
    mode = lot_df["品種番号"].dropna().mode()
    return int(mode.iloc[0]) if len(mode) > 0 else -1


def _load_csvs_from_folder(folder: Path) -> tuple[pd.DataFrame, list[str]]:
    """
    フォルダ内の INDIV*.csv を全て読み込んで結合する。
    Returns: (DataFrame, エラーファイル名リスト)
    """
    dfs: list[pd.DataFrame] = []
    errors: list[str] = []

    csv_files = sorted(
        f for f in folder.iterdir()
        if f.is_file() and INDIV_PATTERN.match(f.name)
    )
    if not csv_files:
        return pd.DataFrame(), []

    for file in csv_files:
        try:
            df, _ = normalize_columns(
                str(file),
                keep_hinshoku_column=True,
            )
            df["品種番号"] = (
                pd.to_numeric(df["品種番号"], errors="coerce")
                .fillna(-1)
                .astype(int)
            )
            dfs.append(df)
        except Exception as exc:
            errors.append(f"{file.name}: {exc}")

    if not dfs:
        return pd.DataFrame(), errors

    combined = (
        pd.concat(dfs, ignore_index=True)
        .sort_values("日付時刻")
        .reset_index(drop=True)
    )
    return combined, errors


# ─── メインアプリ ─────────────────────────────────────────────────────────────

class WCSummaryPanel(ttk.Frame):
    """WC ロットサマリーの組み込み可能パネル (ttk.Frame ベース)。"""

    def __init__(self, master: tk.Widget) -> None:
        super().__init__(master)

        self._config = load_config(force_reload=True)

        # 状態
        self._data_folder: Path | None = None
        self._target_date: str = ""                              # YYYYMMDD（ロット命名用）
        self._detected_lots: dict[str, pd.DataFrame] = {}       # lot_iid -> df
        self._lot_order: list[str] = []
        self._lot_products: dict[str, int] = {}                 # lot_iid -> 品種番号
        self._current_lot_iid: str | None = None
        self._current_summary: LotSummary | None = None
        self._current_lot_df: pd.DataFrame | None = None
        self._all_summaries: list[tuple[LotSummary, pd.DataFrame]] = []
        self._skip_lot_select: bool = False  # 自動進行時に <<TreeviewSelect>> をスキップ

        self._build_ui()
        self._set_status("データフォルダを選択してください（INDIV*.csv が入ったフォルダ）")

    # ─── UI 構築 ──────────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        self._apply_style()

        outer = ttk.Frame(self, padding=10)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        title_bar = ttk.Frame(outer)
        title_bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(
            title_bar,
            text=f"WC ロットサマリーツール  v{APP_VERSION}",
            font=FONT_TITLE,
            foreground=C_ACCENT,
        ).pack(side="left")
        ttk.Button(
            title_bar,
            text="⚙ 製品マスター編集",
            command=self._on_open_product_master,
        ).pack(side="right")

        content = ttk.Frame(outer)
        content.grid(row=1, column=0, sticky="nsew")
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)

        self._build_top_panel(content)
        self._build_main_panels(content)

        self._status_var = tk.StringVar()
        ttk.Label(
            outer,
            textvariable=self._status_var,
            relief="sunken",
            anchor="w",
            padding=(6, 2),
            foreground="navy",
        ).grid(row=2, column=0, sticky="ew", pady=(6, 0))

    def _apply_style(self) -> None:
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("TFrame", background=C_BG)
        s.configure("TLabel", font=FONT_STD, background=C_BG)
        s.configure("TLabelframe", background=C_BG)
        s.configure("TLabelframe.Label", font=FONT_BOLD, background=C_BG)
        s.configure("TCombobox", font=FONT_STD)
        s.configure("TEntry", font=FONT_STD)

    def _build_top_panel(self, parent: ttk.Frame) -> None:
        frm = ttk.LabelFrame(parent, text="データ選択", padding=8)
        frm.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text="データフォルダ:").grid(
            row=0, column=0, sticky="w", pady=4, padx=(0, 6))
        self._folder_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self._folder_var, state="readonly").grid(
            row=0, column=1, sticky="ew", padx=4, pady=4)

        btn_frame = ttk.Frame(frm)
        btn_frame.grid(row=0, column=2, padx=(4, 0))
        ttk.Button(btn_frame, text="📁 フォルダ選択",
                   command=self._on_select_folder).pack(side="left", padx=(0, 4))
        ttk.Button(btn_frame, text="📂 ロット読み込み",
                   command=self._on_load_lots).pack(side="left")

        # ロット区切り設定
        lot_row = ttk.Frame(frm)
        lot_row.grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 4))
        ttk.Label(lot_row, text="ロット区切り時間:").pack(side="left", padx=(0, 4))
        self._gap_var = tk.StringVar(value="30")
        self._gap_spin = ttk.Spinbox(
            lot_row, textvariable=self._gap_var,
            from_=1, to=999, width=5,
        )
        self._gap_spin.pack(side="left")
        ttk.Label(lot_row, text="分").pack(side="left", padx=(2, 12))
        self._no_split_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            lot_row, text="分割しない（全データを1ロットとして扱う）",
            variable=self._no_split_var,
            command=self._on_no_split_toggle,
        ).pack(side="left")

    def _build_main_panels(self, parent: ttk.Frame) -> None:
        paned = ttk.PanedWindow(parent, orient="horizontal")
        paned.grid(row=1, column=0, sticky="nsew")

        left = ttk.LabelFrame(paned, text="ロット一覧", padding=6)
        paned.add(left, weight=0)
        self._build_lot_panel(left)

        right = ttk.Frame(paned)
        paned.add(right, weight=1)
        self._build_input_result_panel(right)

    def _build_lot_panel(self, parent: ttk.Frame) -> None:
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)

        cols = ("#", "品種No", "開始", "件数", "判定")
        self._lot_tree = ttk.Treeview(
            parent, columns=cols, show="headings",
            height=16, selectmode="browse",
        )
        self._lot_tree.heading("#", text="#")
        self._lot_tree.heading("品種No", text="品種No")
        self._lot_tree.heading("開始", text="開始")
        self._lot_tree.heading("件数", text="件数")
        self._lot_tree.heading("判定", text="判定")
        self._lot_tree.column("#", width=32, anchor="center")
        self._lot_tree.column("品種No", width=60, anchor="center")
        self._lot_tree.column("開始", width=65, anchor="center")
        self._lot_tree.column("件数", width=76, anchor="e")
        self._lot_tree.column("判定", width=48, anchor="center")

        self._lot_tree.tag_configure("ok", foreground=C_OK)
        self._lot_tree.tag_configure("warn", foreground=C_WARN)
        self._lot_tree.tag_configure("alert", foreground=C_ALERT)

        sb = ttk.Scrollbar(parent, orient="vertical", command=self._lot_tree.yview)
        self._lot_tree.configure(yscrollcommand=sb.set)
        self._lot_tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")

        ttk.Button(
            parent, text="💾 全ロット Excel 出力",
            command=self._on_export_all,
        ).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))

        self._lot_tree.bind("<<TreeviewSelect>>", self._on_lot_select)

    def _build_input_result_panel(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        # ─ 入力エリア ─
        inp = ttk.LabelFrame(parent, text="入力", padding=10)
        inp.grid(row=0, column=0, sticky="ew", padx=(6, 0), pady=(0, 6))
        inp.columnconfigure(1, weight=1)

        ttk.Label(inp, text="製品名:").grid(row=0, column=0, sticky="w", pady=3)
        self._product_name_var = tk.StringVar()
        ttk.Entry(inp, textvariable=self._product_name_var, width=36).grid(
            row=0, column=1, sticky="w", padx=8, pady=3)

        ttk.Label(inp, text="ロット番号:").grid(row=1, column=0, sticky="w", pady=3)
        self._lot_id_var = tk.StringVar()
        ttk.Entry(inp, textvariable=self._lot_id_var, width=28).grid(
            row=1, column=1, sticky="w", padx=8, pady=3)

        ttk.Label(inp, text="基準値 (g):").grid(row=2, column=0, sticky="w", pady=3)
        ref_row = ttk.Frame(inp)
        ref_row.grid(row=2, column=1, sticky="w", padx=8, pady=3)
        self._ref_var = tk.StringVar()
        ttk.Entry(ref_row, textvariable=self._ref_var, width=10).pack(side="left")
        ttk.Label(ref_row, text="g  （空欄ならロット先頭5件平均を使用）").pack(
            side="left", padx=6)

        self._limit_var = tk.StringVar(value="")
        ttk.Label(inp, textvariable=self._limit_var, foreground="gray").grid(
            row=3, column=1, sticky="w", padx=8)

        btn_row = ttk.Frame(inp)
        btn_row.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Button(
            btn_row, text="▶ サマリー生成",
            command=self._on_generate,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="🔄 クリア",
                   command=self._on_clear_result).pack(side="left")

        # ─ 結果エリア ─
        res = ttk.LabelFrame(parent, text="結果", padding=10)
        res.grid(row=1, column=0, sticky="nsew", padx=(6, 0))
        res.columnconfigure(0, weight=1)
        res.rowconfigure(1, weight=1)

        self._judgment_var = tk.StringVar(value="")
        self._judgment_label = tk.Label(
            res, textvariable=self._judgment_var,
            font=FONT_JUDGMENT, bg=C_BG, anchor="w",
        )
        self._judgment_label.grid(row=0, column=0, sticky="ew", pady=(0, 4))

        rcols = ("項目", "値", "基準 / 通常比", "判定")
        self._result_tree = ttk.Treeview(
            res, columns=rcols, show="headings", height=9)
        for col, w, anc in zip(
            rcols, [140, 185, 160, 55], ["w", "w", "w", "center"],
        ):
            self._result_tree.heading(col, text=col)
            self._result_tree.column(col, width=w, anchor=anc)
        self._result_tree.tag_configure("ok", foreground=C_OK)
        self._result_tree.tag_configure("warn", foreground=C_WARN)
        self._result_tree.tag_configure("alert", foreground=C_ALERT)
        self._result_tree.tag_configure("neutral", foreground="black")
        self._result_tree.grid(row=1, column=0, sticky="nsew")

        ttk.Label(res, text="推奨アクション:", font=FONT_BOLD).grid(
            row=2, column=0, sticky="w", pady=(8, 2))
        self._action_text = tk.Text(
            res, height=4, wrap="word", font=FONT_STD,
            state="disabled", relief="flat", bg="#FAFAFA",
        )
        self._action_text.grid(row=3, column=0, sticky="ew")

        rbtn = ttk.Frame(res)
        rbtn.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(rbtn, text="📊 グラフ表示",
                   command=self._on_show_chart).pack(side="left", padx=(0, 8))
        ttk.Button(rbtn, text="💾 Excel 出力",
                   command=self._on_export_current).pack(side="left")

        self._ref_var.trace_add("write", self._on_ref_changed)
        self.bind("<Return>", lambda _e: self._on_generate())

    # ─── イベントハンドラ ──────────────────────────────────────────────────────

    def _on_no_split_toggle(self) -> None:
        state = "disabled" if self._no_split_var.get() else "normal"
        self._gap_spin.configure(state=state)

    def _on_select_folder(self) -> None:
        folder = filedialog.askdirectory(
            title="データフォルダを選択（INDIV*.csv が入ったフォルダ）")
        if not folder:
            return
        self._data_folder = Path(folder)
        self._folder_var.set(folder)

        # フォルダ内の CSV ファイル数を確認
        csv_count = sum(
            1 for f in self._data_folder.iterdir()
            if f.is_file() and INDIV_PATTERN.match(f.name)
        )
        if csv_count == 0:
            self._set_status(
                "⚠ フォルダ内に INDIV*.csv が見つかりません。正しいフォルダか確認してください。")
        else:
            self._set_status(
                f"フォルダ選択完了: INDIV*.csv {csv_count} 件  →  「ロット読み込み」を押してください")

    def _on_load_lots(self) -> None:
        if self._data_folder is None:
            messagebox.showwarning("未選択", "データフォルダを選択してください。")
            return

        if self._no_split_var.get():
            gap_seconds = 10 ** 9  # 実質無限大 → 分割しない
        else:
            try:
                gap_minutes = int(self._gap_var.get())
                gap_minutes = max(1, min(999, gap_minutes))
            except ValueError:
                gap_minutes = 30
            gap_seconds = gap_minutes * 60

        self._set_status("CSV 読み込み中...")
        self.update_idletasks()

        threading.Thread(
            target=self._load_lots_worker,
            args=(self._data_folder, gap_seconds),
            daemon=True,
        ).start()

    def _load_lots_worker(self, folder: Path, gap_seconds: int) -> None:
        try:
            # フォルダ内の全 INDIV*.csv を読み込む
            df, errors = _load_csvs_from_folder(folder)

            if df.empty:
                self.after(0, self._lots_done_empty, errors)
                return

            # 対象日の決定（フォルダ名が YYYYMMDD ならそれを使用、それ以外はデータから）
            folder_name = folder.name
            if DATE_PATTERN.match(folder_name):
                target_date = folder_name
            else:
                first_dt = df["日付時刻"].dropna().min()
                target_date = (
                    pd.Timestamp(first_dt).strftime("%Y%m%d")
                    if pd.notna(first_dt)
                    else dt.date.today().strftime("%Y%m%d")
                )

            # 時間ギャップでロット推定（UI の設定値で上書き）
            daily_cfg = copy.deepcopy(self._config.get("daily_summary", {}))
            daily_cfg["lot_gap_threshold_seconds"] = gap_seconds
            lots = assign_lots(df, target_date, daily_cfg)

            # 各ロットの品種番号を取得
            lot_products: dict[str, int] = {
                lot_iid: _dominant_product_no(lot_df)
                for lot_iid, lot_df in lots.items()
            }

            self.after(0, lambda: self._lots_done(
                lots, lot_products, target_date, errors))

        except Exception:
            err = traceback.format_exc()
            self.after(0, lambda: self._lots_error(err))

    def _lots_done_empty(self, errors: list[str]) -> None:
        msg = "フォルダ内に有効なデータが見つかりませんでした。\n"
        if errors:
            msg += "\n読み込みエラー:\n" + "\n".join(errors[:5])
        self._set_status("データなし")
        messagebox.showwarning("データなし", msg)

    def _lots_done(
        self,
        lots: dict[str, pd.DataFrame],
        lot_products: dict[str, int],
        target_date: str,
        errors: list[str],
    ) -> None:
        self._detected_lots = lots
        self._lot_order = list(lots.keys())
        self._lot_products = lot_products
        self._target_date = target_date
        self._all_summaries = []

        for item in self._lot_tree.get_children():
            self._lot_tree.delete(item)

        total = 0
        for i, (lot_iid, lot_df) in enumerate(lots.items(), start=1):
            start_ts = lot_df["日付時刻"].dropna().min()
            start_str = (pd.Timestamp(start_ts).strftime("%H:%M")
                         if pd.notna(start_ts) else "-")
            count = len(lot_df)
            total += count
            prod_no = lot_products.get(lot_iid, -1)
            prod_no_str = str(prod_no) if prod_no >= 0 else "?"
            self._lot_tree.insert(
                "", "end", iid=lot_iid,
                values=(i, prod_no_str, start_str, f"{count:,}", ""))

        status = f"{len(lots)} ロット検出  合計 {total:,} 件"
        if errors:
            status += f"  ⚠ 読込エラー {len(errors)} 件"
        self._set_status(status)

        if errors:
            messagebox.showwarning(
                "一部ファイルの読み込みエラー",
                "以下のファイルが読み込めませんでした:\n\n" + "\n".join(errors[:10]),
            )

        if self._lot_order:
            first = self._lot_order[0]
            self._lot_tree.selection_set(first)
            self._lot_tree.focus(first)
            self._select_lot(first)

    def _lots_error(self, err: str) -> None:
        self._set_status("読み込みエラー")
        messagebox.showerror("読み込みエラー",
                             f"データの読み込みに失敗しました。\n\n{err}")

    def _on_lot_select(self, _event=None) -> None:
        if self._skip_lot_select:
            return
        sel = self._lot_tree.selection()
        if sel:
            self._select_lot(sel[0])

    def _select_lot(self, lot_iid: str) -> None:
        self._current_lot_iid = lot_iid
        self._lot_id_var.set(lot_iid)
        self._on_clear_result()

        # 品種番号から製品名を自動補完（config 登録済みなら常に上書き）
        prod_no = self._lot_products.get(lot_iid, -1)
        if prod_no >= 0:
            known_name = self._config.get("product_names", {}).get(prod_no, "")
            if known_name:
                self._product_name_var.set(known_name)

    def _on_ref_changed(self, *_) -> None:
        try:
            val = float(self._ref_var.get())
            rl = self._current_reject_limit()
            self._limit_var.set(
                f"排除限界 ±{rl}g:  {val - rl:.2f} g 〜 {val + rl:.2f} g")
        except ValueError:
            self._limit_var.set("")

    def _current_reject_limit(self) -> float:
        prod_no = self._lot_products.get(self._current_lot_iid or "", -1)
        product_info = self._config.get("products", {}).get(prod_no, {})
        if "reject_limit_g" in product_info:
            return float(product_info["reject_limit_g"])
        return float(self._config.get("daily_summary", {}).get(
            "reject_limit_g", REJECT_LIMIT_DEFAULT))

    def _on_generate(self) -> None:
        self._config = load_config(force_reload=True)

        if not self._current_lot_iid or \
                self._current_lot_iid not in self._detected_lots:
            messagebox.showwarning("未選択", "ロット一覧からロットを選択してください。")
            return

        lot_id = self._lot_id_var.get().strip()
        if not lot_id:
            messagebox.showwarning("入力エラー", "ロット番号を入力してください。")
            return

        ref_text = self._ref_var.get().strip()
        reference_value: float | None = None
        if ref_text:
            try:
                reference_value = float(ref_text)
            except ValueError:
                messagebox.showerror("入力エラー", "基準値は数値で入力してください。")
                return

        lot_df = self._detected_lots[self._current_lot_iid]
        product_no = self._lot_products.get(self._current_lot_iid, -1)
        product_code = _product_code(product_no)

        product_name = self._product_name_var.get().strip()
        if not product_name:
            product_name = self._config.get("product_names", {}).get(
                product_no, f"品種番号{product_no}" if product_no >= 0 else "不明")

        baseline = {}
        date_str = self._target_date or dt.date.today().strftime("%Y%m%d")

        self._set_status("計算中...")
        self.update_idletasks()

        try:
            summary = summarize_lot(
                lot_df, product_no, product_code, product_name,
                lot_id, date_str, baseline, self._config,
                reference_value=reference_value,
            )
        except Exception:
            messagebox.showerror("計算エラー", traceback.format_exc())
            self._set_status("エラー")
            return

        self._current_summary = summary
        self._current_lot_df = lot_df
        self._display_result(summary)
        self._update_lot_row_judgment(self._current_lot_iid, summary.overall)

        self._all_summaries = [
            (s, df) for (s, df) in self._all_summaries if s.lot_id != lot_id
        ]
        self._all_summaries.append((summary, lot_df))

        self._set_status(f"完了:  {lot_id}  →  {summary.overall}")
        self._try_advance_lot()

    def _try_advance_lot(self) -> None:
        """次のロットをリストで選択状態にする。結果表示はクリアしない。"""
        if not self._current_lot_iid or not self._lot_order:
            return
        try:
            idx = self._lot_order.index(self._current_lot_iid)
        except ValueError:
            return
        if idx < len(self._lot_order) - 1:
            next_iid = self._lot_order[idx + 1]
            # selection_set が <<TreeviewSelect>> を発火するので、
            # そのイベントが _on_clear_result を呼ばないようフラグを立てる
            self._skip_lot_select = True
            self._lot_tree.selection_set(next_iid)
            self._lot_tree.focus(next_iid)
            self._lot_tree.see(next_iid)
            # イベントループがイベントを処理した後にフラグを解除
            self.after(0, lambda: setattr(self, "_skip_lot_select", False))
            # 次ロットの情報だけ更新（結果表示は残す）
            self._current_lot_iid = next_iid
            self._lot_id_var.set(next_iid)
            prod_no = self._lot_products.get(next_iid, -1)
            if prod_no >= 0:
                known_name = self._config.get("product_names", {}).get(prod_no, "")
                if known_name:
                    self._product_name_var.set(known_name)

    def _update_lot_row_judgment(self, lot_iid: str, overall: str) -> None:
        mark = {"正常": "◯", "要確認": "⚠", "異常": "✕"}.get(overall, "")
        tag = {"正常": "ok", "要確認": "warn", "異常": "alert"}.get(overall, "neutral")
        vals = self._lot_tree.item(lot_iid, "values")
        self._lot_tree.item(lot_iid,
                            values=(vals[0], vals[1], vals[2], vals[3], mark),
                            tags=(tag,))

    def _display_result(self, s: LotSummary) -> None:
        labels = {
            "正常": "【 正常  ◯ 】",
            "要確認": "【 要確認  ⚠ 】",
            "異常": "【 異常  ✕ 】",
        }
        colors = {"正常": C_OK, "要確認": C_WARN, "異常": C_ALERT}
        self._judgment_var.set(labels.get(s.overall, s.overall))
        self._judgment_label.configure(fg=colors.get(s.overall, "black"))

        for item in self._result_tree.get_children():
            self._result_tree.delete(item)

        thresholds = self._config.get("daily_summary", {}).get("thresholds", {})
        default_thr = self._config.get("default_thresholds", {})

        def _tag(j: str) -> str:
            return {"◯": "ok", "⚠": "warn", "✕": "alert"}.get(j, "neutral")

        def _g(v: float | None, d: int = 3) -> str:
            return f"{v:.{d}f} g" if v is not None else "-"

        def _ratio_str(r: float | None) -> str:
            if r is None:
                return "-"
            if math.isinf(r):
                return "∞ 倍"
            return f"通常の {r:.2f} 倍"

        def _ratio_or_abs(r: float | None, abs_str: str) -> str:
            """ratio があれば通常比、なければ固定閾値の文字列を返す。"""
            return _ratio_str(r) if r is not None else abs_str

        ref_str = _g(s.reference_value)
        rows: list[tuple[str, str, str, str]] = [
            ("総測定数",
             f"{s.total_count:,} 件", "-", ""),
            ("純粋OK数",
             f"{s.pure_ok_count:,} 件", "-", ""),
            ("基準値",
             ref_str, "-", ""),
            ("実際の平均",
             _g(s.actual_mean), ref_str, ""),
            ("差（実平均 − 基準値）",
             f"{s.mean_diff:+.3f} g" if s.mean_diff is not None else "-",
             f"±{thresholds.get('mean_diff_alert_g', 0.5):.1f} g",
             s.judgments["mean_diff"]),
            ("σ",
             _g(s.sigma, 4),
             _ratio_or_abs(
                 s.ratios.get("sigma"),
                 f"≤ {default_thr.get('sigma_alert_g', 0.6):.2f} g",
             ),
             s.judgments["sigma"]),
            ("軽量NG",
             f"{s.light_ng:,} 件  ({s.light_ng_rate * 100:.3f}%)",
             _ratio_or_abs(
                 s.ratios.get("light_ng"),
                 f"≤ {default_thr.get('light_ng_rate_alert', 0.010) * 100:.1f}%",
             ),
             s.judgments["light_ng"]),
            ("過量NG",
             f"{s.over_ng:,} 件  ({s.over_ng_rate * 100:.3f}%)",
             _ratio_or_abs(
                 s.ratios.get("over_ng"),
                 f"≤ {default_thr.get('heavy_ng_rate_alert', 0.010) * 100:.1f}%",
             ),
             s.judgments["over_ng"]),
            ("二個乗り",
             f"{s.twostack:,} 件  ({s.twostack_rate * 100:.3f}%)",
             _ratio_or_abs(
                 s.ratios.get("twostack"),
                 f"≤ {thresholds.get('twostack_rate_alert', 0.003) * 100:.1f}%",
             ),
             s.judgments["twostack"]),
            ("装置異常",
             f"{s.device_abnormal:,} 件  ({s.device_abnormal_rate * 100:.3f}%)",
             _ratio_or_abs(
                 s.ratios.get("device_abnormal"),
                 f"≤ {thresholds.get('device_abnormal_rate_alert', 0.003) * 100:.1f}%",
             ),
             s.judgments["device_abnormal"]),
        ]
        for name, val, ref, j in rows:
            self._result_tree.insert(
                "", "end",
                values=(name, val, ref, j),
                tags=(_tag(j),),
            )

        self._action_text.configure(state="normal")
        self._action_text.delete("1.0", "end")
        if s.actions:
            for i, action in enumerate(s.actions, 1):
                self._action_text.insert("end", f"{i}. {action}\n")
        else:
            self._action_text.insert("end", "特になし")
        if s.baseline_note:
            self._action_text.insert("end", f"\n{s.baseline_note}")
        self._action_text.configure(state="disabled")

    def _on_clear_result(self) -> None:
        self._judgment_var.set("")
        for item in self._result_tree.get_children():
            self._result_tree.delete(item)
        self._action_text.configure(state="normal")
        self._action_text.delete("1.0", "end")
        self._action_text.configure(state="disabled")
        self._current_summary = None
        self._current_lot_df = None

    def _on_show_chart(self) -> None:
        if self._current_summary is None or self._current_lot_df is None:
            messagebox.showinfo("情報", "先にサマリーを生成してください。")
            return
        ChartWindow(self, self._current_summary, self._current_lot_df)

    def _on_export_current(self) -> None:
        if self._current_summary is None:
            messagebox.showinfo("情報", "先にサマリーを生成してください。")
            return
        self._do_export([(self._current_summary, self._current_lot_df)])

    def _on_export_all(self) -> None:
        if not self._all_summaries:
            messagebox.showinfo(
                "情報",
                "サマリーが生成されていません。\n"
                "各ロットで「サマリー生成」を実行してから出力してください。",
            )
            return
        self._do_export(self._all_summaries)

    def _do_export(self, summaries: list[tuple[LotSummary, pd.DataFrame]]) -> None:
        s0 = summaries[0][0]
        default = f"ロットサマリー_{s0.product_code}_{s0.date}.xlsx"
        path = filedialog.asksaveasfilename(
            title="Excel ファイルの保存先を選択",
            defaultextension=".xlsx",
            filetypes=[("Excel ファイル", "*.xlsx"), ("すべてのファイル", "*.*")],
            initialfile=default,
        )
        if not path:
            return
        try:
            self._set_status("Excel 出力中...")
            self.update_idletasks()
            write_workbook(Path(path), summaries, per_day=len(summaries) > 1)
            self._set_status(f"保存完了:  {Path(path).name}")
            messagebox.showinfo("完了", f"Excel ファイルを保存しました。\n{path}")
        except Exception:
            messagebox.showerror(
                "エラー", f"Excel 出力に失敗しました。\n\n{traceback.format_exc()}")
            self._set_status("Excel 出力エラー")

    def _set_status(self, msg: str) -> None:
        self._status_var.set(msg)

    def _on_open_product_master(self) -> None:
        self._config = load_config(force_reload=True)
        dlg = ProductMasterDialog(self, self._config)
        self.wait_window(dlg)
        self._config = load_config()


class WCSummaryApp(tk.Tk):
    """WCSummaryPanel のスタンドアロン起動用ラッパー。"""

    def __init__(self) -> None:
        super().__init__()
        self.title(f"WC ロットサマリーツール  v{APP_VERSION}")
        self.geometry("1120x740")
        self.minsize(900, 600)
        panel = WCSummaryPanel(self)
        panel.pack(fill="both", expand=True)


# ─── グラフウィンドウ ─────────────────────────────────────────────────────────

class ChartWindow(tk.Toplevel):
    def __init__(
        self,
        parent: tk.Widget,
        summary: LotSummary,
        lot_df: pd.DataFrame,
    ) -> None:
        super().__init__(parent)
        self.title(f"グラフ  {summary.lot_id}")
        self.geometry("1000x580")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True)

        for tab_title, fig in [
            ("全データ 時系列", self._build_all_data(summary, lot_df)),
            ("OK品 時系列",     self._build_ok_timeseries(summary, lot_df)),
            ("ヒストグラム",    self._build_histogram(summary, lot_df)),
        ]:
            tab = ttk.Frame(nb)
            nb.add(tab, text=tab_title)
            self._embed(fig, tab)

    @staticmethod
    def _embed(fig: Figure, parent: ttk.Frame) -> None:
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)
        toolbar_frame = ttk.Frame(parent)
        toolbar_frame.grid(row=0, column=0, sticky="ew")
        canvas = FigureCanvasTkAgg(fig, master=parent)
        NavigationToolbar2Tk(canvas, toolbar_frame)
        canvas.draw()
        canvas.get_tk_widget().grid(row=1, column=0, sticky="nsew")

    # ── 共通ヘルパー ───────────────────────────────────────────────────────────

    @staticmethod
    def _ref_lines(ax, s: LotSummary, orient: str = "h") -> None:
        """基準値・実平均・±σ の補助線を描く。orient='h' or 'v'"""
        hline = ax.axhline if orient == "h" else ax.axvline
        if s.reference_value is not None:
            reject = float(s.baseline.get("reject_limit_g", REJECT_LIMIT_DEFAULT))
            hline(s.reference_value, color="#C00000", lw=1.8, label="基準値")
            hline(s.reference_value + reject, color="#C00000",
                  ls="--", lw=1.2, label=f"±{reject}g")
            hline(s.reference_value - reject, color="#C00000", ls="--", lw=1.2)
        if s.actual_mean is not None:
            hline(s.actual_mean, color="#548235", lw=1.5,
                  label=f"実平均 {s.actual_mean:.3f}g")
        if s.actual_mean is not None and s.sigma is not None:
            hline(s.actual_mean + 2 * s.sigma, color="#548235",
                  ls=":", lw=1.2, label=f"±2σ ({s.sigma:.4f}g)")
            hline(s.actual_mean - 2 * s.sigma, color="#548235", ls=":", lw=1.2)
            hline(s.actual_mean + 3 * s.sigma, color="#ED7D31",
                  ls=":", lw=1.0, label="±3σ")
            hline(s.actual_mean - 3 * s.sigma, color="#ED7D31", ls=":", lw=1.0)

    @staticmethod
    def _fmt_xaxis(ax) -> None:
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%H:%M"))
        ax.xaxis.set_major_locator(mdates.AutoDateLocator())
        for tick in ax.get_xticklabels():
            tick.set_rotation(30)
            tick.set_ha("right")

    # ── タブ 1: 全データ時系列 ─────────────────────────────────────────────────

    @classmethod
    def _build_all_data(cls, s: LotSummary, lot_df: pd.DataFrame) -> Figure:
        df = lot_df.dropna(subset=["測定値(g)"]).sort_values("日付時刻").copy()
        df["種別ラベル"] = _kind_labels(df)

        fig = Figure(figsize=(12, 5.0), dpi=96)
        ax = fig.add_subplot(111)

        ok = df[df["種別ラベル"] == "OK"]
        others = df[df["種別ラベル"] != "OK"]
        ax.scatter(ok["日付時刻"], ok["測定値(g)"],
                   s=6, color="#808080", alpha=0.45, label="OK")

        color_map = {
            "軽量NG": "#2F75B5",
            "過量NG": "#C00000",
            "二個乗り": "#7030A0",
            "装置異常": "#ED7D31",
        }
        for label, group in others.groupby("種別ラベル"):
            ax.scatter(group["日付時刻"], group["測定値(g)"],
                       s=36, color=color_map.get(str(label), "#000000"),
                       label=str(label), zorder=3)

        cls._ref_lines(ax, s, orient="h")
        ax.set_title(f"全データ時系列  {s.product_name}  {s.lot_id}",
                     fontsize=11, fontweight="bold")
        ax.set_xlabel("時刻")
        ax.set_ylabel("重量 (g)")
        cls._fmt_xaxis(ax)
        ax.grid(True, alpha=0.25)
        ax.legend(loc="best", fontsize=9)
        fig.tight_layout()
        return fig

    # ── タブ 2: OK品時系列 ────────────────────────────────────────────────────

    @classmethod
    def _build_ok_timeseries(cls, s: LotSummary, lot_df: pd.DataFrame) -> Figure:
        labels = _kind_labels(lot_df)
        ok_df = (lot_df[labels == "OK"]
                 .dropna(subset=["測定値(g)", "日付時刻"])
                 .sort_values("日付時刻"))

        fig = Figure(figsize=(12, 5.0), dpi=96)
        ax = fig.add_subplot(111)

        if ok_df.empty:
            ax.text(0.5, 0.5, "OK データなし",
                    ha="center", va="center", transform=ax.transAxes, fontsize=14)
        else:
            ax.scatter(ok_df["日付時刻"], ok_df["測定値(g)"],
                       s=6, color="#808080", alpha=0.5, label="OK")
            window = min(1000, max(1, len(ok_df) // 20))
            if window > 1:
                ma = ok_df["測定値(g)"].rolling(window, center=True, min_periods=1).mean()
                ax.plot(ok_df["日付時刻"], ma, color="#0066CC",
                        lw=1.6, label=f"移動平均 ({window}件)")
            cls._ref_lines(ax, s, orient="h")

        ax.set_title(f"OK品時系列  {s.product_name}  {s.lot_id}",
                     fontsize=11, fontweight="bold")
        ax.set_xlabel("時刻")
        ax.set_ylabel("重量 (g)")
        cls._fmt_xaxis(ax)
        ax.grid(True, alpha=0.25)
        ax.legend(loc="best", fontsize=9)
        fig.tight_layout()
        return fig

    # ── タブ 3: ヒストグラム ──────────────────────────────────────────────────

    @classmethod
    def _build_histogram(cls, s: LotSummary, lot_df: pd.DataFrame) -> Figure:
        labels = _kind_labels(lot_df)
        ok_df = lot_df[labels == "OK"].dropna(subset=["測定値(g)"])

        fig = Figure(figsize=(9, 5.0), dpi=96)
        ax = fig.add_subplot(111)

        if ok_df.empty:
            ax.text(0.5, 0.5, "OK データなし",
                    ha="center", va="center", transform=ax.transAxes, fontsize=14)
        else:
            vals = ok_df["測定値(g)"]
            n_bins = min(120, max(30, len(vals) // 50))
            ax.hist(vals, bins=n_bins, color="#808080",
                    alpha=0.65, edgecolor="white", linewidth=0.3)
            cls._ref_lines(ax, s, orient="v")

        ax.set_title(f"ヒストグラム（OK品）  {s.product_name}  {s.lot_id}",
                     fontsize=11, fontweight="bold")
        ax.set_xlabel("重量 (g)")
        ax.set_ylabel("件数")
        ax.grid(True, alpha=0.25, axis="y")
        ax.legend(loc="best", fontsize=9)
        fig.tight_layout()
        return fig


# ─── 製品マスター編集ダイアログ ──────────────────────────────────────────────────

class ProductEditDialog(tk.Toplevel):
    """1製品の追加・編集フォーム。"""

    _FLOAT_FIELDS: list[tuple[str, str, bool]] = [
        ("reject_limit_g", "排除限界 (g)", True),
        ("nominal_weight", "目標重量 (g)", False),
        ("normal_sigma", "通常 σ (g)", False),
    ]
    _RATE_FIELDS: list[tuple[str, str]] = [
        ("normal_light_ng_rate", "通常 軽量NG率 (%)"),
        ("normal_heavy_ng_rate", "通常 過量NG率 (%)"),
        ("normal_twostack_rate", "通常 二個乗り率 (%)"),
        ("normal_device_abnormal_rate", "通常 装置異常率 (%)"),
    ]

    def __init__(
        self,
        parent: tk.Widget,
        existing: dict | None = None,
        used_nos: set[int] | None = None,
    ) -> None:
        super().__init__(parent)
        self.title("製品追加" if existing is None else "製品編集")
        self.resizable(False, False)
        self.grab_set()
        self.configure(bg=C_BG)

        self._is_new = existing is None
        self._used_nos = used_nos or set()
        self.result: dict | None = None
        data = existing or {}

        frm = ttk.Frame(self, padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        row = 0

        # 品種番号
        ttk.Label(frm, text="品種番号 *:").grid(row=row, column=0, sticky="w", pady=3)
        self._no_var = tk.StringVar(value=str(data.get("_no", "")))
        no_spin = ttk.Spinbox(frm, textvariable=self._no_var, from_=1, to=9999, width=10)
        no_spin.grid(row=row, column=1, sticky="w", padx=8, pady=3)
        if not self._is_new:
            no_spin.configure(state="disabled")
        row += 1

        # 製品名
        ttk.Label(frm, text="製品名 *:").grid(row=row, column=0, sticky="w", pady=3)
        self._name_var = tk.StringVar(value=data.get("name", ""))
        ttk.Entry(frm, textvariable=self._name_var, width=30).grid(
            row=row, column=1, sticky="ew", padx=8, pady=3)
        row += 1

        # float フィールド（排除限界・目標重量・通常σ）
        self._float_vars: dict[str, tk.StringVar] = {}
        for key, label, required in self._FLOAT_FIELDS:
            text = f"{label} {'*' if required else ''}:".rstrip()
            ttk.Label(frm, text=text).grid(row=row, column=0, sticky="w", pady=3)
            raw = data.get(key)
            v = tk.StringVar(value=str(raw) if raw is not None else "")
            ttk.Entry(frm, textvariable=v, width=14).grid(
                row=row, column=1, sticky="w", padx=8, pady=3)
            self._float_vars[key] = v
            row += 1

        ttk.Separator(frm, orient="horizontal").grid(
            row=row, column=0, columnspan=2, sticky="ew", pady=6)
        row += 1
        ttk.Label(frm, text="通常値（空欄=未登録）", font=FONT_BOLD).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(0, 4))
        row += 1

        # rate フィールド（% 表示、保存は小数）
        self._rate_vars: dict[str, tk.StringVar] = {}
        for key, label in self._RATE_FIELDS:
            ttk.Label(frm, text=f"{label}:").grid(row=row, column=0, sticky="w", pady=3)
            raw = data.get(key)
            v = tk.StringVar(value=f"{raw * 100:.5f}" if raw is not None else "")
            ttk.Entry(frm, textvariable=v, width=14).grid(
                row=row, column=1, sticky="w", padx=8, pady=3)
            self._rate_vars[key] = v
            row += 1

        # ボタン
        btn_row = ttk.Frame(frm)
        btn_row.grid(row=row, column=0, columnspan=2, pady=(14, 0))
        ttk.Button(btn_row, text="OK", width=10, command=self._on_ok).pack(
            side="left", padx=6)
        ttk.Button(btn_row, text="キャンセル", command=self.destroy).pack(
            side="left", padx=6)

        self.bind("<Return>", lambda _e: self._on_ok())
        self.bind("<Escape>", lambda _e: self.destroy())
        self._center(parent)

    def _on_ok(self) -> None:
        try:
            no = int(self._no_var.get())
            if no <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("入力エラー", "品種番号は 1 以上の整数で入力してください。", parent=self)
            return
        if self._is_new and no in self._used_nos:
            messagebox.showerror("入力エラー", f"品種番号 {no} は既に登録されています。", parent=self)
            return
        name = self._name_var.get().strip()
        if not name:
            messagebox.showerror("入力エラー", "製品名を入力してください。", parent=self)
            return

        reject_str = self._float_vars["reject_limit_g"].get().strip()
        if not reject_str:
            messagebox.showerror("入力エラー", "排除限界 (g) を入力してください。", parent=self)
            return
        try:
            reject = float(reject_str)
        except ValueError:
            messagebox.showerror("入力エラー", "排除限界 (g) は数値で入力してください。", parent=self)
            return

        product: dict = {
            "_no": no,
            "name": name,
            "reject_limit_g": reject,
        }

        for key, _label, _req in self._FLOAT_FIELDS[1:]:
            s = self._float_vars[key].get().strip()
            if s:
                try:
                    product[key] = float(s)
                except ValueError:
                    messagebox.showerror("入力エラー", f"{_label} は数値で入力してください。", parent=self)
                    return

        for key, _label in self._RATE_FIELDS:
            s = self._rate_vars[key].get().strip()
            if s:
                try:
                    product[key] = float(s) / 100
                except ValueError:
                    messagebox.showerror("入力エラー", f"{_label} は数値 (%) で入力してください。", parent=self)
                    return

        self.result = product
        self.destroy()

    def _center(self, parent: tk.Widget) -> None:
        self.update_idletasks()
        px = parent.winfo_rootx() + parent.winfo_width() // 2
        py = parent.winfo_rooty() + parent.winfo_height() // 2
        self.geometry(f"+{px - self.winfo_width() // 2}+{py - self.winfo_height() // 2}")


class ProductMasterDialog(tk.Toplevel):
    """製品マスター一覧・追加・編集・削除ダイアログ。"""

    def __init__(self, parent: tk.Widget, config: dict) -> None:
        super().__init__(parent)
        self.title("製品マスター編集")
        self.geometry("720x480")
        self.minsize(580, 360)
        self.grab_set()
        self.configure(bg=C_BG)

        self._parent_app = parent
        self._products: dict[int, dict] = copy.deepcopy(config.get("products", {}))

        self._build_ui()
        self._refresh_tree()

    def _build_ui(self) -> None:
        outer = ttk.Frame(self, padding=10)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(0, weight=1)

        cols = ("品種番号", "製品名", "排除限界g", "通常σg", "通常軽量NG%")
        self._tree = ttk.Treeview(
            outer, columns=cols, show="headings", selectmode="browse")
        widths = [68, 230, 78, 80, 95]
        for col, w in zip(cols, widths):
            self._tree.heading(col, text=col)
            self._tree.column(col, width=w, anchor="w" if w > 100 else "center")

        sb = ttk.Scrollbar(outer, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=sb.set)
        self._tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        self._tree.bind("<Double-1>", lambda _e: self._on_edit())

        btn_col = ttk.Frame(outer, padding=(8, 0, 0, 0))
        btn_col.grid(row=0, column=2, sticky="n")
        for text, cmd in [
            ("追加", self._on_add),
            ("編集", self._on_edit),
            ("削除", self._on_delete),
        ]:
            ttk.Button(btn_col, text=text, width=10, command=cmd).pack(pady=4)

        bot = ttk.Frame(outer)
        bot.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        ttk.Button(bot, text="💾 保存して閉じる",
                   command=self._on_save).pack(side="right", padx=(6, 0))
        ttk.Button(bot, text="キャンセル",
                   command=self.destroy).pack(side="right")

    def _refresh_tree(self) -> None:
        for iid in self._tree.get_children():
            self._tree.delete(iid)
        for no, info in sorted(self._products.items()):
            sigma = info.get("normal_sigma")
            ng = info.get("normal_light_ng_rate")
            self._tree.insert("", "end", iid=str(no), values=(
                no,
                info.get("name", ""),
                info.get("reject_limit_g", "-"),
                f"{sigma:.4f}" if sigma is not None else "-",
                f"{ng * 100:.4f}" if ng is not None else "-",
            ))

    def _selected_no(self) -> int | None:
        sel = self._tree.selection()
        return int(sel[0]) if sel else None

    def _on_add(self) -> None:
        dlg = ProductEditDialog(self, used_nos=set(self._products.keys()))
        self.wait_window(dlg)
        if dlg.result:
            no = dlg.result.pop("_no")
            self._products[no] = dlg.result
            self._refresh_tree()
            self._tree.selection_set(str(no))

    def _on_edit(self) -> None:
        no = self._selected_no()
        if no is None:
            messagebox.showinfo("未選択", "編集する製品を選択してください。", parent=self)
            return
        data = dict(self._products[no])
        data["_no"] = no
        dlg = ProductEditDialog(self, existing=data)
        self.wait_window(dlg)
        if dlg.result:
            dlg.result.pop("_no", None)
            self._products[no] = dlg.result
            self._refresh_tree()
            self._tree.selection_set(str(no))

    def _on_delete(self) -> None:
        no = self._selected_no()
        if no is None:
            messagebox.showinfo("未選択", "削除する製品を選択してください。", parent=self)
            return
        name = self._products[no].get("name", str(no))
        if not messagebox.askyesno(
            "削除確認", f"品種番号 {no}「{name}」を削除しますか？", parent=self
        ):
            return
        del self._products[no]
        self._refresh_tree()

    def _on_save(self) -> None:
        try:
            save_products(self._products)
            load_config(force_reload=True)
            if hasattr(self._parent_app, "_config"):
                self._parent_app._config = load_config()
        except Exception as exc:
            messagebox.showerror("保存エラー", f"保存に失敗しました。\n{exc}", parent=self)
            return
        messagebox.showinfo("保存完了", "製品マスターを保存しました。", parent=self)
        self.destroy()


# ─── エントリポイント ──────────────────────────────────────────────────────────

def main() -> None:
    app = WCSummaryApp()
    app.update_idletasks()
    sw = app.winfo_screenwidth()
    sh = app.winfo_screenheight()
    w = app.winfo_width()
    h = app.winfo_height()
    app.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")
    app.mainloop()


if __name__ == "__main__":
    main()
