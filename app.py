# -*- coding: utf-8 -*-
"""
キュウリ葉面積推移 分析アプリ (Streamlit Community Cloud 対応)
- 複数 CSV / Excel (.xlsx/.xls) ファイルの同時アップロード・統合分析に対応
- 葉面積測定アプリから出力された CSV（解析日時, 区名, 葉面積率(%) 等）を自動認識
- 区名ごとの葉面積推移を折れ線グラフで可視化
"""

from __future__ import annotations

import io
import re
import altair as alt
import pandas as pd
import streamlit as st

# ==========================================
# 1. ページ設定
# ==========================================
st.set_page_config(
    page_title="キュウリ葉面積推移 分析アプリ",
    page_icon="🥒",
    layout="wide",
)

# ==========================================
# 2. ユーティリティ関数
# ==========================================
def read_uploaded_file(uploaded_file) -> tuple[pd.DataFrame | None, str | None]:
    """アップロードされたCSVまたはExcelファイルをDataFrameとして読み込む。"""
    name = uploaded_file.name
    lower_name = name.lower()
    raw_bytes = uploaded_file.getvalue()

    if lower_name.endswith(".csv"):
        last_err = None
        for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis", "euc_jp"):
            try:
                df = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc)
                return df, None
            except Exception as exc:
                last_err = exc
        return None, f"{name}: CSVの読み込みに失敗しました ({last_err})"

    if lower_name.endswith((".xlsx", ".xls")):
        try:
            df = pd.read_excel(io.BytesIO(raw_bytes))
            return df, None
        except ImportError:
            return None, f"{name}: Excel (.xlsx/.xls) の読み込みには openpyxl が必要です。"
        except Exception as exc:
            return None, f"{name}: Excelの読み込みに失敗しました ({exc})"

    return None, f"{name}: 未対応のファイル形式です (.csv, .xlsx, .xls に対応)。"


def guess_column(columns: list[str], candidates: list[str]) -> str | None:
    """候補リストから一致または部分一致する列名を推定する。"""
    for exact in candidates:
        if exact in columns:
            return exact
    lower_map = {c.lower(): c for c in columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    for cand in candidates:
        for col in columns:
            if cand.lower() in col.lower():
                return col
    return None


def format_plot_name(val) -> str:
    """区名を見やすい文字列に整形する (例: 1.0 -> '1', 空欄 -> '未設定')。"""
    if pd.isna(val):
        return "未設定"
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    text = str(val).strip()
    return text if text else "未設定"


def natural_sort_key(text: str):
    """区名を数値優先で自然順ソートするキー。"""
    return [int(part) if part.isdigit() else part for part in re.split(r"(\d+)", text)]


# ==========================================
# 3. メインアプリ
# ==========================================
def main() -> None:
    st.title("🥒 キュウリ葉面積推移 分析アプリ")
    st.caption("複数CSV / Excel一括アップロード対応 ・ 区名ごとの葉面積推移を折れ線グラフで可視化")

    uploaded_files = st.file_uploader(
        "測定結果の CSV または Excel (.xlsx, .xls) ファイルをアップロードしてください（複数選択可）",
        type=["csv", "xlsx", "xls"],
        accept_multiple_files=True,
    )

    if not uploaded_files:
        st.info(
            "上のエリアに葉面積測定アプリから出力した CSV ファイルなどを1つ以上ドラッグ＆ドロップしてください。\n\n"
            "複数のファイルをまとめてアップロードすると、自動的に統合して区名ごとの推移を分析できます。"
        )
        return

    # --- 複数ファイル読み込み & 統合 ---
    frames: list[pd.DataFrame] = []
    errors: list[str] = []

    for f in uploaded_files:
        df_part, err = read_uploaded_file(f)
        if err:
            errors.append(err)
            continue
        if df_part is not None and not df_part.empty:
            df_part = df_part.copy()
            df_part["アップロード元ファイル"] = f.name
            frames.append(df_part)

    for err in errors:
        st.error(err)

    if not frames:
        st.warning("有効なデータを含むファイルがありませんでした。")
        return

    raw_df = pd.concat(frames, ignore_index=True)
    all_cols = list(raw_df.columns)

    # --- サイドバー設定 ---
    with st.sidebar:
        st.header("分析設定")

        # 列マッピング（出力CSVの列名を最優先で自動推定 + 手動変更可能）
        default_plot_col = guess_column(
            all_cols, ["区名", "試験区番号", "試験区", "区", "plot", "plot_id"]
        ) or all_cols[0]
        default_time_col = guess_column(
            all_cols, ["解析日時", "timestamp", "日時", "日付", "date", "datetime", "time"]
        ) or all_cols[0]
        default_val_col = guess_column(
            all_cols,
            [
                "葉面積率(%)",
                "leaf_area_percentage (%)",
                "leaf_area_percentage",
                "葉面積(%)",
                "葉面積",
                "抽出ピクセル数(px)",
                "extracted_pixels",
            ],
        ) or all_cols[0]

        with st.expander("列の割り当て設定", expanded=False):
            plot_col = st.selectbox("区名列", all_cols, index=all_cols.index(default_plot_col))
            time_col = st.selectbox("日時列", all_cols, index=all_cols.index(default_time_col))

            numeric_candidates = [
                c for c in all_cols
                if c not in (plot_col, time_col, "アップロード元ファイル")
            ] or all_cols
            val_default_idx = (
                numeric_candidates.index(default_val_col)
                if default_val_col in numeric_candidates
                else 0
            )
            val_col = st.selectbox("葉面積（Y軸）列", numeric_candidates, index=val_default_idx)

        dedup = st.checkbox("重複行を除外する（区名・日時・値が同一の行）", value=True)
        agg_mode = st.radio(
            "グラフの集計方法",
            ["生データ（全測定点）", "日別平均", "移動平均（3点）"],
            index=0,
        )

    # --- データクレンジング ---
    work_df = raw_df.copy()
    work_df["_plot"] = work_df[plot_col].apply(format_plot_name)
    work_df["_time"] = pd.to_datetime(work_df[time_col], errors="coerce")
    work_df["_value"] = pd.to_numeric(work_df[val_col], errors="coerce")

    invalid_count = int(work_df[["_time", "_value"]].isna().any(axis=1).sum())
    work_df = work_df.dropna(subset=["_time", "_value"]).copy()

    if invalid_count > 0:
        st.warning(f"日時または数値として解釈できない {invalid_count} 行を除外しました。")

    if work_df.empty:
        st.error("有効な日時・数値データがありません。サイドバーの「列の割り当て設定」を確認してください。")
        return

    if dedup:
        before_n = len(work_df)
        work_df = work_df.drop_duplicates(subset=["_plot", "_time", "_value"]).copy()
        removed_n = before_n - len(work_df)
        if removed_n > 0:
            st.caption(f"重複していた {removed_n} 行を除外しました。")

    work_df = work_df.sort_values(["_plot", "_time"]).reset_index(drop=True)

    # --- サイドバー: 区名・期間フィルタ ---
    plot_options = sorted(work_df["_plot"].unique().tolist(), key=natural_sort_key)
    min_date = work_df["_time"].min().date()
    max_date = work_df["_time"].max().date()

    with st.sidebar:
        selected_plots = st.multiselect(
            "表示する区名",
            options=plot_options,
            default=plot_options,
        )
        date_range = st.date_input(
            "表示期間",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
        )
        file_options = sorted(work_df["アップロード元ファイル"].unique().tolist())
        selected_files = st.multiselect(
            "対象ファイル",
            options=file_options,
            default=file_options,
        )

        default_palette = [
            "#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd",
            "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf",
        ]
        plot_colors: dict[str, str] = {}
        with st.expander("区名ごとの色設定", expanded=True):
            if st.button("色を初期値に戻す", use_container_width=True):
                for idx, p_id in enumerate(plot_options):
                    st.session_state[f"color_{p_id}"] = default_palette[idx % len(default_palette)]
            cols = st.columns(2)
            for idx, p_id in enumerate(selected_plots):
                default_col = default_palette[plot_options.index(p_id) % len(default_palette)]
                with cols[idx % 2]:
                    plot_colors[p_id] = st.color_picker(
                        f"{p_id}",
                        value=default_col,
                        key=f"color_{p_id}",
                    )

    if not selected_plots:
        st.warning("表示する区名を1つ以上選択してください。")
        return

    if isinstance(date_range, (tuple, list)) and len(date_range) == 2:
        start_d, end_d = date_range
    else:
        start_d = end_d = date_range if not isinstance(date_range, (tuple, list)) else date_range[0]

    filtered_df = work_df[
        (work_df["_plot"].isin(selected_plots))
        & (work_df["_time"].dt.date >= start_d)
        & (work_df["_time"].dt.date <= end_d)
        & (work_df["アップロード元ファイル"].isin(selected_files))
    ].copy()

    if filtered_df.empty:
        st.warning("選択した条件に一致するデータがありません。")
        return

    # --- 集計処理 ---
    if agg_mode == "日別平均":
        plot_df = (
            filtered_df.assign(_date=filtered_df["_time"].dt.floor("D"))
            .groupby(["_plot", "_date"], as_index=False)["_value"]
            .mean()
            .rename(columns={"_date": "_time"})
        )
        plot_df["アップロード元ファイル"] = "日別平均"
    elif agg_mode == "移動平均（3点）":
        plot_df = filtered_df.sort_values(["_plot", "_time"]).copy()
        plot_df["_value"] = (
            plot_df.groupby("_plot")["_value"]
            .transform(lambda s: s.rolling(window=3, min_periods=1).mean())
        )
    else:
        plot_df = filtered_df.copy()

    plot_df = plot_df.sort_values(["_plot", "_time"])

    # --- サマリーメトリクス ---
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("読み込みファイル数", f"{len(selected_files)} 件")
    m2.metric("対象区数", f"{filtered_df['_plot'].nunique()} 区")
    m3.metric("総データ点数", f"{len(filtered_df):,} 点")
    m4.metric("全体平均", f"{filtered_df['_value'].mean():.2f}")

    # --- 折れ線グラフ表示 ---
    st.subheader(f"区名別 {val_col} の推移（{agg_mode}）")

    active_plots = [p for p in plot_options if p in filtered_df["_plot"].unique()]
    color_scale = alt.Scale(
        domain=active_plots,
        range=[plot_colors[p] for p in active_plots],
    )

    tab_all, tab_each = st.tabs(["全区 重ね合わせグラフ", "区別 個別グラフ"])

    with tab_all:
        base_chart = (
            alt.Chart(plot_df)
            .mark_line(point=alt.OverlayMarkDef(filled=True, size=60))
            .encode(
                x=alt.X("_time:T", title="日時", axis=alt.Axis(format="%m月%d日")),
                y=alt.Y("_value:Q", title=val_col, scale=alt.Scale(zero=False)),
                color=alt.Color(
                    "_plot:N",
                    title="区名",
                    sort=active_plots,
                    scale=color_scale,
                ),
                tooltip=[
                    alt.Tooltip("_plot:N", title="区名"),
                    alt.Tooltip("_time:T", title="日時", format="%Y-%m-%d %H:%M"),
                    alt.Tooltip("_value:Q", title=val_col, format=".2f"),
                    alt.Tooltip("アップロード元ファイル:N", title="ファイル"),
                ],
            )
            .properties(height=460)
            .interactive()
        )
        st.altair_chart(base_chart, use_container_width=True)

    with tab_each:
        facet_chart = (
            alt.Chart(plot_df)
            .mark_line(point=alt.OverlayMarkDef(filled=True, size=60))
            .encode(
                x=alt.X("_time:T", title="日時", axis=alt.Axis(format="%m月%d日")),
                y=alt.Y("_value:Q", title=val_col, scale=alt.Scale(zero=False)),
                color=alt.Color(
                    "_plot:N",
                    title="区名",
                    sort=active_plots,
                    scale=color_scale,
                    legend=None,
                ),
                tooltip=[
                    alt.Tooltip("_plot:N", title="区名"),
                    alt.Tooltip("_time:T", title="日時", format="%Y-%m-%d %H:%M"),
                    alt.Tooltip("_value:Q", title=val_col, format=".2f"),
                ],
            )
            .properties(width=340, height=240)
            .facet(facet=alt.Facet("_plot:N", title="区名", sort=active_plots), columns=2)
            .resolve_scale(y="independent")
        )
        st.altair_chart(facet_chart, use_container_width=False)

    # --- 区名ごとの統計サマリー表 ---
    st.subheader("区別サマリー")
    summary_rows = []
    for p_id in sorted(filtered_df["_plot"].unique().tolist(), key=natural_sort_key):
        sub = filtered_df[filtered_df["_plot"] == p_id].sort_values("_time")
        first_val = sub["_value"].iloc[0]
        last_val = sub["_value"].iloc[-1]
        summary_rows.append(
            {
                "区名": p_id,
                "データ数": len(sub),
                "開始日時": sub["_time"].iloc[0].strftime("%Y-%m-%d %H:%M"),
                "終了日時": sub["_time"].iloc[-1].strftime("%Y-%m-%d %H:%M"),
                "初期値": round(float(first_val), 2),
                "最新値": round(float(last_val), 2),
                "増減": round(float(last_val - first_val), 2),
                "平均": round(float(sub["_value"].mean()), 2),
                "最小": round(float(sub["_value"].min()), 2),
                "最大": round(float(sub["_value"].max()), 2),
            }
        )
    summary_df = pd.DataFrame(summary_rows)
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    # --- 統合データ一覧 & CSVエクスポート ---
    with st.expander("統合データ一覧・ダウンロード", expanded=False):
        display_df = filtered_df.drop(columns=["_plot", "_time", "_value"])
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        csv_bytes = display_df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="統合データをCSVでダウンロード (Excel対応 UTF-8 BOM)",
            data=csv_bytes,
            file_name="merged_leaf_area_results.csv",
            mime="text/csv",
        )


main()