"""【本社リスト検索】マスタメンテナンスツール (Streamlit in Snowflake)"""

from __future__ import annotations

import pandas as pd
import streamlit as st
from snowflake.snowpark.context import get_active_session

import config
import db
from validation import issues_to_frame, read_excel, validate

def show_table(data: pd.DataFrame) -> None:
    """st.dataframe の互換ラッパー。

    Snowsight の Streamlit バージョンによっては hide_index (1.23+) が使えないため、
    使えない場合はインデックスなしの DataFrame を表示する。
    """
    # 数値に桁区切りのカンマが付かないよう、数値列は文字列にして表示する
    data = data.copy()
    for col in data.columns:
        if pd.api.types.is_numeric_dtype(data[col]):
            data[col] = data[col].map(lambda v: "" if pd.isna(v) else str(v))
    try:
        st.dataframe(data, use_container_width=True, hide_index=True)
    except TypeError:
        st.dataframe(data.reset_index(drop=True), use_container_width=True)


st.set_page_config(page_title=config.APP_TITLE, layout="wide")
st.title(config.APP_TITLE)

session = get_active_session()
login_user = db.current_login_user(session, st)
st.caption(f"ログインユーザ: {login_user}")
if config.ENV != "prd":
    st.warning(f"⚠️ {config.ENV} 環境: 更新先は {config.DATABASE}.{config.SCHEMA} です（本番ではありません）")

tab_update, tab_log = st.tabs(["マスタ更新", "更新履歴"])

with tab_update:
    code = st.selectbox(
        "更新対象マスタ",
        options=[m.code for m in config.MASTERS],
        index=[m.code for m in config.MASTERS].index(config.DEFAULT_MASTER),
        format_func=lambda c: config.MASTERS_BY_CODE[c].display_name,
    )
    master = config.MASTERS_BY_CODE[code]

    st.write(f"対象テーブル: `{master.table}`")
    with st.expander("Excelの列定義"):
        show_table(
            pd.DataFrame([
                {"列名": c.label, "DB列名": c.db_name, "最大桁数": c.max_length,
                 "PK": "○" if c.pk else "", "必須": "○" if c.required else "", "入力": {
                     "digits": "数字のみ", "text": "文字（数字のみ不可）",
                     "code": "英数字・_", "free": "自由"}[c.kind]}
                for c in master.columns
            ]),
        )
        st.caption("列名は日本語名・DB列名のどちらでも可。"
                   + "、".join(config.SYSTEM_COLUMNS) + " は更新時に自動設定されます。")

    uploaded = st.file_uploader("Excelファイルを選択（1行目は列名）", type=["xlsx"], key=f"up_{code}")

    if uploaded is not None:
        expected_prefix = f"【{master.code}】"
        if expected_prefix not in uploaded.name:
            st.warning(f"ファイル名に {expected_prefix} が含まれていません。対象マスタが正しいか確認してください。")

        try:
            df = read_excel(uploaded, master)
        except Exception as e:
            st.error(f"Excelの読み込みに失敗しました: {db.safe_error(e)}")
            st.stop()

        issues = validate(df, master)
        st.subheader(f"プレビュー（{len(df)} 件）")
        preview = df.copy()
        preview.index = preview.index.astype(str)  # 行番号に桁区切りのカンマを付けない
        preview.index.name = "行"
        st.dataframe(preview, use_container_width=True)

        if issues:
            st.error(f"エラーが {len(issues)} 件あります。修正してから再度アップロードしてください。")
            show_table(issues_to_frame(issues))
            st.stop()

        st.success("チェックOK")
        current = db.count_rows(session, master)
        st.info(f"現在のデータ {current} 件をすべて削除し、アップロードした {len(df)} 件に置換します。")

        comment = st.text_area("コメント（任意）", key=f"comment_{code}")
        confirm = st.checkbox("上記内容で置換することを確認しました", key=f"confirm_{code}")
        if st.button("更新実行", type="primary", disabled=not confirm, key=f"run_{code}"):
            with st.spinner("更新中..."):
                try:
                    n = db.replace_table(
                        session,
                        master,
                        df,
                        file_name=uploaded.name,
                        login_user=login_user,
                        comment=comment.strip() or None,
                    )
                except Exception as e:
                    st.error(f"更新に失敗しました（データは変更されていません）: {db.safe_error(e)}")
                else:
                    st.success(f"{master.display_name} を {n} 件で更新しました。")
                    st.balloons()

with tab_log:
    st.subheader("更新履歴")
    today = (pd.Timestamp.now(tz="Asia/Tokyo")).date()
    f1, f2, f3 = st.columns([1, 1, 2])
    with f1:
        date_from = st.date_input("登録日（から）", value=today - pd.Timedelta(days=30))
    with f2:
        date_to = st.date_input("登録日（まで）", value=today)
    with f3:
        target = st.selectbox(
            "対象マスタ",
            options=["（すべて）"] + [m.code for m in config.MASTERS],
            format_func=lambda c: c if c == "（すべて）" else config.MASTERS_BY_CODE[c].display_name,
        )
    if st.button("再読み込み"):
        st.rerun() if hasattr(st, "rerun") else st.experimental_rerun()
    try:
        logs = db.fetch_logs(
            session,
            date_from=date_from,
            date_to=date_to,
            target_table=None if target == "（すべて）" else config.MASTERS_BY_CODE[target].table,
        )
    except Exception as e:
        st.warning(f"更新履歴を取得できません: {db.safe_error(e)}")
    else:
        st.caption(f"{len(logs)} 件")
        show_table(logs)
        st.download_button(
            "更新履歴をExcelでダウンロード",
            data=db.logs_to_excel(logs),
            file_name=f"更新履歴_{date_from:%Y%m%d}-{date_to:%Y%m%d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            disabled=logs.empty,
        )
