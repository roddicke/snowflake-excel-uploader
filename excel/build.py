"""Excel 版ツール (.xlsm) を生成する。

    pip install xlsxwriter
    python excel/build.py [出力先.xlsm]

列定義と環境設定は Streamlit 版と同じ config.py から取り込む。
"""

from __future__ import annotations

import datetime
import io
import sys
import zipfile
from pathlib import Path

import xlsxwriter

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE.parent), str(HERE)]

import config  # noqa: E402
from vba_project import Module, build as build_vba  # noqa: E402

SHEETS = [  # (シート名, VBA のオブジェクト名)
    ("マスタ更新", "shMain"), ("プレビュー", "shPreview"), ("更新履歴", "shLog"),
    ("設定", "shConfig"), ("列定義", "shColumns"), ("メッセージ", "shMessages"),
]
CODE_MODULES = ["modUI", "modConfig", "modText", "modValidation", "modDb", "modApi", "modJson", "modAccessKey",
                "modPlatform", "modDialog"]
CLASS_MODULES = ["UploadData"]

KIND_TEXT = {"digits": "数字のみ", "text": "文字（数字のみ不可）", "code": "英数字・_・-", "free": "自由"}
ALL_MASTERS = "（すべて）"

MESSAGES = {
    "APP_TITLE": config.APP_TITLE,
    "PICK_FILE": "Excelファイルを選択（1行目は列名）: {1}",
    "FILE_PREFIX": "【{1}】",
    "FILE_NAME_WARN": "※ ファイル名に {1} が含まれていません。対象マスタが正しいか確認してください。",
    "FILE_OPEN": "「{1}」が Excel で開かれています。保存して閉じてから、もう一度実行してください。",
    "NO_FILE": "先に「ファイル選択・チェック」を実行してください。",
    "READ_FAILED": "Excelの読み込みに失敗しました: {1}",
    "COL_MISSING": "列が不足しています: {1}",
    "COL_EXTRA": "不要な列があります: {1}",
    "NO_ROWS": "データ行がありません",
    "REQUIRED": "必須項目が空白です",
    "CELL_ERROR": "セルがエラー値 (#N/A など) です",
    "DIGITS_ONLY": "数字項目に文字は入力できません: 「{1}」",
    "TEXT_NUMERIC": "文字項目に数字のみは入力できません: 「{1}」",
    "CODE_ONLY": "コードは英数字またはアンダースコアのみ入力できます: 「{1}」",
    "TOO_LONG": "最大桁数 {1} を超えています: 「{2}」",
    "PK_DUPLICATE": "主キーが重複しています「{1}」({2} 行目)",
    "BLANK": "(空白)",
    "ROW_LABEL": "行",
    "CHECK_OK": "チェックOK（{1} 件）。内容は「プレビュー」シートで確認できます。",
    "CHECK_NG": "エラーが {1} 件あります。修正してから、もう一度チェックしてください。",
    "CONNECTING": "Snowflake に接続しています...",
    "UPDATING": "更新中...",
    "CONFIRM": "[{1}] {2}\\nファイル: {3}\\n\\n現在のデータ {4} 件をすべて削除し、{5} 件に置換します。\\n実行しますか？",
    "CANCELLED": "更新を取り消しました（データは変更されていません）。",
    "UPDATED": "{1} を {2} 件で更新しました。",
    "UPDATE_FAILED": "更新に失敗しました（データは変更されていません）: {1}",
    "COUNT_MISMATCH": "登録件数がファイルの件数と一致しません。",
    "COMMIT_UNKNOWN": "更新の確定中にエラーが発生しました。「更新履歴」で結果を確認してください: {1}",
    "LOG_COUNT": "{1} 件",
    "LOG_FAILED": "更新履歴を取得できません: {1}",
    "LOG_EMPTY": "保存する更新履歴がありません。先に「更新履歴を取得」を実行してください。",
    "LOG_FILE": "更新履歴_{1}-{2}.xlsx",
    "LOG_SAVED": "保存しました: {1}",
    "DATE_INVALID": "登録日には日付を入力してください。",
    "ENV_INVALID": "「設定」シートの環境は stg または prd にしてください。",
    "SETTING_MISSING": "「設定」シートに {1} の行がありません。",
    "SETTING_EMPTY": "初期設定が完了していません（{1} / {2}）。管理者に連絡してください。",
    "MASTER_UNKNOWN": "マスタを選択してください: {1}",
    "NO_WINDOWS_USER": "更新者を確認できないため、更新できません。管理者に連絡してください。",
    "EXPIRY_LABEL": "アクセスキーの有効期限の自動取得",
    "EXPIRY_MANUAL": "取得できないため、KEY_EXPIRY の手入力の日付を使います。",
    "KEY_PICK": "管理者から受け取ったアクセスキーのファイルを選択",
    "KEY_FIRST": "この PC での初回利用です。次の画面で、管理者から受け取ったアクセスキーのファイル（.txt）を選択してください。",
    "KEY_NONE": "アクセスキーが登録されていません。",
    "KEY_BAD": "アクセスキーのファイルの内容が正しくありません。管理者に連絡してください。",
    "KEY_SAVED": "アクセスキーを登録しました。受け取ったファイルは削除してください。",
    "KEY_REJECTED": "アクセスキーが無効か、有効期限が切れています。管理者から新しいアクセスキーを受け取り、「アクセスキー登録」を実行してください。",
    "KEY_FOLDER": "アクセスキーの保存先が見つかりません。管理者に連絡してください。",
    "ACCESS_REFUSED": "サーバに接続を拒否されました。管理者に連絡してください。",
    "NETWORK_ERROR": "サーバに接続できません。ネットワークを確認してください。",
    "API_ERROR": "サーバでエラーが発生しました。管理者に連絡してください（番号: {1}）。",
    "BAD_RESPONSE": "サーバの応答を読み取れません。管理者に連絡してください。",
    "SERVER_INVALID": "接続先の設定が正しくありません。管理者に連絡してください。",
    "CONNECT_FAILED": "接続に失敗しました: {1}",
    "TEST_USER": "[{1}] 接続OK\\nユーザ: {2}\\nロール: {3}\\nウェアハウス: {4}\\n",
    "EMPLOYEE_LABEL": "社員情報（更新ログ用）",
}

# (キー, 既定値, 説明)。接続先の情報は未確定のため空欄にしておく
CONNECTION = [
    ("SERVER", "", "【要入力】<アカウント識別子>.snowflakecomputing.com"),
    ("ROLE", "", "空欄の場合はユーザの既定ロール（大文字・小文字を区別）"),
    ("WAREHOUSE", "", "空欄の場合はユーザの既定ウェアハウス（大文字・小文字を区別）"),
]
KEY_EXPIRY = "KEY_EXPIRY"                # 手入力
KEY_EXPIRY_AUTO = "KEY_EXPIRY_AUTO"      # 接続時に自動取得 (modDb.RefreshKeyExpiry)。あれば優先
WARN_DAYS = 7
LOCATIONS = [
    ("DATABASE", "5 マスタと作業表のデータベース"),
    ("SCHEMA", "5 マスタと作業表のスキーマ"),
    ("LOG_TABLE", "更新ログ表"),
]
LOG_HEADERS = ["LOG_ID", "TARGET_TABLE", "FILE_NAME", "ROW_COUNT", "SF_LOGIN_USER", "EMP_USER_ID", "EMP_NAME",
               "EMP_DEPARTMENT", "SQL_STATEMENT", "REGISTERED_AT", "USER_COMMENT"]


def vba_modules(overrides: dict[str, str] | None = None, extra_classes: dict[str, str] | None = None) -> list[Module]:
    """overrides / extra_classes はテスト用 (モジュール名 → ソース)。"""
    def read(name: str, ext: str) -> str:
        path = HERE / "src" / f"{name}.{ext}"
        return path.read_text(encoding="utf-8") if path.exists() else "Option Explicit\n"

    modules = [Module("ThisWorkbook", "Option Explicit\n", "workbook")]
    modules += [Module(code, read(code, "cls"), "sheet") for _, code in SHEETS]
    sources = {name: read(name, "bas") for name in CODE_MODULES} | (overrides or {})
    modules += [Module(name, src) for name, src in sources.items()]
    classes = {name: read(name, "cls") for name in CLASS_MODULES} | (extra_classes or {})
    return modules + [Module(name, src, "class") for name, src in classes.items()]


def build_workbook(path: str | Path, overrides: dict[str, str] | None = None,
                   extra_classes: dict[str, str] | None = None) -> None:
    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"title": config.APP_TITLE})
    wb.add_vba_project(io.BytesIO(build_vba(vba_modules(overrides, extra_classes))), True)
    wb.set_vba_name("ThisWorkbook")
    base = {"font_name": "Yu Gothic UI", "font_size": 10, "valign": "vcenter"}
    f = {k: wb.add_format(base | v) for k, v in {
        "cell": {}, "wrap": {"text_wrap": True, "valign": "top"}, "note": {"font_color": "#666666"},
        "title": {"font_size": 16, "bold": True}, "label": {"bold": True},
        "head": {"bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "border": 1, "border_color": "#BFBFBF"},
        "input": {"bg_color": "#FFF9E5", "border": 1, "border_color": "#BFBFBF", "num_format": "@"},
        "input_wrap": {"bg_color": "#FFF9E5", "border": 1, "border_color": "#BFBFBF", "num_format": "@",
                       "text_wrap": True, "valign": "top"},
        "date": {"bg_color": "#FFF9E5", "border": 1, "border_color": "#BFBFBF", "num_format": "yyyy/mm/dd",
                 "align": "left"},
        "banner": {"bold": True, "font_color": "#7F6000"},
        "auto_date": {"border": 1, "border_color": "#BFBFBF", "num_format": "yyyy/mm/dd", "align": "left"},
        "warn": {"bold": True, "font_color": "#C00000"},
        "center": {"align": "center"},
    }.items()}
    ws = {}
    for title, code in SHEETS:
        ws[code] = wb.add_worksheet(title)
        ws[code].set_vba_name(code)
        ws[code].hide_gridlines(2)
        ws[code].set_landscape()
        ws[code].fit_to_pages(1, 0)
    _main_sheet(ws["shMain"], f)
    ws["shPreview"].set_column("A:A", 6)
    ws["shPreview"].set_column("B:K", 18)
    ws["shPreview"].freeze_panes(1, 1)
    _log_sheet(ws["shLog"], f)
    _config_sheet(ws["shConfig"], f)
    _columns_sheet(ws["shColumns"], f)
    _messages_sheet(ws["shMessages"], f)
    ws["shMain"].activate()
    wb.close()


def _pick(key: str) -> str:
    """設定シートから現在の環境 (stg=B 列 / prd=C 列) の値を取り出す数式。"""
    return f"INDEX('設定'!$B$6:$C$40,MATCH(\"{key}\",'設定'!$A$6:$A$40,0),IF('設定'!$B$3=\"prd\",2,1))"


def _banner(ws, f) -> None:
    ws.write_formula(
        "B2", "=IF('設定'!$B$3=\"prd\",\"● prd 環境（本番）: 更新先は \",\"⚠ stg 環境（本番ではありません）: 更新先は \")"
              f"&{_pick('DATABASE')}&\".\"&{_pick('SCHEMA')}", f["banner"], "")


def _expiry_warning(ws, f) -> None:
    """アクセスキーの有効期限が近い、または過ぎたときだけ表示する。"""
    expiry = f"IF(N({_pick(KEY_EXPIRY_AUTO)})>0,{_pick(KEY_EXPIRY_AUTO)},{_pick(KEY_EXPIRY)})"
    ws.write_formula(
        "B3", f'=IF(N({expiry})=0,"",IF({expiry}<TODAY(),'
              f'"⚠ アクセスキーの有効期限（"&TEXT({expiry},"yyyy/mm/dd")&"）が過ぎています。管理者に連絡してください。",'
              f'IF({expiry}-TODAY()<={WARN_DAYS},'
              f'"⚠ アクセスキーの有効期限は "&TEXT({expiry},"yyyy/mm/dd")&" です。管理者に連絡してください。","")))',
        f["warn"], "")


def _master_list() -> str:
    return f"='列定義'!$K$2:$K${1 + len(config.MASTERS)}"


def _main_sheet(ws, f) -> None:
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 20)
    ws.set_column("C:C", 38)
    ws.set_column("D:D", 72)
    ws.write("B1", config.APP_TITLE, f["title"])
    ws.set_row(0, 30)
    _banner(ws, f)
    _expiry_warning(ws, f)
    ws.write("B4", "更新対象マスタ", f["label"])
    ws.merge_range("C4:D4", config.MASTERS_BY_CODE[config.DEFAULT_MASTER].display_name, f["input"])
    ws.data_validation("C4", {"validate": "list", "source": _master_list()})
    ws.write("B5", "対象テーブル", f["label"])
    ws.write_formula("C5", f"={_pick('DATABASE')}&\".\"&{_pick('SCHEMA')}&\".\"&MID($C$4,2,8)", f["cell"], "")
    ws.write("B6", "Excelファイル", f["label"])
    ws.merge_range("C6:D6", "", f["cell"])
    ws.write("B7", "結果", f["label"])
    ws.merge_range("C7:D7", "", f["wrap"])
    ws.set_row(6, 48)
    ws.write("B8", "コメント（任意）", f["label"])
    ws.merge_range("C8:D8", "", f["input_wrap"])
    ws.set_row(7, 36)
    ws.insert_button("B10", {"macro": "SelectAndCheck", "caption": "① ファイル選択・チェック", "width": 220, "height": 34})
    ws.insert_button("C10", {"macro": "RunUpdate", "caption": "② 更新実行", "width": 160, "height": 34, "x_offset": 100})
    ws.insert_button("D10", {"macro": "RegisterAccessKey", "caption": "アクセスキー登録", "width": 140, "height": 26,
                             "x_offset": 340, "y_offset": 4})
    ws.write("B13", "エラー一覧", f["label"])
    ws.write_row("B14", ["行", "項目", "内容"], f["head"])
    ws.freeze_panes(14, 0)


def _log_sheet(ws, f) -> None:
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 16)
    ws.set_column("C:D", 34)
    ws.set_column("E:I", 16)
    ws.set_column("J:J", 40)
    ws.set_column("K:K", 20)
    ws.set_column("L:L", 40)
    ws.write("B1", "更新履歴", f["title"])
    ws.set_row(0, 30)
    _banner(ws, f)
    ws.write("B3", "登録日（から）", f["label"])
    ws.write_formula("C3", "=TODAY()-30", f["date"])
    ws.write("B4", "登録日（まで）", f["label"])
    ws.write_formula("C4", "=TODAY()", f["date"])
    ws.write("B5", "対象マスタ", f["label"])
    ws.write("C5", ALL_MASTERS, f["input"])
    ws.data_validation("C5", {"validate": "list", "source": f"='列定義'!$K$2:$K${2 + len(config.MASTERS)}"})
    ws.write("B6", "結果", f["label"])
    ws.insert_button("B8", {"macro": "FetchHistory", "caption": "更新履歴を取得", "width": 150, "height": 30})
    ws.insert_button("C8", {"macro": "ExportHistory", "caption": "Excelで保存", "width": 150, "height": 30, "x_offset": 50})
    ws.write_row("B10", LOG_HEADERS, f["head"])
    ws.freeze_panes(10, 0)


def _config_sheet(ws, f) -> None:
    ws.set_column("A:A", 20)
    ws.set_column("B:C", 46)
    ws.set_column("D:D", 80)
    ws.write("A1", "設定", f["title"])
    ws.set_row(0, 30)
    ws.write("A3", "環境 (ENV)", f["label"])
    ws.write("B3", config.ENV, f["input"])
    ws.data_validation("B3", {"validate": "list", "source": list(config.ENVIRONMENTS)})
    ws.write("C3", "stg = テスト環境 / prd = 本番。ここを変えるだけで更新先が切り替わります", f["note"])
    ws.write("A4", "直近のエラー", f["label"])
    ws.write("B4", "", f["input"])
    ws.write_row("A5", ["キー", "stg", "prd", "説明"], f["head"])
    r = 5
    for key, default, note in CONNECTION:
        ws.write_row(r, 0, [key], f["cell"])
        ws.write_row(r, 1, [default, default], f["input"])
        ws.write(r, 3, note, f["note"])
        r += 1
    ws.write(r, 0, KEY_EXPIRY, f["cell"])
    for col in (1, 2):
        ws.write_blank(r, col, None, f["date"])
        ws.data_validation(r, col, r, col, {
            "validate": "date", "criteria": ">=", "value": datetime.date(2020, 1, 1),
            "error_title": "日付", "error_message": "日付を入力してください（例: 2027/12/27）"})
    ws.write(r, 3, f"アクセスキーの有効期限（手入力）。{WARN_DAYS} 日前から「マスタ更新」に警告を表示。空欄なら表示しない", f["note"])
    r += 1
    ws.write(r, 0, KEY_EXPIRY_AUTO, f["cell"])
    for col in (1, 2):
        ws.write_blank(r, col, None, f["auto_date"])
    ws.write(r, 3, "【入力不要】接続時に自動取得した有効期限。取得できた場合は KEY_EXPIRY より優先", f["note"])
    r += 1
    for key, note in LOCATIONS:
        ws.write(r, 0, key, f["cell"])
        ws.write_row(r, 1, [config.ENVIRONMENTS[e][key] for e in ("stg", "prd")], f["input"])
        ws.write(r, 3, note, f["note"])
        r += 1
    ws.insert_button(r + 1, 0, {"macro": "TestConnection", "caption": "接続テスト", "width": 140, "height": 30})
    ws.write(r + 1, 1, "接続と、必要な表を参照できるかを確認します（データは変更しません）", f["note"])
    ws.write(r + 3, 0, "管理者用のシートです。配布前に Alt+F8 → AdminSheets で隠してください", f["note"])
    ws.very_hidden()


def _columns_sheet(ws, f) -> None:
    ws.set_column("A:A", 12)
    ws.set_column("B:C", 32)
    ws.set_column("D:G", 10)
    ws.set_column("H:H", 22)
    ws.set_column("J:J", 12)
    ws.set_column("K:K", 50)
    ws.write_row("A1", ["マスタ", "列名", "DB列名", "種別", "最大桁数", "PK", "必須", "入力"], f["head"])
    r = 1
    for m in config.MASTERS:
        for c in m.columns:
            ws.write_row(r, 0, [m.code, c.label, c.db_name, c.kind, c.max_length], f["cell"])
            ws.write_row(r, 5, ["○" if c.pk else "", "○" if c.required else ""], f["center"])
            ws.write(r, 7, KIND_TEXT[c.kind], f["note"])
            r += 1
    ws.write_row("J1", ["マスタ", "表示名"], f["head"])
    for i, m in enumerate(config.MASTERS, start=1):
        ws.write_row(i, 9, [m.code, m.display_name], f["cell"])
    ws.write(len(config.MASTERS) + 1, 10, ALL_MASTERS, f["cell"])  # 更新履歴のドロップダウン用
    ws.freeze_panes(1, 0)
    ws.very_hidden()


def _messages_sheet(ws, f) -> None:
    ws.set_column("A:A", 20)
    ws.set_column("B:B", 100)
    ws.write_row("A1", ["キー", "文言"], f["head"])
    for i, (key, text) in enumerate(MESSAGES.items(), start=1):
        ws.write_row(i, 0, [key, text], f["cell"])
    ws.very_hidden()


def main() -> None:
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "dist" / f"{config.APP_TITLE}.xlsm"
    out.parent.mkdir(parents=True, exist_ok=True)
    build_workbook(out)
    assert zipfile.ZipFile(out).testzip() is None
    print(out)


if __name__ == "__main__":
    main()
