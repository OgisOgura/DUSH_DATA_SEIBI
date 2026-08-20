"""
DUSH_DATA_SEIBI の3成果物（コードマスター／テーブル意味説明／カラム意味説明）
生成エージェント共通のExcel I/Oヘルパー。

想定利用方法（Bash経由）：
    python3 - <<'PY'
    import sys
    sys.path.insert(0, "agent/_lib")
    from xlsx_common import read_input, new_from_template, write_rows, iter_output_code_files

    data = read_input("input/MI/C14-DTAPF00090101_SIGNDB.xlsx")
    print(data["table"])
    for col in data["columns"]:
        print(col)
    PY

このファイル自体はテンプレート・入力ファイルを一切変更しない（読み取り関数）か、
呼び出し側が指定した出力パスにのみ書き込む（書き込み関数）。
"""

import glob
import os
import re

import openpyxl

_HEADER_RE = re.compile(r"^(?P<jp>.*?)（(?P<en>[A-Za-z0-9_]+)）$")


def parse_header(cell_value):
    """
    "テーブル概要（MEANING）" -> "MEANING"
    "MEANING" -> "MEANING"（日本語併記が無い場合はそのまま返す）
    None -> None
    """
    if cell_value is None:
        return None
    text = str(cell_value).strip()
    m = _HEADER_RE.match(text)
    if m:
        return m.group("en")
    return text


def header_map(ws, row=1):
    """ヘッダ行(row)を読み、{英語物理名: 列番号(1始まり)} を返す。"""
    mapping = {}
    for cell in ws[row]:
        name = parse_header(cell.value)
        if name:
            mapping[name] = cell.column
    return mapping


def read_input(xlsx_path):
    """
    input/<system>/<file>.xlsx を読み、
    {"table": {日本語列名: 値, ...}, "columns": [{日本語列名: 値, ...}, ...]}
    を返す。
    「テーブル」シートは1行目がヘッダ、2行目がデータの前提。
    「データ項目」シートは1行目がヘッダ、2行目以降が各カラムの前提。
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws_t = wb["テーブル"]
    ws_d = wb["データ項目"]

    t_headers = [c.value for c in ws_t[1]]
    t_values = [c.value for c in ws_t[2]]
    table = dict(zip(t_headers, t_values))

    d_headers = [c.value for c in ws_d[1]]
    columns = []
    for row in ws_d.iter_rows(min_row=2, values_only=True):
        if all(v is None for v in row):
            continue
        columns.append(dict(zip(d_headers, row)))

    return {"table": table, "columns": columns}


def new_from_template(template_path):
    """
    テンプレートを読み込み、(workbook, worksheet, header_map) を返す。
    シートはテンプレートの最初のシートを使う。
    呼び出し側が write_rows で行を追記したあと wb.save(output_path) すること。
    """
    wb = openpyxl.load_workbook(template_path)
    ws = wb.worksheets[0]
    headers = header_map(ws, row=1)
    return wb, ws, headers


def _clear_existing_rows(ws, min_row=2):
    """既存のデータ行を削除する（毎回テンプレートから作り直す方針のため）。"""
    if ws.max_row >= min_row:
        ws.delete_rows(min_row, ws.max_row - min_row + 1)


def write_rows(ws, headers, rows, code_value_columns=()):
    """
    rows: [{英語物理名: 値, ...}, ...] を、headers（{英語物理名: 列番号}）に従って
    ws の2行目以降に書き込む。既存データ行は事前にクリアする。

    code_value_columns: 先頭ゼロ落ち・日付誤変換を防ぐため文字列書式を強制する
    英語物理名のタプル（例 ("code_value",)）。
    """
    _clear_existing_rows(ws, min_row=2)
    for i, row in enumerate(rows, start=2):
        for name, value in row.items():
            col = headers.get(name)
            if col is None:
                raise KeyError(f"テンプレートに列 '{name}' が見つかりません: {sorted(headers)}")
            cell = ws.cell(row=i, column=col, value=value)
            if name in code_value_columns:
                cell.number_format = "@"


def iter_output_code_files(output_dir):
    """
    output/<system>/ 配下の既存 code_*.xlsx を全て読み、
    体系ごとの (source_table_name, code_type_name) -> code_category_id の対応を集めて返す。
    code-master-agent が既存の採番と重複しないよう参照するために使う。
    """
    registry = {}
    for path in sorted(glob.glob(os.path.join(output_dir, "code_*.xlsx"))):
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.worksheets[0]
        headers = header_map(ws, row=1)
        col_cat = headers.get("code_category_id")
        col_src = headers.get("source_table_name")
        col_type = headers.get("code_type_name")
        if not (col_cat and col_src and col_type):
            continue
        for row in ws.iter_rows(min_row=2, values_only=True):
            cat = row[col_cat - 1]
            src = row[col_src - 1]
            typ = row[col_type - 1]
            if cat and src and typ:
                registry[(src, typ)] = cat
    return registry
