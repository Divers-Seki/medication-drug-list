"""薬の名前の一覧 drugs.json を、厚生労働省の最新のものにする。

「薬価基準収載品目リスト」のページから内用薬のExcelを探し、名前の検索に使う列だけを残す。
どこかで失敗したり、中身がおかしいときは、今の一覧を変えずにエラーで終わる。

使い方: python3 -I update_drugs.py
必要なもの: pip install openpyxl
"""
import datetime
import io
import json
import pathlib
import re
import sys
import urllib.error
import urllib.parse
import urllib.request

import openpyxl

TOP = "https://www.mhlw.go.jp/topics/{year}/04/tp{year}0401-01.html"
OUT = pathlib.Path(__file__).resolve().parent / "drugs.json"
COLUMNS = {"code": "薬価基準収載医薬品コード", "name": "品名", "spec": "規格", "maker": "メーカー名"}


def get(url: str) -> bytes:
    with urllib.request.urlopen(url, timeout=60) as r:
        return r.read()


def find_latest(today: datetime.date) -> tuple[str, str]:
    """内用薬のExcelのURLと適用日。ページは4月始まりの年度ごとに変わる"""
    year = today.year if today.month >= 4 else today.year - 1
    page = TOP.format(year=year)
    try:
        html = get(page).decode("cp932", "replace")
    except urllib.error.HTTPError as e:
        # 4月の初めは、新しい年度のページがまだないことがある
        if e.code != 404 or today.month != 4:
            raise
        page = TOP.format(year=year - 1)
        html = get(page).decode("cp932", "replace")
    found = re.findall(r'href="([^"]*/tp(\d{8})-01_01\.xlsx)"', html)
    if not found:
        sys.exit("内用薬のExcelが見つかりません。ページの形が変わっていないか確かめてください。")
    href, d = max(found, key=lambda x: x[1])
    return urllib.parse.urljoin(page, href), f"{d[:4]}-{d[4:6]}-{d[6:]}"


def read(data: bytes) -> list[list[str]]:
    rows = openpyxl.load_workbook(io.BytesIO(data), read_only=True).active.iter_rows(values_only=True)
    col = None
    items = {}
    for r in rows:
        cells = ["".join(str(c).split()) if c is not None else "" for c in r]
        if col is None:
            if all(v in cells for v in COLUMNS.values()):
                col = {k: cells.index(v) for k, v in COLUMNS.items()}
            continue
        code, name, spec, maker = (cells[col[k]] for k in COLUMNS)
        if code and name:
            items[(name, spec)] = [code, name, spec, maker]
    return sorted(items.values(), key=lambda x: (x[1], x[2]))


def main() -> None:
    old = json.loads(OUT.read_text(encoding="utf-8"))
    url, date = find_latest(datetime.date.today())
    if date <= old["date"]:
        print(f"新しい一覧はありません({old['date']}適用のまま)")
        return
    items = read(get(url))
    before = len(old["list"])
    if not before * 0.8 <= len(items) <= before * 1.3:
        sys.exit(f"件数が大きく変わっています({before}件 → {len(items)}件)。取り込みをやめました。")
    if not all(re.fullmatch(r"[0-9A-Z]{12}", x[0]) for x in items):
        sys.exit("コードの形が違うものがあります。取り込みをやめました。")
    data = {"v": 1, "source": old["source"], "date": date, "list": items}
    OUT.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n", encoding="utf-8")
    print(f"{date}適用の一覧にしました({before}件 → {len(items)}件)")


if __name__ == "__main__":
    main()
