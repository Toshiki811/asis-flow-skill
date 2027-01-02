#!/usr/bin/env python3
"""selftest.py — build_heatmap.py が、決めたとおりに集計・判定し、入力の誤りで止まるかを、架空のブックで確かめる。

  python3 evals/selftest.py                                     # 架空のブックで
  python3 evals/selftest.py --book <業務マトリクス一覧.xlsx>      # あわせて、実物のブックの合計とも突き合わせる（asis-flow-skill の様式が変わったとき）

LibreOffice（soffice）があれば、書き出した式を計算し直して、保存した計算の結果と同じかも見る。
"""
import argparse
import json
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName

HERE = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE / "scripts"))
import build_heatmap as bh  # noqa: E402

HEAD = ["大分類", "中分類", "フローID", "順番", "ノード番号", "種別", "担当", "作業", "補足", "システム", "出典", "動作の種類", "量", "処理時間（分）", "時間の根拠"]
ROWS = [  # 大分類・中分類・フロー・順番・番号・種別・担当・作業・動作の種類・量・分・根拠
    ("経理", "支払", "F01", None, "start", "開始", "経理部", "開始", None, None, None, None),
    ("経理", "支払", "F01", 1, "P-001", "プロセス", "経理部", "請求書を照合する", "確認する", "中", 60, "人"),
    ("経理", "支払", "F01", 2, "P-002", "プロセス", "経理部", "<script>alert(1)</script>を確認する", "確認する", "中", 10, "仮"),
    ("経理", "支払", "F01", 3, "D-001", "判断", "経理部", "不備があるか", "判断する", "中", 2, "仮"),
    ("経理", "支払", "F01", 4, "P-003", "プロセス", "課長", "受け取って確かめる", "受け取る／確認する", "大（3件まとめて）", 15, "仮"),
    ("経理", "支払", "F01", 5, "S-001", "システム処理", "会計システム", "連携する", "システムが処理する", "中", 3, "人"),
    ("経理", "支払", "F01", 6, "SUB-001", "別フローへ", "経理部", "決算に進む", "別のフローへ進む", "中", 0, "仮"),
    ("人事", "—", "F02", 1, "P-001", "プロセス", "人事部", "=SUM の形の作業名", "入力する", "中", 2.5, "人"),
    ("人事", "—", "F02", 2, "P-002", "プロセス", "人事部", "新しい語の作業", "翻訳する", "中", 20, "人"),
    ("経理", "決算", "F03", 1, "P-001", "プロセス", "経理部", "決算書を作成する", "作成する", "特大", 45, "仮"),
    ("経理", "決算", "F03", 2, "F-001", "ファイル", "経理部", "決算書", None, None, None, None),
]


def book(path, rows=ROWS, head=HEAD, sheet="業務フローのノード一覧", title=None):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    if title:
        ws.append([title])
    ws.append(head)
    for a, b, f, no, nid, kind, lane, label, act, vol, minutes, by in rows:
        ws.append([a, b, f, no, nid, kind, lane, None, None, None, "手順書 p.1", act, vol, minutes, by])
        c = ws.cell(ws.max_row, 8, label)
        c.data_type = "s"
    base = wb.create_sheet("処理時間の基準")
    for r in (["動作の種類", "小", "中", "大", "特大"], ["受け取る", 1, 2, 5, 15], ["確認する", 2, 5, 15, 120]):
        base.append(r)
    wb.defined_names["処理時間の表"] = DefinedName("処理時間の表", attr_text="'処理時間の基準'!$A$1:$E$3")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def counted(path, counts, to):
    """業務マトリクスのシートに、件数のセル（札のコメント付き）を足した写し"""
    wb = load_workbook(path)
    ws = wb.create_sheet("業務マトリクス")
    for r, (f, n) in enumerate(counts.items(), 3):
        c = ws.cell(r, 8, n)
        c.comment = Comment(f"件数 {f}｜人が入れる欄（数）\n業務の名前", "x")
    to.mkdir(parents=True, exist_ok=True)
    wb.save(to / path.name)
    return to / path.name


def run(src, out, *args):
    r = subprocess.run([sys.executable, str(HERE / "scripts" / "build_heatmap.py"), str(src), "--to", str(out), *args], capture_output=True, text=True)
    return r.returncode, r.stdout + r.stderr


def embedded(path):
    return json.loads(re.search(r"^const M = (.*);$", path.read_text(encoding="utf-8"), re.M).group(1))


def shown(path):
    """{シート: {番地: 保存してある値}}（空の文字は None と同じに見る）"""
    return {ws.title: {c.coordinate: round(c.value, 6) if isinstance(c.value, float) else c.value for r in ws.iter_rows() for c in r if c.value not in (None, "")}
            for ws in load_workbook(path, data_only=True).worksheets}


def recalc(paths, to):
    """LibreOffice で計算し直した写し（openpyxl で保存し直して、保存してある計算の結果を消してから渡す。まとめて渡すと、起動が1回で済む）"""
    (to / "bare").mkdir(parents=True, exist_ok=True)
    bare = [to / "bare" / p.name for p in paths]
    for p, b in zip(paths, bare):
        load_workbook(p).save(b)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(to), *map(str, bare)], capture_output=True, timeout=180, check=True)
    return [to / b.name for b in bare]


def tests(tmp, real):
    out = []
    ok = lambda name, good, why="": out.append((name, bool(good), why))
    src, to = book(tmp / "in" / bh.BOOK), tmp / "out"
    code, log = run(src, to, "--high", "60", "--medium", "20")
    ok("正しいブックで、xlsx と html が出る", code == 0 and (to / "AI化ヒートマップ.xlsx").is_file() and (to / "AI化ヒートマップ.html").is_file(), log)
    m = embedded(to / "AI化ヒートマップ.html")
    cell = lambda flow, act: next(r for r in m["rows"] if r["flow"] == flow)["cells"].get(act)
    tasks = [t for r in m["rows"] for c in r["cells"].values() for t in c["tasks"]]
    ok("人の作業が、どれも1回だけ入る（開始・帳票・システム処理・別フローは入らない）", len(tasks) == 7 and len({(t["flow"], t["node"]) for t in tasks}) == 7)
    ok("合計が、対象の作業の時間の合計と同じ。対象外の箱は、数と時間を別に出す", m["total"] == 154.5 and (m["other"], m["other_minutes"]) == (2, 3), str(m["total"]))
    ok("2つの動きのある作業は、基準の表で長いほうの列に入り、2回数えない", cell("F01", "受け取る") is None and cell("F01", "確認する")["minutes"] == 85)
    ok("高・中・低は、境の分以上で決まる", [cell(*k)["level"] for k in (("F01", "確認する"), ("F03", "作成する"), ("F02", "翻訳する"), ("F02", "入力する"))] == ["高", "中", "中", "低"])
    ok("仮の値を含む欄だけに、仮の印が付く", cell("F01", "確認する")["soft"] and not cell("F02", "入力する")["soft"])
    ok("知らない動作の語は、「その他」の下に、その語のまま列になる", m["groups"][-1] == {"name": "その他", "actions": ["翻訳する"]})
    ok("同じ大分類の業務が、続けて並ぶ（大分類は出てきた順）", [r["flow"] for r in m["rows"]] == ["F01", "F03", "F02"])
    page = (to / "AI化ヒートマップ.html").read_text(encoding="utf-8")
    ok("html は1ファイルで開ける（外のファイルを読まない）・資料の文字を、タグとして書かない", not re.search(r"(src|href)=|url\(|@import|https?://", page) and "<script>alert" not in page)

    a = shown(to / "AI化ヒートマップ.xlsx")
    heat = load_workbook(to / "AI化ヒートマップ.xlsx")[bh.HEAT]
    ok("xlsx のヒートマップに、判定と時間が出る", any(v == "高\n85分（仮）" for v in a[bh.HEAT].values()) and any(v == "低\n2.5分" for v in a[bh.HEAT].values()), str(list(a[bh.HEAT].values())[:40]))
    ok("xlsx の判定は、境のセルを引く式", all("判定の基準" in c.value for r in heat.iter_rows(min_row=7, min_col=3) for c in r if isinstance(c.value, str) and "CHAR(10)" in c.value))
    ok("xlsx の「=」で始まる作業名は、文字のまま", "=SUM の形の作業名" in a[bh.TASKS].values())
    if shutil.which("soffice"):
        wb = load_workbook(to / "AI化ヒートマップ.xlsx")
        wb[bh.RULES]["B3"], wb[bh.RULES]["B4"] = 100, 50
        (tmp / "edit").mkdir()
        wb.save(tmp / "edit" / "a.xlsx")
        b, c = (shown(f) for f in recalc([to / "AI化ヒートマップ.xlsx", tmp / "edit" / "a.xlsx"], tmp / "calc"))
        diff = [(s, k, v, b.get(s, {}).get(k)) for s in a for k, v in a[s].items() if b.get(s, {}).get(k) != v]
        ok("保存した計算の結果が、LibreOffice で計算し直した値と同じ", not diff, str(diff[:3]))
        c = c[bh.HEAT].values()
        ok("境のセルを変えると、判定が変わる", "中\n85分（仮）" in c and "低\n45分（仮）" in c)
    else:
        print("（soffice が無いので、式の計算し直しは確かめていない）")

    ok("境の既定: 時間の長い欄から足して、約半分までが「高」・約8割までが「中」", bh.borders([50, 20, 10, 10, 5, 5]) == (50, 10) and bh.borders([20, 14, 10, 6, 6, 5, 5, 4, 4, 4, 2, 2, 1, 1]) == (10, 5))
    ok("境の既定: 欄がどれも同じ時間でも決まる（0 分の欄は「低」）", bh.borders([5, 5, 0]) == (5, 2.5) and bh.level(0, 5, 2.5) == "低")
    code, log = run(src, tmp / "auto")
    m2 = embedded(tmp / "auto" / "AI化ヒートマップ.html")
    ok("境を書かなければ、時間の偏りから決まる", code == 0 and m2["auto"] and (m2["high"], m2["medium"]) == (85, 45), log)

    # 件数込みの版
    ok("件数が入っていなければ、件数込みの版を案内しない・1件あたりの版に件数を出さない", "--count" not in log and m2["period"] is None and "件数" not in str(shown(tmp / "auto" / "AI化ヒートマップ.xlsx")[bh.SUMS]))
    work = counted(src, {"F01": "1,200件", "F02": 10, "F03": None}, tmp / "n")
    code, log = run(work, tmp / "cnt", "--count", "月")
    name = tmp / "cnt" / "AI化ヒートマップ_件数込み"
    mc = embedded(name.with_suffix(".html")) if code == 0 else {}
    at = lambda flow, act: next(r for r in mc["rows"] if r["flow"] == flow)["cells"][act]
    ok("件数込み: 別の名前で出る", code == 0 and sorted(p.name for p in (tmp / "cnt").iterdir()) == ["AI化ヒートマップ_件数込み.html", "AI化ヒートマップ_件数込み.xlsx"], log)
    ok("件数込み: 1件あたりの時間 × 業務の件数（1,200件 のような書き方も読む）", (at("F01", "確認する")["each"], at("F01", "確認する")["minutes"], at("F02", "入力する")["minutes"]) == (85, 102000, 25))
    ok("件数込み: 件数の無い業務は判定せず、合計・順位に入れず、名前を出す", at("F03", "作成する")["level"] is None and at("F03", "作成する")["minutes"] is None
       and mc["total"] == 87 * 1200 + 22.5 * 10 and all(mc["rows"][x["row"]]["flow"] != "F03" for x in mc["rank"]) and mc["nocount"] == ["決算"] and "決算" in log)
    ok("件数込み: 件数の期間を、題と出力に書く", "月あたり" in mc["title"] and "「月の件数」" in log)
    code, log = run(work, tmp / "one")
    ok("件数が入っているブックから1件あたりの版を作ると、件数込みの版を案内する（中身は変わらない）", code == 0 and "--count" in log and embedded(tmp / "one" / "AI化ヒートマップ.html")["total"] == 154.5)
    a = shown(name.with_suffix(".xlsx"))
    ok("件数込み: xlsx に、時間・件数の未入力が出る", {"高\n1700時間（仮）", "—\n1件 45分（仮）", "未入力"} <= set(a[bh.HEAT].values()), str(list(a[bh.HEAT].values())))
    if shutil.which("soffice"):
        wb = load_workbook(name.with_suffix(".xlsx"))
        wb[bh.SUMS]["D2"] = 1
        (tmp / "edit" / "b").mkdir()
        wb.save(tmp / "edit" / "b" / "b.xlsx")
        b, c = (shown(f) for f in recalc([name.with_suffix(".xlsx"), tmp / "edit" / "b" / "b.xlsx"], tmp / "calc2"))
        diff = [(s, k, v, b.get(s, {}).get(k)) for s in a for k, v in a[s].items() if b.get(s, {}).get(k) != v]
        ok("件数込み: 保存した計算の結果が、LibreOffice で計算し直した値と同じ", not diff, str(diff[:3]))
        ok("件数込み: 「時間の集計」の件数を変えると、判定までつながって変わる", "低\n1.4時間（仮）" in c[bh.HEAT].values() and 60 in c[bh.TASKS].values(), str(list(c[bh.HEAT].values())))
    lines = {"start": ["P-001"], "P-001": ["D-001"], "D-001": ["P-002", "P-003"], "P-002": ["P-001"], "P-003": ["P-004", "S-001"], "P-004": ["end"], "S-001": [], "end": [], "F-001": []}
    ok("分岐による作業: 差し戻しの道だけ（戻りの線・2本とも進む線・帳票を、分岐と取り違えない）", bh.by_branch(lines, {"D-001"}) & {"P-001", "D-001", "P-002", "P-003", "P-004", "S-001"} == {"P-002"})
    ok("分岐による作業: 終わりまでたどれなければ、印を付けない", bh.by_branch({"P-001": ["P-002"], "P-002": []}, set()) is None and bh.by_branch({"start": ["P-001"], "P-001": ["start"]}, set()) is None)
    ok("「行き先」の書き方を読む", [bh.EXIT.match(x).groups() for x in ("→ P-002 ②", "「5万円以上」→（推定） P-005 ⑤ Q-010", "→（推定）end2 終了（差し戻し） Q-006", "→（システム連携）S-001 ③")]
       == [(None, "P-002"), ("「5万円以上」", "P-005"), (None, "end2"), (None, "S-001")])
    ok("時間の丸めは四捨五入（Excel の ROUND と同じ）", (bh.num(0.25), bh.num(2.35), bh.num(4.0), bh.span(5001, "月"), bh.span(59, "月"), bh.span(90, None)) == (0.3, 2.4, 4, "83.4時間", "59分", "90分"))

    # 入力の探し方・様式
    shutil.copytree(src.parent, tmp / "deliver" / "納品物")
    ok("出力先のフォルダを渡しても、納品物/ の中のブックを読む", run(tmp / "deliver", tmp / "o2")[0] == 0)
    ok("見出しの上に題の行がある様式も読む", run(book(tmp / "t" / bh.BOOK, title="業務の一覧"), tmp / "o3")[0] == 0)
    names = {"作業": "業務内容", "担当": "部署", "処理時間（分）": "所要"}
    styled = book(tmp / "s" / bh.BOOK, head=[names.get(h, h) for h in HEAD], sheet="作業一覧")
    (styled.parent / "業務マトリクス一覧.columns.json").write_text(
        json.dumps({"sheets": {"作業一覧": {"canon": "業務フローのノード一覧", "header_rows": 1, "columns": HEAD}}}, ensure_ascii=False), encoding="utf-8")
    ok("シート・列の名前を変えた様式は、となりの columns.json を通して読む", run(styled, tmp / "o4")[0] == 0 and embedded(tmp / "o4" / "AI化ヒートマップ.html")["total"] == 154.5)

    # 止まるとき（何も書き出さない）
    changed = lambda i, **kw: [tuple(kw.get(n, v) for n, v in zip(("大", "中", "フ", "順", "番", "種", "担", "作", "動", "量", "分", "根"), r)) if k == i else r for k, r in enumerate(ROWS)]
    (tmp / "bad" / "x").mkdir(parents=True)
    (tmp / "bad" / "x" / bh.BOOK).write_text("xlsx でない", encoding="utf-8")
    for i, (name, src_, args, word) in enumerate([
            ("ブックが無い", tmp / "none", (), "見つからない"),
            ("ブックが壊れている", tmp / "bad" / "x", (), "読めない"),
            ("ノード一覧のシートが無い", book(tmp / "b1" / bh.BOOK, sheet="別の表"), (), "シート「業務フローのノード一覧」が無い"),
            ("処理時間の列が無い（前の版のブック）", book(tmp / "b2" / bh.BOOK, head=["所要" if h == "処理時間（分）" else h for h in HEAD]), (), "列 処理時間（分） が無い"),
            ("処理時間が空の作業がある（計算の結果が保存されていない）", book(tmp / "b3" / bh.BOOK, rows=changed(1, 分=None)), (), "請求書を照合する"),
            ("処理時間が数でない", book(tmp / "b4" / bh.BOOK, rows=changed(1, 分="1時間")), (), "1時間"),
            ("時間がどれも 0", book(tmp / "b5" / bh.BOOK, rows=[r[:10] + (r[10] and 0, r[11]) for r in ROWS]), (), "時間のかかる人の作業"),
            ("境が逆", src, ("--high", "10", "--medium", "30"), "0 ＜ 中 ＜ 高"),
            ("境を片方だけ指定", src, ("--high", "10"), "両方"),
            ("件数込み: 件数の欄が無い", src, ("--count", "月"), "件数の欄が見つからない"),
            ("件数込み: 件数がどれも空", counted(src, {"F01": None, "F02": None}, tmp / "n1"), ("--count", "月"), "どの業務にも入っていない"),
            ("件数込み: 件数が数でない", counted(src, {"F01": "多数", "F02": 3}, tmp / "n2"), ("--count", "年"), "F01（多数）"),
    ]):
        code, log = run(src_, tmp / f"f{i}", *args)
        ok(f"止まる: {name}", code == 1 and log.startswith("FAIL") and word in log and not (tmp / f"f{i}").exists(), log)

    if real:
        code, log = run(real, tmp / "real")
        m = embedded(tmp / "real" / "AI化ヒートマップ.html") if code == 0 else {}
        ws = load_workbook(real, data_only=True)["業務マトリクス"]
        at = next(c.column for c in ws[1] if str(c.value).startswith("処理時間の合計"))
        want = round(sum(r[at - 1].value for r in ws.iter_rows(min_row=2) if isinstance(r[at - 1].value, (int, float))), 1)
        got = round(m.get("total", 0) + m.get("other_minutes", 0), 1)
        ok("実物のブック: 合計（＋対象外の箱の時間）が、業務マトリクスの「処理時間の合計」と同じ", code == 0 and got == want, f"{got} と {want} {log}")
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--book", type=pathlib.Path, help="asis-flow-skill が書き出した業務マトリクス一覧.xlsx（既定の様式のもの）")
    a = ap.parse_args()
    with tempfile.TemporaryDirectory() as d:
        got = tests(pathlib.Path(d), a.book)
    for name, good, why in got:
        print(("ok    " if good else "FAIL  ") + name + ("" if good else f"\n      {why.strip()[:600]}"))
    bad = sum(not g for _n, g, _w in got)
    print(f"\n{len(got)} 件のうち FAIL {bad}")
    sys.exit(bool(bad))


if __name__ == "__main__":
    main()
