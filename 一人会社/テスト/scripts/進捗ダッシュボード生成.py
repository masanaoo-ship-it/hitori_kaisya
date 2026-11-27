#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""進捗管理/案件進捗台帳.xlsx と各部門の受入フォルダを読み、
進捗管理/進捗ダッシュボード.html を作り直す。

使い方:  python3 scripts/進捗ダッシュボード生成.py
必要:    openpyxl（python3 -m pip install --user openpyxl）

台帳は読むだけで、書き換えない。集計は数式の結果ではなく入力値から計算する。
"""
import html
import os
import sys
from datetime import date, datetime, timedelta

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("openpyxl がありません。 python3 -m pip install --user openpyxl を実行してください。")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LEDGER = os.path.join(ROOT, "進捗管理", "案件進捗台帳.xlsx")
OUT = os.path.join(ROOT, "進捗管理", "進捗ダッシュボード.html")
INBOXES = [
    ("伝票の写真", "伝票/未処理"),
    ("営業", "営業/受入/未処理"),
    ("営業（名刺）", "営業/名刺/未整理"),
    ("経理", "経理/受入/未処理"),
    ("経理（領収書）", "経理/領収書/未分類"),
    ("印刷・製本・加工・外注", "印刷/受入/未処理"),
]
STEPS = ["営業", "経理", "印刷", "製本", "加工", "外注"]
CLOSED = {"完了", "失注"}
HEADER_ROW = 4
TODAY = date.today()


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        s = v.strip().replace("/", "-").replace(".", "-")
        for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                pass
    return None


def read_sheet(wb, name, example_col, example_prefix):
    """見出し行(4行目)の名前をキーにした dict のリストを返す。記入例と空行は除く。"""
    if name not in wb.sheetnames:
        return [], "シート「%s」が見つかりません" % name
    ws = wb[name]
    headers = [c.value for c in ws[HEADER_ROW]]
    rows = []
    for r in ws.iter_rows(min_row=HEADER_ROW + 1, values_only=True):
        d = {h: v for h, v in zip(headers, r) if h}
        if all(v in (None, "") for v in d.values()):
            continue
        key = d.get(example_col)
        if isinstance(key, str) and key.startswith(example_prefix):
            continue
        rows.append(d)
    return rows, None


def e(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return to_date(v).isoformat()
    return html.escape(str(v))


def fmt_date(v):
    d = to_date(v)
    if d:
        return d.isoformat()
    return e(v)


STEP_MARK = {"未着手": "○", "進行中": "▶", "確認待ち": "？", "完了": "✓", "対象外": "－"}
STEP_CLASS = {"未着手": "s-todo", "進行中": "s-doing", "確認待ち": "s-wait", "完了": "s-done", "対象外": "s-na"}


def chip(status):
    if status in (None, ""):
        return '<span class="chip s-blank">未入力</span>'
    s = str(status)
    return '<span class="chip %s">%s %s</span>' % (STEP_CLASS.get(s, "s-blank"), STEP_MARK.get(s, ""), html.escape(s))


def due_cell(v, closed=False):
    d = to_date(v)
    if not d:
        return e(v)
    if closed:
        return d.isoformat()
    days = (d - TODAY).days
    if days < 0:
        return '%s <span class="flag over">超過 %d日</span>' % (d.isoformat(), -days)
    if days <= 7:
        return '%s <span class="flag soon">あと%d日</span>' % (d.isoformat(), days)
    return d.isoformat()


def list_inbox():
    result = []
    for label, rel in INBOXES:
        path = os.path.join(ROOT, rel)
        files = []
        if os.path.isdir(path):
            for fn in sorted(os.listdir(path)):
                full = os.path.join(path, fn)
                if fn.startswith(".") or fn == "README.md" or fn.endswith(".メモ.txt") or not os.path.isfile(full):
                    continue
                files.append((fn, date.fromtimestamp(os.path.getmtime(full))))
        result.append((label, rel, files))
    return result


def main():
    if not os.path.exists(LEDGER):
        sys.exit("台帳がありません: " + LEDGER)
    wb = load_workbook(LEDGER, data_only=True, read_only=True)
    warnings = []
    cases, w = read_sheet(wb, "案件一覧", "案件ID", "例-")
    if w:
        warnings.append(w)
    outs, w = read_sheet(wb, "外注管理", "外注ID", "例-")
    if w:
        warnings.append(w)
    files, w = read_sheet(wb, "受入ファイル記録", "ファイル名", "例_")
    if w:
        warnings.append(w)
    inbox = list_inbox()

    open_cases = [c for c in cases if str(c.get("状態") or "") not in CLOSED]
    overdue = [c for c in open_cases if to_date(c.get("期限")) and to_date(c.get("期限")) < TODAY]
    soon = [c for c in open_cases
            if to_date(c.get("希望納期")) and TODAY <= to_date(c.get("希望納期")) <= TODAY + timedelta(days=7)]
    late_delivery = [c for c in open_cases if to_date(c.get("希望納期")) and to_date(c.get("希望納期")) < TODAY]
    out_open = [o for o in outs if str(o.get("状態") or "") in ("発注済み", "納品待ち", "承認待ち", "発注前")]
    out_late = [o for o in outs
                if to_date(o.get("納品予定日")) and to_date(o.get("納品予定日")) < TODAY
                and not o.get("納品確認日") and str(o.get("状態") or "") != "取消"]
    out_unapproved = [o for o in outs if str(o.get("社長承認") or "") == "未承認" and str(o.get("状態") or "") != "取消"]
    need_check = [f for f in files if str(f.get("状態") or "") == "要確認"]
    inbox_count = sum(len(f) for _, _, f in inbox)

    def keyf(c):
        d = to_date(c.get("希望納期"))
        return (d is None, d or date.max)

    open_cases.sort(key=keyf)
    closed_cases = [c for c in cases if str(c.get("状態") or "") in CLOSED]

    p = []
    a = p.append
    a("""<!doctype html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>進捗ダッシュボード</title>
<style>
:root{--bg:#f6f7f9;--card:#fff;--ink:#1a1f29;--sub:#4a5363;--line:#d5dae2;--head:#1f3a5f;
--todo:#eef0f3;--todo-i:#3b4352;--doing:#dbe9ff;--doing-i:#0b3d91;--wait:#fff0c2;--wait-i:#6b4700;
--done:#d9f2e3;--done-i:#0f5132;--na:#fff;--na-i:#5d6676;--over:#b3261e;--soon:#8a5a00}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font-family:"BIZ UDPGothic","BIZ UDGothic","UD デジタル 教科書体 NP-R","Hiragino Sans","Yu Gothic",Meiryo,sans-serif;font-size:17px;line-height:1.6}
main{max-width:1500px;margin:0 auto;padding:24px 16px 56px}
h1{font-size:28px;margin:0 0 4px}
h2{font-size:21px;margin:36px 0 10px;padding-left:10px;border-left:6px solid var(--head)}
.meta{color:var(--sub);margin:0 0 20px}
.tiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px}
.tile{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.tile .n{font-size:34px;font-weight:700;line-height:1.2}
.tile .l{color:var(--sub);font-size:16px}
.tile.alert{border:2px solid var(--over)}
.tile.alert .n::before{content:"！ ";color:var(--over)}
.wrap{overflow-x:auto;background:var(--card);border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%;min-width:900px}
th,td{padding:9px 10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top;font-size:16px}
th{background:var(--head);color:#fff;white-space:nowrap;font-weight:700}
tr:last-child td{border-bottom:none}
td.num{text-align:right;white-space:nowrap}
.chip{display:inline-block;padding:2px 8px;border-radius:6px;border:1px solid transparent;white-space:nowrap;font-size:16px}
.s-todo{background:var(--todo);color:var(--todo-i);border-color:#b7bdc8}
.s-doing{background:var(--doing);color:var(--doing-i);border-color:#7fa6e6;font-weight:700}
.s-wait{background:var(--wait);color:var(--wait-i);border-color:#d1a52c;font-weight:700}
.s-done{background:var(--done);color:var(--done-i);border-color:#7dbf99}
.s-na{background:var(--na);color:var(--na-i);border-color:var(--line)}
.s-blank{background:#fff;color:var(--sub);border:1px dashed #8d95a3}
.flag{display:inline-block;padding:0 6px;border-radius:4px;font-weight:700;white-space:nowrap;font-size:16px}
.flag.over{color:#fff;background:var(--over)}
.flag.soon{color:var(--soon);border:1px solid var(--soon);background:#fff}
.empty{padding:18px;color:var(--sub)}
.warn{background:#fdecea;border:2px solid var(--over);border-radius:10px;padding:12px 16px;margin-bottom:16px}
.legend{color:var(--sub);margin:8px 0 0}
code{background:#eceff3;padding:1px 5px;border-radius:4px;font-size:16px}
</style></head><body><main>
""")
    a("<h1>進捗ダッシュボード</h1>")
    a('<p class="meta">作成日時：%s　／　基準日：%s　／　元データ：<code>進捗管理/案件進捗台帳.xlsx</code></p>'
      % (datetime.now().strftime("%Y-%m-%d %H:%M"), TODAY.isoformat()))
    for w in warnings:
        a('<div class="warn">読み込みの問題：%s</div>' % html.escape(w))

    def tile(n, label, alert=False):
        a('<div class="tile%s"><div class="n">%d</div><div class="l">%s</div></div>'
          % (" alert" if alert and n else "", n, label))

    a('<div class="tiles">')
    tile(len(open_cases), "進行中の案件")
    tile(len(overdue), "対応期限を過ぎた案件", True)
    tile(len(late_delivery), "希望納期を過ぎた案件", True)
    tile(len(soon), "7日以内に希望納期")
    tile(len(out_open), "外注：未納品・手配中")
    tile(len(out_late), "外注：納品予定超過", True)
    tile(len(out_unapproved), "外注：社長承認が未承認", True)
    tile(inbox_count, "未処理の受入ファイル", True)
    tile(len(need_check), "要確認の受入ファイル", True)
    a("</div>")

    # 進行中の案件
    a("<h2>進行中の案件（希望納期の近い順）</h2>")
    if open_cases:
        a('<div class="wrap"><table><thead><tr><th>案件ID</th><th>案件名</th><th>顧客名</th><th>状態</th><th>希望納期</th>')
        for s in STEPS:
            a("<th>%s</th>" % s)
        a("<th>次の対応</th><th>担当</th><th>期限</th><th>未確認事項・リスク</th><th>更新日</th></tr></thead><tbody>")
        for c in open_cases:
            a("<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td>"
              % (e(c.get("案件ID")), e(c.get("案件名")), e(c.get("顧客名")), e(c.get("状態")) or "未入力",
                 due_cell(c.get("希望納期"))))
            for s in STEPS:
                a("<td>%s</td>" % chip(c.get(s)))
            a("<td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
              % (e(c.get("次の対応")), e(c.get("担当")), due_cell(c.get("期限")),
                 e(c.get("未確認事項・リスク")), fmt_date(c.get("更新日"))))
        a("</tbody></table></div>")
        a('<p class="legend">工程の記号：○ 未着手　▶ 進行中　？ 確認待ち　✓ 完了　－ 対象外</p>')
    else:
        a('<div class="wrap"><div class="empty">進行中の案件はまだ登録されていません。受入フォルダにファイルを置いて「受入ファイルを処理して」と依頼してください。</div></div>')

    # 外注
    a("<h2>外注の状況</h2>")
    live_outs = [o for o in outs if str(o.get("状態") or "") not in ("検収済み", "取消")]
    if live_outs:
        a('<div class="wrap"><table><thead><tr><th>外注ID</th><th>案件ID</th><th>外注先</th><th>区分</th><th>依頼内容</th>'
          '<th>数量</th><th>発注日</th><th>納品予定日</th><th>納品確認日</th><th>金額（税抜・円）</th><th>状態</th>'
          '<th>社長承認</th><th>証憑</th><th>備考・リスク</th></tr></thead><tbody>')
        for o in live_outs:
            delivered = bool(o.get("納品確認日"))
            amt = o.get("金額（税抜・円）")
            amt_s = "{:,.0f}".format(amt) if isinstance(amt, (int, float)) else e(amt)
            qty = o.get("数量")
            qty_s = "{:,.0f}".format(qty) if isinstance(qty, (int, float)) else e(qty)
            appr = str(o.get("社長承認") or "")
            appr_html = '<span class="flag over">未承認</span>' if appr == "未承認" else (e(appr) or "未入力")
            a("<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td class='num'>%s</td><td>%s</td><td>%s</td>"
              "<td>%s</td><td class='num'>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
              % (e(o.get("外注ID")), e(o.get("案件ID")), e(o.get("外注先")), e(o.get("区分")), e(o.get("依頼内容")),
                 qty_s, fmt_date(o.get("発注日")), due_cell(o.get("納品予定日"), closed=delivered),
                 fmt_date(o.get("納品確認日")) or "未確認", amt_s, e(o.get("状態")) or "未入力", appr_html,
                 e(o.get("証憑（発注書・納品書・請求書）")), e(o.get("備考・リスク"))))
        a("</tbody></table></div>")
    else:
        a('<div class="wrap"><div class="empty">手配中の外注はありません。</div></div>')

    # 受入フォルダ
    a("<h2>受入フォルダの未処理ファイル</h2>")
    a('<div class="wrap"><table><thead><tr><th>部門</th><th>フォルダ</th><th>件数</th><th>ファイル（置いた日）</th></tr></thead><tbody>')
    for label, rel, fl in inbox:
        names = "<br>".join("%s（%s）" % (html.escape(fn), d.isoformat()) for fn, d in fl) or "なし"
        a("<tr><td>%s</td><td><code>%s</code></td><td class='num'>%d</td><td>%s</td></tr>"
          % (html.escape(label), html.escape(rel), len(fl), names))
    a("</tbody></table></div>")

    if need_check:
        a("<h2>要確認の受入ファイル</h2>")
        a('<div class="wrap"><table><thead><tr><th>受入日</th><th>部門</th><th>ファイル名</th><th>関連する案件ID</th><th>未確認事項</th></tr></thead><tbody>')
        for f in need_check:
            a("<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
              % (fmt_date(f.get("受入日")), e(f.get("部門")), e(f.get("ファイル名")),
                 e(f.get("関連する案件ID")), e(f.get("未確認事項"))))
        a("</tbody></table></div>")

    if closed_cases:
        a("<h2>完了・失注の案件</h2>")
        a('<div class="wrap"><table><thead><tr><th>案件ID</th><th>案件名</th><th>顧客名</th><th>状態</th><th>希望納期</th><th>更新日</th></tr></thead><tbody>')
        for c in closed_cases:
            a("<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
              % (e(c.get("案件ID")), e(c.get("案件名")), e(c.get("顧客名")), e(c.get("状態")),
                 fmt_date(c.get("希望納期")), fmt_date(c.get("更新日"))))
        a("</tbody></table></div>")

    a("</main></body></html>")
    with open(OUT, "w", encoding="utf-8") as f:
        f.write("".join(p))
    print("作成: %s" % OUT)
    print("進行中 %d件 / 期限超過 %d件 / 外注手配中 %d件 / 未処理ファイル %d件"
          % (len(open_cases), len(overdue), len(out_open), inbox_count))


if __name__ == "__main__":
    main()
