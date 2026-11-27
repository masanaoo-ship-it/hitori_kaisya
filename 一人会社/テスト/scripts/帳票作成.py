#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""案件データ（帳票/案件データ/<案件ID>.json）から見積書・納品書・請求書を作る。

使い方:
  python3 scripts/帳票作成.py 確認 <案件ID>            金額と不足項目を表示するだけ
  python3 scripts/帳票作成.py 見積 <案件ID>            見積書を作る（作り直すたびに版が上がる）
  python3 scripts/帳票作成.py 追加 <案件ID> --内容 "..." --数量 1 --単位 式 --単価 3000 --理由 "..." [--承認済み]
                                                       作業中に発生した追加費用を記録する
  python3 scripts/帳票作成.py 承認 <案件ID> <追加番号>   追加費用を承認済みにする
  python3 scripts/帳票作成.py 納品 <案件ID>            納品書を作る
  python3 scripts/帳票作成.py 請求 <案件ID>            請求書を作り、売掛台帳に「都度請求」で記録する
  python3 scripts/帳票作成.py 売掛 <案件ID>            請求書は作らず、売掛台帳に記録する（月締めでまとめて請求）
  python3 scripts/帳票作成.py 締め請求 <顧客名> <YYYY-MM>  その月までの売掛をまとめた請求書を作る

金額はすべて円。明細・追加費用は税抜で持ち、消費税は帳票ごとに合計へ一度だけ掛ける。
見積りは積み上げ式が基本：案件データの「積み上げ」（製作・CTP・紙・刷版・印刷・製本・外注・加工・宅配など）の合計に
「営業費」を足した額が売価。「売価」を直接入れた場合は営業費を逆算する。帳票には既定で1行（一式）だけを載せ、内訳は出さない。
「原価」（外注先・紙店などへの支払額）を入れると利益を計算する（社内用）。定型品は従来どおり「明細」に品目単価で書ける。
単価が空の行、営業費が未定の案件、「要確認」が残る案件、未承認の追加費用がある場合は、該当の帳票を作らずに理由を表示する。
"""
import argparse
import json
import math
import os
import re
import sys
from datetime import date, datetime, timedelta

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except ImportError:
    sys.exit("openpyxl がありません。 python3 -m pip install --user openpyxl を実行してください。")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR = os.path.join(ROOT, "帳票")
DATA = os.path.join(DIR, "案件データ")
COMPANY = os.path.join(DIR, "会社情報.json")
URIKAKE = os.path.join(ROOT, "経理", "売掛台帳.xlsx")
CUSTOMERS = os.path.join(DIR, "顧客台帳.xlsx")
UK_HEAD = ["計上日", "案件ID", "顧客名", "件名", "当初金額（税抜）", "追加費用（税抜）", "消費税", "税込合計",
           "区分", "請求書番号", "請求日", "支払期限", "入金日", "状態", "備考", "原価（税抜）", "利益（税抜）"]
UK_ROW = 4
TODAY = date.today()


# ---------- 読み書き ----------
def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def save_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")
    os.replace(tmp, path)


def case_path(cid):
    return os.path.join(DATA, cid + ".json")


def load_case(cid):
    p = case_path(cid)
    if not os.path.exists(p):
        sys.exit("案件データがありません: " + p)
    c = load_json(p)
    c.setdefault("明細", [])
    c.setdefault("追加費用", [])
    c.setdefault("要確認", [])
    return c


def company():
    c = load_json(COMPANY) if os.path.exists(COMPANY) else {}
    c.setdefault("消費税率", 0.10)
    c.setdefault("消費税の端数", "切り捨て")
    c.setdefault("見積有効日数", 30)
    c.setdefault("フォント", "BIZ UDPGothic")
    c.setdefault("文字サイズ", 12)
    return c


# ---------- 金額 ----------
def num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def line_amount(item):
    if not (num(item.get("数量")) and num(item.get("単価"))):
        return None
    return int(round(item["数量"] * item["単価"]))


def tax_of(subtotal, co):
    raw = subtotal * co["消費税率"]
    mode = co["消費税の端数"]
    if mode == "切り上げ":
        return int(math.ceil(raw - 1e-9))
    if mode == "四捨五入":
        return int(math.floor(raw + 0.5))
    return int(math.floor(raw + 1e-9))


def is_approved(x):
    return x.get("承認") == "承認済み"


# ---------- 積み上げ式（原価項目ごとの金額＋営業費＝売価） ----------
KOUMOKU = ["製作", "スキャナー", "色校", "CTP", "紙", "刷版", "印刷", "オンデマンド", "製本", "製本外注",
           "印刷外注", "加工PP", "加工", "宅配", "その他"]


def is_buildup(case):
    return bool(case.get("積み上げ"))


def buildup_sub(case):
    return sum(line_amount(i) or 0 for i in case.get("積み上げ") or [])


def sales_fee(case, co):
    """営業費。売価が決まっていれば 売価－積み上げ小計（マイナスにもなる）。
    無ければ案件の営業費、それも無ければ会社情報の営業費率から計算する。どれも無ければ None。"""
    sub = buildup_sub(case)
    if num(case.get("売価")):
        return int(round(case["売価"])) - sub
    if num(case.get("営業費")):
        return int(round(case["営業費"]))
    if num(co.get("営業費率")):
        return int(round(sub * co["営業費率"]))
    return None


def base_amount(case, co):
    if is_buildup(case):
        return buildup_sub(case) + (sales_fee(case, co) or 0)
    return sum(line_amount(i) or 0 for i in case["明細"])


def cost_total(case):
    return sum(int(round(x["金額"])) for x in case.get("原価") or [] if num(x.get("金額")))


def totals(case, co):
    base = base_amount(case, co)
    extra_ok = sum(line_amount(i) or 0 for i in case["追加費用"] if is_approved(i))
    extra_ng = sum(line_amount(i) or 0 for i in case["追加費用"] if not is_approved(i))
    sub = base + extra_ok
    tax = tax_of(sub, co)
    cost = cost_total(case)
    return {"当初": base, "追加承認済み": extra_ok, "追加未承認": extra_ng, "税抜計": sub, "消費税": tax, "税込計": sub + tax,
            "原価": cost, "利益": sub - cost if case.get("原価") else None}


def problems(case, need_extra_approved=False):
    out = []
    if not (case.get("顧客") or {}).get("名称"):
        out.append("顧客名が空です")
    if not case.get("件名"):
        out.append("件名が空です")
    if is_buildup(case):
        for n, i in enumerate(case["積み上げ"], 1):
            label = "%s %s" % (i.get("項目") or "", i.get("内容") or "")
            if not i.get("項目"):
                out.append("積み上げ%d：項目が空です" % n)
            if not num(i.get("数量")):
                out.append("積み上げ%d（%s）：数量が空です" % (n, label))
            if not num(i.get("単価")):
                out.append("積み上げ%d（%s）：単価が空です（単価表に該当なし）" % (n, label))
        if sales_fee(case, company()) is None:
            out.append("営業費が決まっていません（案件データの「営業費」か「売価」を入れてください）")
        elif base_amount(case, company()) <= 0:
            out.append("売価が0円以下です")
    elif not case["明細"]:
        out.append("明細も積み上げも1行もありません")
    for n, i in enumerate(case["明細"], 1):
        if not i.get("品名"):
            out.append("明細%d：品名が空です" % n)
        if not num(i.get("数量")):
            out.append("明細%d（%s）：数量が空です" % (n, i.get("品名") or ""))
        if not num(i.get("単価")):
            out.append("明細%d（%s）：単価が空です（単価表に該当なし）" % (n, i.get("品名") or ""))
    for q in case["要確認"]:
        out.append("要確認：" + str(q))
    for n, i in enumerate(case["追加費用"], 1):
        if line_amount(i) is None:
            out.append("追加費用%d（%s）：数量または単価が空です" % (n, i.get("内容") or ""))
        elif need_extra_approved and not is_approved(i):
            out.append("追加費用%d（%s %s円）：未承認です。承認するか取り消してから請求してください"
                       % (n, i.get("内容") or "", "{:,}".format(line_amount(i))))
    return out


def stop_if(probs, what):
    if probs:
        print("%sを作成できません。次を解消してください。" % what)
        for p in probs:
            print("  - " + p)
        sys.exit(2)


def yen(n):
    return "{:,}円".format(n)


def jdate(d):
    if isinstance(d, str):
        try:
            d = datetime.strptime(d, "%Y-%m-%d").date()
        except ValueError:
            return d
    return "%d年%d月%d日" % (d.year, d.month, d.day)


# ---------- 帳票の描画 ----------
class Sheet(object):
    """freee の帳票書式に合わせた A4縦の帳票。
    上段：宛名（左）と日付・番号（右）、自社情報（右）。中段：小計｜消費税｜合計の枠。
    明細：摘要｜数量｜単価｜明細金額。下段：備考の枠。
    列は A〜C（摘要を結合）、D（数量）、E（単価）、F（明細金額）。"""

    MIN_ROWS = 10

    def __init__(self, title, co):
        self.co = co
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = title
        self.f = co["フォント"]
        self.sz = co["文字サイズ"]
        self.r = 1
        for col, w in zip("ABCDEF", (15, 15, 26, 12, 14, 18)):
            self.ws.column_dimensions[col].width = w
        ws = self.ws
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "portrait"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.6
        ws.print_options.horizontalCentered = True
        ws.sheet_view.showGridLines = False
        ws.sheet_format.defaultRowHeight = 20
        ws.sheet_format.customHeight = True
        thin = Side(style="thin", color="000000")
        self.box = Border(left=thin, right=thin, top=thin, bottom=thin)

    def font(self, size=None, bold=False):
        return Font(name=self.f, size=size or self.sz, bold=bold)

    def put(self, col, text, size=None, bold=False, align="left", merge_to=None, row=None, wrap=False,
            valign="center", border=False):
        row = row or self.r
        c = self.ws["%s%d" % (col, row)]
        c.value = text
        c.font = self.font(size, bold)
        c.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
        last = merge_to or col
        if merge_to:
            self.ws.merge_cells("%s%d:%s%d" % (col, row, merge_to, row))
        if border:
            for k in range(ord(col), ord(last) + 1):
                self.ws["%s%d" % (chr(k), row)].border = self.box
        return c

    def header(self, doc_name, case, meta, greeting):
        """meta: [(ラベル, 値)] を右上に並べる（例：見積日、見積書番号、有効期限）。"""
        co = self.co
        self.put("A", doc_name, size=18, align="center", merge_to="F")
        self.ws.row_dimensions[self.r].height = 36
        self.r += 2
        top = self.r
        cust = case.get("顧客") or {}
        self.put("A", "%s %s" % (cust.get("名称") or "", cust.get("敬称") or "御中"), size=15, merge_to="C", row=top)
        self.ws.row_dimensions[top].height = 26
        left = []
        if cust.get("担当者"):
            left.append("%s 様" % cust["担当者"])
        if cust.get("住所"):
            left.append(cust["住所"])
        if case.get("件名"):
            left.append("件名：%s" % case["件名"])
        for i, t in enumerate(left, 1):
            self.put("A", t, merge_to="C", row=top + i, wrap=True)
        rr = top
        for label, value in meta:
            self.put("D", label, row=rr)
            self.put("E", value, align="right", merge_to="F", row=rr)
            rr += 1
        rr += 2
        if co.get("会社名"):
            self.put("D", co["会社名"], size=14, merge_to="F", row=rr)
            self.ws.row_dimensions[rr].height = 24
            rr += 2
        for key, label in (("登録番号", "登録番号："), ("郵便番号", "〒"), ("住所", "住所："), ("電話", "TEL："),
                           ("FAX", "FAX："), ("メール", "Mail："), ("担当者", "担当：")):
            if co.get(key):
                self.put("D", label + str(co[key]), merge_to="F", row=rr)
                rr += 1
        self.put("A", greeting, merge_to="C", row=rr - 1)
        self.r = rr + 1

    def summary(self, total_label, subtotal, tax, total):
        """小計｜消費税｜合計 の枠（左側）。"""
        for col, t in zip("ABC", ("小計", "消費税", total_label)):
            self.put(col, t, align="center", border=True)
        self.r += 1
        self.put("A", subtotal, align="right", border=True).number_format = '#,##0"円"'
        self.put("B", tax, align="right", border=True).number_format = '#,##0"円"'
        self.put("C", total, size=17, bold=True, align="right", border=True).number_format = '#,##0"円"'
        self.ws.row_dimensions[self.r].height = 30
        self.r += 2

    def paybox(self, due, bank):
        """入金期日｜振込先 の枠（請求書）。"""
        self.put("A", "入金期日", align="center", border=True)
        self.put("B", "振込先", align="center", merge_to="C", border=True)
        self.r += 1
        self.put("A", due, align="center", border=True)
        self.put("B", bank, merge_to="C", wrap=True, border=True)
        lines = max(1, len(str(bank or "").split("\n")))
        self.ws.row_dimensions[self.r].height = max(24, 19 * lines)
        self.r += 2

    def table(self, rows):
        """rows: [(摘要, 数量, 単位, 単価, 区切り見出しか)]。
        金額は数式ではなく計算済みの値で書く（Excel以外のプレビューや印刷でも正しい金額が出るようにするため）。"""
        self.put("A", "摘要", align="center", merge_to="C", border=True)
        self.put("D", "数量", align="center", border=True)
        self.put("E", "単価", align="center", border=True)
        self.put("F", "明細金額", align="center", border=True)
        self.ws.row_dimensions[self.r].height = 24
        self.r += 1
        n = 0
        for name, qty, unit, price, is_section in rows:
            if is_section:
                self.put("A", name, bold=True, merge_to="F", border=True)
                self.ws.row_dimensions[self.r].height = 24
                self.r += 1
                continue
            n += 1
            self.put("A", name, merge_to="C", wrap=True, border=True)
            q = self.put("D", qty, align="right", border=True)
            q.number_format = '#,##0.## "%s"' % unit if unit else "#,##0.##"
            self.put("E", price, align="right", border=True).number_format = "#,##0.##"
            self.put("F", int(round(qty * price)), align="right", border=True).number_format = "#,##0"
            lines = sum(max(1, int(math.ceil(len(x) / 26.0))) for x in str(name).split("\n"))
            self.ws.row_dimensions[self.r].height = max(24, 19 * lines)
            self.r += 1
        for _ in range(max(0, self.MIN_ROWS - n)):
            self.put("A", None, merge_to="C", border=True)
            for col in "DEF":
                self.put(col, None, border=True)
            self.ws.row_dimensions[self.r].height = 24
            self.r += 1
        self.r += 1

    def lines(self, pairs):
        """「納品期限　…」のようなラベル付きの行。"""
        for label, value in pairs:
            self.put("A", label)
            self.put("B", value, merge_to="F")
            self.r += 1
        if pairs:
            self.r += 1

    def remarks(self, texts):
        """備考の枠。"""
        body = "\n".join(texts)
        n = sum(max(1, int(math.ceil(len(x) / 44.0))) for x in body.split("\n")) if body else 0
        rows = max(4, n + 1)
        first = self.r
        self.ws.merge_cells("A%d:F%d" % (first, first + rows - 1))
        c = self.ws["A%d" % first]
        c.value = "備考" + ("\n" + body if body else "")
        c.font = self.font()
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        for rr in range(first, first + rows):
            self.ws.row_dimensions[rr].height = 20
            for col in "ABCDEF":
                self.ws["%s%d" % (col, rr)].border = Border(
                    left=self.box.left if col == "A" else None, right=self.box.right if col == "F" else None,
                    top=self.box.top if rr == first else None, bottom=self.box.bottom if rr == first + rows - 1 else None)
        self.r = first + rows + 1

    def save(self, folder, filename):
        d = os.path.join(DIR, folder)
        os.makedirs(d, exist_ok=True)
        path = os.path.join(d, filename)
        self.ws.print_area = "A1:F%d" % max(self.r, 1)
        self.wb.save(path)
        return path


def rows_total(rows, co):
    sub = sum(int(round(q * p)) for _, q, _, p, sec in rows if not sec)
    tax = tax_of(sub, co)
    return sub, tax, sub + tax


def bank_text(co):
    return co.get("振込先") or "（帳票/会社情報.json の「振込先」が未記入です）"


def item_name(i, key="品名"):
    name = i.get(key) or ""
    if i.get("仕様"):
        name += "\n" + i["仕様"]
    return name


def spec_line(case):
    parts = []
    if case.get("サイズ"):
        parts.append("サイズ %s" % case["サイズ"])
    if case.get("数量") not in (None, ""):
        q = case["数量"]
        parts.append("数量 %s%s" % ("{:,}".format(q) if num(q) else q, case.get("単位") or ""))
    if case.get("色数"):
        parts.append("色数 %s" % case["色数"])
    if case.get("仕様"):
        parts.append(case["仕様"])
    return "／".join(parts)


def base_rows(case, co=None):
    """顧客向けの明細行。積み上げ式は既定で1行（一式）にまとめ、内訳は見せない。
    案件データの「見積表示」が「内訳」のときだけ項目ごとの行にする。"""
    if not is_buildup(case):
        return [(item_name(i), i.get("数量"), i.get("単位") or "", i.get("単価"), False) for i in case["明細"]]
    co = co or company()
    if case.get("見積表示") == "内訳":
        rows = []
        for i in case["積み上げ"]:
            label = i.get("項目") or ""
            if i.get("内容"):
                label += "\n" + i["内容"]
            rows.append((label, i.get("数量"), i.get("単位") or "", i.get("単価"), False))
        fee = sales_fee(case, co) or 0
        if fee:
            rows.append(("営業費" if fee > 0 else "お値引き", 1, "式", fee, False))
        return rows
    name = case.get("品名") or case.get("件名") or ""
    spec = spec_line(case)
    if spec:
        name += "\n" + spec
    return [(name, 1, "式", base_amount(case, co), False)]


def extra_rows(case):
    rows = []
    ok = [i for i in case["追加費用"] if is_approved(i)]
    if ok:
        rows.append(("追加費用（作業中に発生した分）", None, None, None, True))
        for i in ok:
            label = i.get("内容") or ""
            sub = "、".join(x for x in (i.get("発生日"), i.get("理由")) if x)
            if sub:
                label += "\n（%s）" % sub
            rows.append((label, i.get("数量"), i.get("単位") or "", i.get("単価"), False))
    return rows


def extra_note_lines(case, co):
    """見積書の備考欄に載せる追加費用の一覧。"""
    if not case["追加費用"]:
        return []
    t = totals(case, co)
    out = ["【追加費用】お見積り後、作業中に次の費用が発生しました（税抜）。"]
    for n, i in enumerate(case["追加費用"], 1):
        amt = line_amount(i)
        out.append("%d. %s　%s　%s（%s）%s" % (
            n, i.get("発生日") or "", i.get("内容") or "", yen(amt) if amt is not None else "金額未定",
            i.get("理由") or "理由未記入", "" if is_approved(i) else "　※未承認・参考"))
    grand = t["税抜計"]
    out.append("当初お見積り %s ＋ 追加費用 %s ＝ %s（税抜）／ 消費税 %s ／ ご請求予定額 %s（税込）"
               % (yen(t["当初"]), yen(t["追加承認済み"]), yen(grand), yen(t["消費税"]), yen(t["税込計"])))
    if t["追加未承認"]:
        out.append("※未承認の追加費用 %s（税抜）は上記のご請求予定額に含めていません。" % yen(t["追加未承認"]))
    return out


# ---------- コマンド ----------
def cmd_check(case, co):
    t = totals(case, co)
    print("案件ID: %s ／ %s ／ %s" % (case.get("案件ID"), (case.get("顧客") or {}).get("名称"), case.get("件名")))
    if is_buildup(case):
        print("  %s ／ %s" % (case.get("品名") or case.get("件名"), spec_line(case)))
        for n, i in enumerate(case["積み上げ"], 1):
            a = line_amount(i)
            print("  積み上げ%d %-8s %s  %s%s × %s = %s%s" % (
                n, i.get("項目"), i.get("内容") or "", i.get("数量"), i.get("単位") or "", i.get("単価"),
                yen(a) if a is not None else "未定", "  [%s]" % i["単価表コード"] if i.get("単価表コード") else ""))
        fee = sales_fee(case, co)
        print("  積み上げ小計 %s ／ 営業費 %s%s ／ 売価 %s" % (
            yen(buildup_sub(case)), yen(fee) if fee is not None else "未定",
            "（売価から逆算）" if num(case.get("売価")) else "", yen(base_amount(case, co))))
    for n, i in enumerate(case["明細"], 1):
        a = line_amount(i)
        print("  明細%d %s  %s%s × %s = %s" % (n, i.get("品名"), i.get("数量"), i.get("単位") or "", i.get("単価"),
                                              yen(a) if a is not None else "未定"))
    for x in case.get("原価") or []:
        print("  原価 %-8s %s  %s" % (x.get("区分"), x.get("取引先") or "", yen(int(x["金額"])) if num(x.get("金額")) else "未定"))
    for n, i in enumerate(case["追加費用"], 1):
        a = line_amount(i)
        print("  追加%d %s  %s  [%s]" % (n, i.get("内容"), yen(a) if a is not None else "未定", i.get("承認") or "未承認"))
    print("  当初 %s ／ 追加（承認済み） %s ／ 追加（未承認） %s" % (yen(t["当初"]), yen(t["追加承認済み"]), yen(t["追加未承認"])))
    print("  税抜計 %s ／ 消費税 %s ／ 税込計 %s" % (yen(t["税抜計"]), yen(t["消費税"]), yen(t["税込計"])))
    if t["利益"] is not None:
        print("  原価計 %s ／ 利益 %s（社内用。帳票には出ません）" % (yen(t["原価"]), yen(t["利益"])))
    p = problems(case, need_extra_approved=True)
    print("  不足・要確認: " + ("なし" if not p else ""))
    for x in p:
        print("    - " + x)


def cmd_estimate(case, co, path):
    stop_if(problems(case), "見積書")
    cid = case["案件ID"]
    est = case.setdefault("見積", {})
    ver = int(est.get("版") or 0) + 1
    number = "Q-%s-%02d" % (cid, ver)
    valid = TODAY + timedelta(days=int(co["見積有効日数"]))
    rows = base_rows(case, co)
    sub, tax, total = rows_total(rows, co)
    s = Sheet("見積書", co)
    s.header("見積書", case, [("見積日", TODAY.isoformat()), ("見積書番号", number), ("有効期限", valid.isoformat())],
             "下記の通り御見積もり申し上げます。")
    s.summary("見積金額", sub, tax, total)
    s.table(rows)
    s.lines([("納品期限", case.get("納期") or ""), ("納品場所", case.get("納品場所") or "")])
    remarks = [x for x in (case.get("備考") or "").split("\n") if x]
    if co.get("支払条件"):
        remarks.append("お支払条件：%s" % co["支払条件"])
    remarks += extra_note_lines(case, co)
    if ver > 1:
        remarks.append("本書は第%d版です。以前の版は本書に置き換えます。" % ver)
    s.remarks(remarks)
    out = s.save("見積書", "見積書_%s_v%02d.xlsx" % (cid, ver))
    t = totals(case, co)
    est.update({"番号": number, "版": ver, "発行日": TODAY.isoformat(), "有効期限": valid.isoformat(),
                "当初金額（税抜）": t["当初"], "ファイル": os.path.relpath(out, ROOT)})
    save_json(path, case)
    print("作成: %s" % os.path.relpath(out, ROOT))
    print("当初見積 %s（税抜）／ 税込 %s" % (yen(sub), yen(total)))
    if case["追加費用"]:
        print("備考欄に追加費用 %d件を記載しました（承認済み %s ／ 未承認 %s・税抜）"
              % (len(case["追加費用"]), yen(t["追加承認済み"]), yen(t["追加未承認"])))


def cmd_add(case, args, path):
    if args.数量 is None or args.単価 is None or not args.内容:
        sys.exit("--内容 --数量 --単価 は必須です")
    item = {"発生日": args.発生日 or TODAY.isoformat(), "内容": args.内容, "数量": args.数量,
            "単位": args.単位 or "式", "単価": args.単価, "理由": args.理由 or "",
            "承認": "承認済み" if args.承認済み else "未承認", "記録日": TODAY.isoformat()}
    if args.承認済み:
        item["承認日"] = TODAY.isoformat()
    case["追加費用"].append(item)
    save_json(path, case)
    print("追加費用%d を記録しました: %s %s（税抜）[%s]"
          % (len(case["追加費用"]), item["内容"], yen(line_amount(item)), item["承認"]))
    print("見積書の備考欄へ反映するには: python3 scripts/帳票作成.py 見積 %s" % case["案件ID"])


def cmd_approve(case, args, path):
    n = args.番号
    if not (1 <= n <= len(case["追加費用"])):
        sys.exit("追加費用の番号が範囲外です（1〜%d）" % len(case["追加費用"]))
    case["追加費用"][n - 1]["承認"] = "承認済み"
    case["追加費用"][n - 1]["承認日"] = TODAY.isoformat()
    save_json(path, case)
    print("追加費用%d を承認済みにしました" % n)


def cmd_delivery(case, co, path):
    stop_if(problems(case, need_extra_approved=True), "納品書")
    cid = case["案件ID"]
    number = "D-%s" % cid
    rows = base_rows(case, co) + extra_rows(case)
    sub, tax, total = rows_total(rows, co)
    s = Sheet("納品書", co)
    meta = [("納品日", TODAY.isoformat()), ("納品書番号", number)]
    if co.get("登録番号"):
        meta.append(("登録番号", co["登録番号"]))
    s.header("納品書", case, meta, "下記の通り納品致します。")
    s.summary("合計金額", sub, tax, total)
    s.table(rows)
    notes = [x for x in (case.get("備考") or "").split("\n") if x]
    if case.get("納品場所"):
        notes.append("納品場所：%s" % case["納品場所"])
    s.remarks(notes)
    out = s.save("納品書", "納品書_%s.xlsx" % cid)
    case["納品"] = {"番号": number, "日付": TODAY.isoformat(), "ファイル": os.path.relpath(out, ROOT)}
    save_json(path, case)
    print("作成: %s" % os.path.relpath(out, ROOT))


def due_date(args_due):
    if args_due:
        return args_due
    # 既定：翌月末
    y, m = TODAY.year, TODAY.month + 2
    if m > 12:
        y, m = y + 1, m - 12
    return (date(y, m, 1) - timedelta(days=1)).isoformat()


def invoice_sheet(co, case, number, due, rows, remarks):
    sub, tax, total = rows_total(rows, co)
    s = Sheet("請求書", co)
    meta = [("請求日", TODAY.isoformat()), ("請求書番号", number)]
    if co.get("登録番号"):
        meta.append(("登録番号", co["登録番号"]))
    s.header("請求書", case, meta, "下記の通りご請求申し上げます。")
    s.summary("請求金額", sub, tax, total)
    s.paybox(due, bank_text(co))
    s.table(rows)
    s.remarks(remarks)
    return s, (sub, tax, total)


def cmd_invoice(case, co, path, args):
    stop_if(problems(case, need_extra_approved=True), "請求書")
    cid = case["案件ID"]
    number = "I-%s" % cid
    due = due_date(args.支払期限)
    remarks = [x for x in (case.get("備考") or "").split("\n") if x]
    est = case.get("見積") or {}
    if est.get("番号"):
        remarks.append("見積番号：%s" % est["番号"])
    s, _ = invoice_sheet(co, case, number, due, base_rows(case, co) + extra_rows(case), remarks)
    out = s.save("請求書", "請求書_%s.xlsx" % cid)
    t = totals(case, co)
    case["請求"] = {"区分": "都度請求", "番号": number, "日付": TODAY.isoformat(), "支払期限": due,
                  "税込合計": t["税込計"], "ファイル": os.path.relpath(out, ROOT)}
    save_json(path, case)
    print("作成: %s" % os.path.relpath(out, ROOT))
    print("ご請求 %s（税抜 %s うち追加費用 %s ／ 消費税 %s）" % (yen(t["税込計"]), yen(t["税抜計"]), yen(t["追加承認済み"]), yen(t["消費税"])))
    if not co.get("振込先"):
        print("！振込先が未記入です。帳票/会社情報.json に記入してから作り直してください。")
    record_urikake(case, t, "都度請求", number, TODAY.isoformat(), due, "請求済み")


def cmd_urikake(case, co, path):
    stop_if(problems(case, need_extra_approved=True), "売掛の記録")
    t = totals(case, co)
    case["請求"] = {"区分": "売掛", "計上日": TODAY.isoformat(), "税込合計": t["税込計"]}
    save_json(path, case)
    print("売掛 %s（税抜 %s うち追加費用 %s ／ 消費税 %s）" % (yen(t["税込計"]), yen(t["税抜計"]), yen(t["追加承認済み"]), yen(t["消費税"])))
    record_urikake(case, t, "売掛", "", "", "", "未請求")


# ---------- 売掛台帳 ----------
def open_urikake():
    if os.path.exists(URIKAKE):
        return load_workbook(URIKAKE)
    wb = Workbook()
    ws = wb.active
    ws.title = "売掛台帳"
    ws["A1"] = "売掛台帳"
    ws["A1"].font = Font(name="Arial", size=18, bold=True)
    ws["A2"] = ("scripts/帳票作成.py が案件ごとに1行記録します。金額は円。入金を確認したら「入金日」を入れ、状態を「入金済み」にしてください。"
                "区分が「売掛」の行は、月締めの請求書（締め請求）を作ると請求書番号が入ります。")
    ws["A2"].font = Font(name="Arial", size=11)
    widths = [12, 14, 24, 30, 16, 16, 12, 14, 10, 18, 12, 12, 12, 10, 30, 14, 14]
    for i, (h, w) in enumerate(zip(UK_HEAD, widths), 1):
        c = ws.cell(row=UK_ROW, column=i, value=h)
        c.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3A5F")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "C5"
    return wb


def record_urikake(case, t, kind, inv_no, inv_date, due, state):
    cid = case["案件ID"]
    if cid.startswith("例-"):
        print("（記入例の案件のため、売掛台帳には記録しません）")
        return
    try:
        wb = open_urikake()
        ws = wb["売掛台帳"]
        row = None
        for r in range(UK_ROW + 1, ws.max_row + 1):
            if ws.cell(row=r, column=2).value == cid:
                row = r
                break
        if row is None:
            row = max(ws.max_row + 1, UK_ROW + 1)
        old_paid = ws.cell(row=row, column=13).value
        vals = [ws.cell(row=row, column=1).value or TODAY.isoformat(), cid, (case.get("顧客") or {}).get("名称"),
                case.get("件名"), t["当初"], t["追加承認済み"], t["消費税"], t["税込計"], kind, inv_no, inv_date, due,
                old_paid, "入金済み" if old_paid else state, ws.cell(row=row, column=15).value,
                t["原価"] if t["利益"] is not None else None, t["利益"]]
        for i, v in enumerate(vals, 1):
            c = ws.cell(row=row, column=i, value=v)
            c.font = Font(name="Arial", size=11)
            if i in (5, 6, 7, 8, 16, 17):
                c.number_format = "#,##0"
        wb.save(URIKAKE)
        print("売掛台帳に記録: %s（%s・%s）" % (os.path.relpath(URIKAKE, ROOT), kind, state))
    except PermissionError:
        print("！売掛台帳に書き込めませんでした（Excelで開いていませんか）。閉じてからもう一度実行してください。")
        sys.exit(3)


def clean_name(v):
    return re.sub(r"[\x00-\x1f\s　]+", "", str(v or ""))


def customer_info(name):
    """帳票/顧客台帳.xlsx から顧客の行を返す（無ければ空の dict）。"""
    if not os.path.exists(CUSTOMERS):
        return {}
    ws = load_workbook(CUSTOMERS, data_only=True)["顧客台帳"]
    head = [c.value for c in ws[4]]
    for r in ws.iter_rows(min_row=5, values_only=True):
        d = dict(zip(head, r))
        if d.get("社名") and clean_name(d["社名"]) == clean_name(name):
            return d
    return {}


def closing_date(y, m, day):
    month_end = date(y + (m == 12), (m % 12) + 1, 1) - timedelta(days=1)
    try:
        day = int(day)
    except (TypeError, ValueError):
        return month_end
    return month_end if day >= month_end.day else date(y, m, day)


def cmd_closing(co, customer, month):
    try:
        y, m = [int(x) for x in month.split("-")]
        date(y, m, 1)
    except Exception:
        sys.exit("月は YYYY-MM の形式で指定してください（例：2026-11）")
    info = customer_info(customer)
    end = closing_date(y, m, info.get("締日"))
    if not info:
        print("（顧客台帳に「%s」が無いため、月末締めとして扱います）" % customer)
    if not os.path.exists(URIKAKE):
        sys.exit("売掛台帳がまだありません")
    wb = load_workbook(URIKAKE)
    ws = wb["売掛台帳"]
    picked = []
    for r in range(UK_ROW + 1, ws.max_row + 1):
        v = [ws.cell(row=r, column=i).value for i in range(1, 16)]
        if clean_name(v[2]) == clean_name(customer) and v[8] == "売掛" and not v[9] and str(v[0] or "")[:10] <= end.isoformat():
            picked.append((r, v))
    if not picked:
        sys.exit("%s の %s 締めまでの未請求の売掛はありません" % (customer, end.isoformat()))
    safe = re.sub(r'[\\/:*?"<>|]', "_", customer)
    seq = 1
    while os.path.exists(os.path.join(DIR, "請求書", "請求書_締め_%s_%s_%02d.xlsx" % (month, safe, seq))):
        seq += 1
    number = "I-%s-S%s-%02d" % (month.replace("-", ""), str(info.get("社番") or ""), seq)
    due = due_date(None)
    case = {"案件ID": "%s 締め" % month, "顧客": {"名称": customer, "敬称": info.get("敬称") or "御中"},
            "件名": "%d年%d月%d日締め分" % (end.year, end.month, end.day)}
    rows = []
    for _, v in picked:
        label = "%s\n（案件ID %s／%s）" % (v[3] or "", v[1], str(v[0])[:10])
        if v[5]:
            label += "　当初 %s ＋ 追加費用 %s" % (yen(v[4]), yen(v[5]))
        rows.append((label, 1, "式", (v[4] or 0) + (v[5] or 0), False))
    s, (sub, tax, total) = invoice_sheet(co, case, number, due, rows,
                                         ["消費税は本請求書の税抜合計に対して計算しています。"])
    out = s.save("請求書", "請求書_締め_%s_%s_%02d.xlsx" % (month, safe, seq))
    for r, _ in picked:
        ws.cell(row=r, column=10, value=number)
        ws.cell(row=r, column=11, value=TODAY.isoformat())
        ws.cell(row=r, column=12, value=due)
        if not ws.cell(row=r, column=13).value:
            ws.cell(row=r, column=14, value="請求済み")
    wb.save(URIKAKE)
    print("作成: %s" % os.path.relpath(out, ROOT))
    print("%s 締め・%d件をまとめて請求：税抜 %s ／ 消費税 %s ／ 税込 %s" % (end.isoformat(), len(picked), yen(sub), yen(tax), yen(total)))


def main():
    ap = argparse.ArgumentParser(description="見積書・納品書・請求書を作る")
    ap.add_argument("命令", choices=["確認", "見積", "追加", "承認", "納品", "請求", "売掛", "締め請求"])
    ap.add_argument("対象", help="案件ID（締め請求のときは顧客名）")
    ap.add_argument("番号", nargs="?", help="承認：追加費用の番号 ／ 締め請求：YYYY-MM")
    ap.add_argument("--内容")
    ap.add_argument("--数量", type=float)
    ap.add_argument("--単位")
    ap.add_argument("--単価", type=float)
    ap.add_argument("--理由")
    ap.add_argument("--発生日")
    ap.add_argument("--承認済み", action="store_true")
    ap.add_argument("--支払期限", help="YYYY-MM-DD（省略時は翌月末）")
    a = ap.parse_args()
    co = company()
    if a.命令 == "締め請求":
        if not a.番号:
            sys.exit("締め請求 <顧客名> <YYYY-MM> の形式で指定してください")
        return cmd_closing(co, a.対象, a.番号)
    path = case_path(a.対象)
    case = load_case(a.対象)
    case.setdefault("案件ID", a.対象)
    for k in ("数量", "単価"):
        v = getattr(a, k)
        if v is not None and v == int(v):
            setattr(a, k, int(v))
    if a.命令 == "確認":
        cmd_check(case, co)
    elif a.命令 == "見積":
        cmd_estimate(case, co, path)
    elif a.命令 == "追加":
        cmd_add(case, a, path)
    elif a.命令 == "承認":
        if not a.番号 or not a.番号.isdigit():
            sys.exit("承認 <案件ID> <追加費用の番号> の形式で指定してください")
        a.番号 = int(a.番号)
        cmd_approve(case, a, path)
    elif a.命令 == "納品":
        cmd_delivery(case, co, path)
    elif a.命令 == "請求":
        cmd_invoice(case, co, path, a)
    elif a.命令 == "売掛":
        cmd_urikake(case, co, path)


if __name__ == "__main__":
    main()
