#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""伝票の写真をブラウザから 伝票/未処理/ に登録するための、このMac専用の小さな受付ページ。

使い方:  python3 scripts/伝票受付サーバー.py        → http://127.0.0.1:8765 を開く
         （Finder からは「伝票受付を開く.command」をダブルクリック）

- このMacの中（127.0.0.1）からしか開けない。ほかの端末やインターネットからは届かない。
- 保存先は 伝票/未処理/ だけ。写真（JPG・PNG・HEIC・WEBP・TIFF）と PDF を受け付け、既存ファイルは上書きしない。
- メモを添えると、写真と同じ名前の「.メモ.txt」として保存する（売価や納期など、伝票に書いていない補足用）。
- 振込先の欄は、依頼者本人が 帳票/会社情報.json の「振込先」を記入するためのもの。
"""
import json
import mimetypes
import os
import re
import sys
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import quote, unquote, urlparse, parse_qs

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
INBOX = os.path.join(ROOT, "伝票", "未処理")
COMPANY = os.path.join(ROOT, "帳票", "会社情報.json")
PORT = int(os.environ.get("PORT", "8765"))
MAX_BYTES = 40 * 1024 * 1024
ALLOWED = {".jpg", ".jpeg", ".png", ".heic", ".heif", ".webp", ".tif", ".tiff", ".pdf"}
MEMO_SUFFIX = ".メモ.txt"

PAGE = r"""<!doctype html>
<html lang="ja"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>伝票の登録</title>
<style>
:root{--bg:#f6f7f9;--card:#fff;--ink:#1a1f29;--sub:#4a5363;--line:#c9cfd9;--main:#1f3a5f;--ok:#0f5132;--okbg:#d9f2e3;--ng:#8c1d18;--ngbg:#fdecea}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font-family:"BIZ UDPGothic","BIZ UDGothic","Hiragino Sans","Yu Gothic",Meiryo,sans-serif;font-size:18px;line-height:1.6}
main{max-width:900px;margin:0 auto;padding:24px 16px 64px}
h1{font-size:28px;margin:0 0 4px}
h2{font-size:21px;margin:0 0 12px}
p{margin:0 0 12px}
.sub{color:var(--sub)}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:20px;margin-top:20px}
#drop{border:3px dashed #7c8798;border-radius:12px;padding:36px 16px;text-align:center;background:#fbfcfd;cursor:pointer}
#drop.over{border-color:var(--main);background:#e8eef5}
#drop strong{font-size:21px;display:block}
label{font-weight:700;display:block;margin:16px 0 6px}
textarea,input[type=text]{width:100%;font:inherit;padding:10px 12px;border:2px solid #7c8798;border-radius:8px;background:#fff;color:var(--ink)}
textarea{min-height:76px;resize:vertical}
button{font:inherit;font-weight:700;padding:12px 24px;border-radius:8px;border:2px solid var(--main);background:var(--main);color:#fff;cursor:pointer;margin-top:16px}
button.second{background:#fff;color:var(--main)}
button:disabled{background:#9aa3b1;border-color:#9aa3b1;cursor:not-allowed}
button:focus-visible,textarea:focus-visible,input:focus-visible,#drop:focus-visible{outline:4px solid #f0a000;outline-offset:2px}
ul{list-style:none;margin:12px 0 0;padding:0}
li{display:flex;gap:12px;align-items:center;padding:10px 0;border-top:1px solid var(--line)}
li img,li .ph{width:72px;height:72px;object-fit:cover;border-radius:6px;border:1px solid var(--line);background:#eef0f3;flex:none;display:flex;align-items:center;justify-content:center;font-size:15px;color:var(--sub)}
li .nm{font-weight:700;word-break:break-all}
li .meta{color:var(--sub);font-size:16px}
.msg{margin-top:14px;padding:10px 14px;border-radius:8px;font-weight:700;display:none}
.msg.ok{display:block;background:var(--okbg);color:var(--ok);border:2px solid var(--ok)}
.msg.ng{display:block;background:var(--ngbg);color:var(--ng);border:2px solid var(--ng)}
.state{display:inline-block;padding:2px 10px;border-radius:6px;font-weight:700;font-size:16px}
.state.ok{background:var(--okbg);color:var(--ok);border:1px solid var(--ok)}
.state.ng{background:var(--ngbg);color:var(--ng);border:1px solid var(--ng)}
</style></head><body><main>
<h1>伝票の登録</h1>
<p class="sub">伝票の写真をここに入れると、<code>伝票/未処理/</code> フォルダに保存されます。保存後、Claude に「伝票を処理して」と伝えると見積書を作ります。</p>

<section class="card">
  <h2>1. 写真を選ぶ</h2>
  <div id="drop" tabindex="0" role="button" aria-label="写真を選ぶ">
    <strong>ここに写真をドラッグ、またはクリックして選ぶ</strong>
    <span class="sub">JPG・PNG・HEIC・PDF（1ファイル40MBまで、複数可）</span>
  </div>
  <input id="pick" type="file" multiple accept="image/*,.heic,.heif,.pdf" hidden>
  <ul id="chosen"></ul>
  <label for="memo">2. メモ（任意）</label>
  <textarea id="memo" placeholder="伝票に書いていない補足。例：売価は税抜5万円、納期は12月10日、営業費は1割"></textarea>
  <button id="send" disabled>3. 登録する</button>
  <div id="msg" class="msg" role="status" aria-live="polite"></div>
</section>

<section class="card">
  <h2>未処理の伝票 <span id="count" class="sub"></span></h2>
  <p class="sub">まだ見積書になっていない伝票です。処理が終わると <code>伝票/処理済み/</code> へ移り、ここから消えます。</p>
  <ul id="list"></ul>
  <button class="second" id="reload">一覧を更新</button>
</section>

<section class="card">
  <h2>請求書の振込先 <span id="bankstate" class="state"></span></h2>
  <p class="sub">請求書の「振込先」欄に印字されます。ご自身で入力してください（<code>帳票/会社情報.json</code> に保存されます）。</p>
  <label for="bank">振込先（銀行名・支店・口座種別・口座番号・名義）</label>
  <input id="bank" type="text" autocomplete="off">
  <button class="second" id="savebank">振込先を保存</button>
  <div id="bankmsg" class="msg" role="status" aria-live="polite"></div>
</section>
</main>
<script>
const $ = id => document.getElementById(id);
let files = [];
const H = {"X-Denpyo": "1"};
function size(n){return n > 1048576 ? (n/1048576).toFixed(1)+" MB" : Math.max(1,Math.round(n/1024))+" KB"}
function show(el, text, ok){el.textContent = text; el.className = "msg " + (ok ? "ok" : "ng")}
function renderChosen(){
  const ul = $("chosen"); ul.textContent = "";
  for (const f of files){
    const li = document.createElement("li");
    const d = document.createElement("div");
    const a = document.createElement("div"); a.className = "nm"; a.textContent = f.name;
    const b = document.createElement("div"); b.className = "meta"; b.textContent = size(f.size);
    d.append(a, b); li.append(d); ul.append(li);
  }
  $("send").disabled = files.length === 0;
  $("send").textContent = files.length ? "3. " + files.length + "件を登録する" : "3. 登録する";
}
function add(list){ files = files.concat(Array.from(list)); renderChosen(); $("msg").className = "msg"; }
const drop = $("drop");
drop.onclick = () => $("pick").click();
drop.onkeydown = e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); $("pick").click(); } };
$("pick").onchange = e => { add(e.target.files); e.target.value = ""; };
drop.ondragover = e => { e.preventDefault(); drop.classList.add("over"); };
drop.ondragleave = () => drop.classList.remove("over");
drop.ondrop = e => { e.preventDefault(); drop.classList.remove("over"); add(e.dataTransfer.files); };
$("send").onclick = async () => {
  $("send").disabled = true;
  const memo = $("memo").value.trim();
  let ok = 0; const errs = [];
  for (const f of files){
    try {
      const r = await fetch("/upload?name=" + encodeURIComponent(f.name) + (memo ? "&memo=" + encodeURIComponent(memo) : ""),
                            {method: "POST", headers: H, body: f});
      const j = await r.json();
      if (r.ok) ok++; else errs.push(f.name + "：" + j.error);
    } catch (e) { errs.push(f.name + "：送信できませんでした"); }
  }
  if (errs.length) show($("msg"), ok + "件を登録、" + errs.length + "件は登録できませんでした。 " + errs.join(" ／ "), false);
  else { show($("msg"), ok + "件を登録しました。Claude に「伝票を処理して」と伝えてください。", true); $("memo").value = ""; }
  files = []; renderChosen(); load();
};
async function load(){
  const j = await (await fetch("/files")).json();
  $("count").textContent = "（" + j.files.length + "件）";
  const ul = $("list"); ul.textContent = "";
  if (!j.files.length){ const li = document.createElement("li"); li.textContent = "未処理の伝票はありません。"; ul.append(li); return; }
  for (const f of j.files){
    const li = document.createElement("li");
    let thumb;
    if (f.preview){ thumb = document.createElement("img"); thumb.src = "/file/" + encodeURIComponent(f.name); thumb.alt = ""; }
    else { thumb = document.createElement("div"); thumb.className = "ph"; thumb.textContent = f.ext.toUpperCase(); }
    const d = document.createElement("div");
    const a = document.createElement("div"); a.className = "nm"; a.textContent = f.name;
    const b = document.createElement("div"); b.className = "meta"; b.textContent = f.time + "　" + size(f.size) + (f.memo ? "　メモ：" + f.memo : "");
    d.append(a, b); li.append(thumb, d); ul.append(li);
  }
}
async function loadBank(){
  const j = await (await fetch("/bank")).json();
  $("bank").value = j.bank || "";
  $("bankstate").textContent = j.bank ? "記入済み" : "未記入";
  $("bankstate").className = "state " + (j.bank ? "ok" : "ng");
}
$("savebank").onclick = async () => {
  const r = await fetch("/bank", {method: "POST", headers: Object.assign({"Content-Type": "application/json"}, H),
                               body: JSON.stringify({bank: $("bank").value.trim()})});
  const j = await r.json();
  show($("bankmsg"), r.ok ? "振込先を保存しました。" : "保存できませんでした：" + j.error, r.ok);
  loadBank();
};
$("reload").onclick = load;
load(); loadBank();
</script></body></html>
"""


def safe_name(name):
    name = os.path.basename(name.replace("\\", "/")).strip()
    name = re.sub(r'[\x00-\x1f/:*?"<>|]', "_", name).lstrip(".")
    return name[:120]


def unique_path(folder, name):
    base, ext = os.path.splitext(name)
    path, n = os.path.join(folder, name), 1
    while os.path.exists(path):
        n += 1
        path = os.path.join(folder, "%s_%d%s" % (base, n, ext))
    return path


def list_files():
    out = []
    if not os.path.isdir(INBOX):
        return out
    for fn in sorted(os.listdir(INBOX)):
        full = os.path.join(INBOX, fn)
        ext = os.path.splitext(fn)[1].lower()
        if fn.startswith(".") or not os.path.isfile(full) or ext not in ALLOWED:
            continue
        memo = ""
        if os.path.exists(full + MEMO_SUFFIX):
            with open(full + MEMO_SUFFIX, encoding="utf-8") as f:
                memo = f.read().strip()[:200]
        out.append({"name": fn, "ext": ext.lstrip("."), "size": os.path.getsize(full),
                    "time": datetime.fromtimestamp(os.path.getmtime(full)).strftime("%Y-%m-%d %H:%M"),
                    "preview": ext in (".jpg", ".jpeg", ".png", ".webp"), "memo": memo})
    return out


class Handler(BaseHTTPRequestHandler):
    server_version = "DenpyoUketsuke/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("%s %s\n" % (datetime.now().strftime("%H:%M:%S"), fmt % args))

    def reply(self, code, body, ctype="application/json; charset=utf-8"):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def local_only(self, writing=False):
        """このMacのブラウザでこのページを開いた場合だけ通す（他サイトからの送信を防ぐ）。"""
        host = (self.headers.get("Host") or "").split(":")[0]
        if host not in ("127.0.0.1", "localhost"):
            self.reply(403, {"error": "このページはこのMacからしか使えません"})
            return False
        if writing:
            origin = self.headers.get("Origin")
            if self.headers.get("X-Denpyo") != "1" or (origin and urlparse(origin).hostname not in ("127.0.0.1", "localhost")):
                self.reply(403, {"error": "この画面以外からの送信は受け付けません"})
                return False
        return True

    def do_GET(self):
        if not self.local_only():
            return
        path = urlparse(self.path).path
        if path == "/":
            return self.reply(200, PAGE, "text/html; charset=utf-8")
        if path == "/files":
            return self.reply(200, {"files": list_files()})
        if path == "/bank":
            bank = ""
            if os.path.exists(COMPANY):
                with open(COMPANY, encoding="utf-8") as f:
                    bank = json.load(f).get("振込先") or ""
            return self.reply(200, {"bank": bank})
        if path.startswith("/file/"):
            name = safe_name(unquote(path[len("/file/"):]))
            full = os.path.join(INBOX, name)
            if os.path.splitext(name)[1].lower() in ALLOWED and os.path.isfile(full):
                with open(full, "rb") as f:
                    return self.reply(200, f.read(), mimetypes.guess_type(name)[0] or "application/octet-stream")
        self.reply(404, {"error": "見つかりません"})

    def do_POST(self):
        if not self.local_only(writing=True):
            return
        url = urlparse(self.path)
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if url.path == "/upload":
            q = parse_qs(url.query)
            name = safe_name((q.get("name") or [""])[0])
            ext = os.path.splitext(name)[1].lower()
            if not name or ext not in ALLOWED:
                self.rfile.read(min(length, MAX_BYTES))
                return self.reply(400, {"error": "写真（JPG・PNG・HEIC・WEBP・TIFF）か PDF だけ登録できます"})
            if length <= 0:
                return self.reply(400, {"error": "ファイルが空です"})
            if length > MAX_BYTES:
                return self.reply(413, {"error": "40MBを超えています"})
            data = self.rfile.read(length)
            os.makedirs(INBOX, exist_ok=True)
            path = unique_path(INBOX, "%s_%s" % (datetime.now().strftime("%Y%m%d-%H%M%S"), name))
            with open(path, "xb") as f:
                f.write(data)
            memo = (q.get("memo") or [""])[0].strip()[:2000]
            if memo:
                with open(path + MEMO_SUFFIX, "w", encoding="utf-8") as f:
                    f.write(memo + "\n")
            return self.reply(200, {"saved": os.path.basename(path)})
        if url.path == "/bank":
            try:
                body = json.loads(self.rfile.read(min(length, 10000)).decode("utf-8"))
                bank = str(body.get("bank") or "").strip()[:300]
            except Exception:
                return self.reply(400, {"error": "入力を読み取れませんでした"})
            if not os.path.exists(COMPANY):
                return self.reply(500, {"error": "帳票/会社情報.json がありません"})
            with open(COMPANY, encoding="utf-8") as f:
                co = json.load(f)
            co["振込先"] = bank
            with open(COMPANY + ".tmp", "w", encoding="utf-8") as f:
                json.dump(co, f, ensure_ascii=False, indent=2)
            os.replace(COMPANY + ".tmp", COMPANY)
            return self.reply(200, {"ok": True})
        self.reply(404, {"error": "見つかりません"})


def main():
    os.makedirs(INBOX, exist_ok=True)
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    except OSError:
        print("既に起動しています。ブラウザで http://127.0.0.1:%d を開きます。" % PORT)
        webbrowser.open("http://127.0.0.1:%d" % PORT)
        return
    url = "http://127.0.0.1:%d" % PORT
    print("伝票の登録ページ: %s" % url)
    print("保存先: %s" % INBOX)
    print("終了するには、このウィンドウで control + C を押すか、ウィンドウを閉じてください。")
    if "--no-open" not in sys.argv:
        webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n終了しました。")


if __name__ == "__main__":
    main()
