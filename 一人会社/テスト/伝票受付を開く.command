#!/bin/bash
# ダブルクリックで伝票の登録ページを開く
cd "$(dirname "$0")"
exec /usr/bin/python3 scripts/伝票受付サーバー.py
