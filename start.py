#!/usr/bin/env python3
"""
STAYHOME 個別支援計画 生成システム 起動スクリプト
ダブルクリックまたは: python3 start.py
ブラウザで http://localhost:5050 が開きます
"""
import os, sys, time, subprocess, webbrowser

os.chdir(os.path.dirname(os.path.abspath(__file__)))

print("=" * 50)
print("  STAYHOME 個別支援計画 生成システム 起動中")
print("=" * 50)
print("  → http://localhost:5050")
print("  → 停止: このウィンドウを閉じるか Ctrl+C")
print()

def open_browser():
    time.sleep(2)
    try:
        webbrowser.open("http://localhost:5050")
    except:
        print("  ブラウザを手動で開いてください: http://localhost:5050")

import threading
threading.Thread(target=open_browser, daemon=True).start()

# app.py を実行
try:
    import runpy
    runpy.run_path("app.py", run_name="__main__")
except KeyboardInterrupt:
    print("\n✅ 停止しました")
