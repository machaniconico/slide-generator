#!/usr/bin/env bash
# Slide Studio 起動スクリプト(macOS / Linux)。start_web.bat と同じ挙動:
# 専用の仮想環境 .venv を用意し、依存を入れて web_app.py --open を起動する。
# 追加の引数は web_app.py に渡す(例: ./start_web.sh --port 8766)。
set -u
cd "$(dirname "$0")" || exit 1

fail() {
  echo
  echo "Slide Studio を起動できませんでした。上のエラーを確認してください。"
  echo "Python 3.10 以上が必要です。既定の URL は http://127.0.0.1:8765 です。"
  exit 1
}

PY=".venv/bin/python"
if [ ! -x "$PY" ]; then
  # [ -e ] は壊れたシンボリックリンクで偽になるので [ -L ] も見る。
  # 既存の .venv(リンク・壊れたリンク・ディレクトリ・ファイル)は利用者の物なので決して消さない。
  if [ -L .venv ] || [ -e .venv ]; then
    echo ".venv が既にありますが、中の Python を実行できません(壊れている可能性があります)。"
    echo "利用者のファイルを守るため自動では削除しません。内容を確認し、不要なら .venv を削除してから再実行してください。"
    fail
  fi
  # ここに来るのは .venv が無かった時だけ。以降の .venv は今回自分で作った物
  CREATED_VENV=1
  if ! python3 -m venv .venv; then
    echo "仮想環境を作れませんでした。"
    echo "Debian / Ubuntu では 'sudo apt install python3-venv' を実行してから再度お試しください。"
    echo "python3 が無い場合は https://www.python.org/ から Python 3.10 以上を導入してください。"
    # 片付けるのは今回自分で作成した .venv だけ
    if [ "${CREATED_VENV:-0}" = 1 ]; then
      rm -rf .venv
    fi
    fail
  fi
fi

if ! "$PY" -c "import flask, pptx, lxml" >/dev/null 2>&1; then
  "$PY" -m pip install -r requirements.txt || fail
fi

"$PY" web_app.py --open "$@" || fail
