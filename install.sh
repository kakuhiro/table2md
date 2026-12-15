#!/bin/zsh
# table2md を使えるようにする。何度実行してもよい。
set -eu
cd "${0:A:h}"

python=""
for name in python3 python3.15 python3.14 python3.13 python3.12 python3.11; do
  candidate=$(whence -p "$name") || continue
  [[ $candidate == /usr/bin/python3 ]] && continue  # macOS 付属のものは古い
  if "$candidate" -c 'import sys; sys.exit(sys.version_info < (3, 11))'; then
    python=$candidate
    break
  fi
done
if [[ -z $python ]]; then
  echo "Python 3.11 以上が見つかりません。"
  echo "https://www.python.org/downloads/ から入れて、もう一度実行してください。"
  exit 1
fi

echo "必要な部品を入れています（数分かかることがあります）…"
"$python" -m venv .venv
.venv/bin/python -m pip install --quiet --disable-pip-version-check -r requirements.txt
.venv/bin/python make_quick_action.py > /dev/null

echo "準備ができました。"
echo "開いたフォルダにある .workflow をダブルクリックし、「インストール」を押してください。"
open .
