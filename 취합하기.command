#!/bin/bash
# 맥에서 더블클릭하면 취합을 시작한다.
cd "$(dirname "$0")" || exit 1
if [ ! -x .venv/bin/python ]; then
  echo "처음 실행이라 필요한 도구를 설치합니다. 인터넷이 필요합니다."
  python3 -m venv .venv && .venv/bin/python -m pip install -q --disable-pip-version-check openpyxl==3.1.5 || {
    rm -rf .venv; echo "설치하지 못했습니다. 인터넷과 Python 3.10 이상이 있는지 확인해 주세요."; read -r -p "엔터를 누르면 끝납니다."; exit 1; }
fi
.venv/bin/python 취합.py
read -r -p "엔터를 누르면 끝납니다."
