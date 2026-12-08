#!/bin/bash
cd "$(dirname "$0")" || exit 1
for candidate in /Library/Frameworks/Python.framework/Versions/3.13/bin/python3 /Library/Frameworks/Python.framework/Versions/3.12/bin/python3 /Library/Frameworks/Python.framework/Versions/3.11/bin/python3 /opt/homebrew/bin/python3 /usr/local/bin/python3 python3; do
  if "$candidate" -c 'import sys; sys.exit(sys.version_info < (3,9))' >/dev/null 2>&1; then
    "$candidate" grader.py "$@"
    result=$?
    if [ "$result" -ne 0 ]; then read -r -p 'Enterキーで閉じます。'; fi
    exit "$result"
  fi
done
echo 'Python 3.9以上が必要です。https://www.python.org/downloads/ からインストールしてください。'
read -r -p 'Enterキーで閉じます。'
