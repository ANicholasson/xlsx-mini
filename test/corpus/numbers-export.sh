#!/bin/bash
# test/corpus/numbers-export.sh OUTDIR FILE.xlsx...
#
# Makes the Numbers files of the corpus, on macOS: opens each workbook in Apple Numbers, exports
# it as Excel into OUTDIR under the same name, and closes it without saving. Numbers has no
# command line for this and cannot save a workbook in place, so the script drives its export
# through AppleScript. Numbers' window shows while it runs, and the terminal needs the permission
# to control Numbers that macOS asks for at the first run.
#
# OUTDIR is another folder than the one the workbooks are in. A file name goes into AppleScript
# as written: no quote or backslash in it.
set -u

if [ "$#" -lt 2 ]; then
  echo "usage: $0 OUTDIR FILE.xlsx..." >&2
  exit 2
fi
mkdir -p "$1"
out=$(cd "$1" && pwd)
shift

failed=0
for file in "$@"; do
  name=$(basename "$file" .xlsx)
  if [ ! -r "$file" ]; then
    echo "$name.xlsx: not found"
    failed=1
    continue
  fi
  rm -f "$out/$name.xlsx"
  open -g -a Numbers "$file"

  opened=0
  for _ in $(seq 1 40); do
    count=$(osascript -e "tell application \"Numbers\" to count of (documents whose name is \"$name\")" 2>/dev/null)
    if [ "$count" = "1" ]; then
      opened=1
      break
    fi
    sleep 1
  done
  if [ "$opened" = "0" ]; then
    echo "$name.xlsx: not opened"
    failed=1
    continue
  fi

  result=$(
    osascript 2>&1 <<OSA
with timeout of 70 seconds
  tell application "Numbers"
    set outcome to "exported"
    try
      export document "$name" to (POSIX file "$out/$name.xlsx") as Microsoft Excel
    on error problem
      set outcome to "error: " & problem
    end try
    close document "$name" saving no
    return outcome
  end tell
end timeout
OSA
  )
  if [ "$result" = "exported" ] && [ ! -s "$out/$name.xlsx" ]; then
    result="nothing written"
  fi
  echo "$name.xlsx: $result"
  [ "$result" = "exported" ] || failed=1
done
exit "$failed"
