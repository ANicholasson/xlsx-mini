#!/bin/bash
# test/corpus/excel-resave.sh OUTDIR FILE.xlsx...
#
# Makes the Excel files of the corpus, on macOS: copies each workbook into OUTDIR, opens the copy
# in Microsoft Excel, saves it in place and closes it. Excel has no command line for this, so the
# script drives it through AppleScript. Excel's window shows while it runs, and the terminal needs
# the permission to control Excel that macOS asks for at the first run.
#
# Excel writes the person who saved a workbook and the folder it was saved in into the file. Run
# `node test/corpus/anonymize.ts OUTDIR/*.xlsx` before a file goes into test/corpus/excel/:
# test/corpus-privacy.test.ts fails on one that skipped it.
#
# A file name goes into AppleScript as written: no quote or backslash in it.
set -u

if [ "$#" -lt 2 ]; then
  echo "usage: $0 OUTDIR FILE.xlsx..." >&2
  exit 2
fi
out=$1
shift
mkdir -p "$out"

failed=0
for file in "$@"; do
  name=$(basename "$file")
  if ! cp "$file" "$out/$name"; then
    echo "$name: not copied"
    failed=1
    continue
  fi
  before=$(shasum "$out/$name")
  open -g -a "Microsoft Excel" "$out/$name"

  opened=0
  for _ in $(seq 1 30); do
    exists=$(osascript -e "tell application \"Microsoft Excel\" to exists workbook \"$name\"" 2>/dev/null)
    if [ "$exists" = "true" ]; then
      opened=1
      break
    fi
    sleep 1
  done
  if [ "$opened" = "0" ]; then
    echo "$name: not opened"
    failed=1
    continue
  fi

  result=$(
    osascript 2>&1 <<OSA
with timeout of 60 seconds
  tell application "Microsoft Excel"
    set outcome to "saved"
    try
      set display alerts to false
      save workbook "$name"
    on error problem
      set outcome to "error: " & problem
    end try
    try
      close workbook "$name" saving no
    end try
    set display alerts to true
    return outcome
  end tell
end timeout
OSA
  )
  if [ "$result" = "saved" ] && [ "$before" = "$(shasum "$out/$name")" ]; then
    result="unchanged: Excel did not write the file"
  fi
  echo "$name: $result"
  [ "$result" = "saved" ] || failed=1
done
exit "$failed"
