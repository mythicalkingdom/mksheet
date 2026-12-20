#!/bin/sh
# SPDX-License-Identifier: GPL-3.0-or-later
# Builds and tests the programs that use mksheet against this checkout (run before a program moves its mksheet forward).
# A program is looked for next to this project: ../mkspread (and ../mkcalc when it exists).
here=$(cd "$(dirname "$0")/.." && pwd)
status=0
for p in mkspread mkcalc; do
  d="$here/../$p"
  [ -d "$d" ] || continue
  echo "== $p"
  if [ "$p" = mkspread ]; then
    make -C "$d" all build/test_core MKSHEET="$here/src" > /tmp/check-$p.log 2>&1 && (cd "$d" && ./build/test_core | tail -1) \
      || { tail -15 /tmp/check-$p.log; status=1; }
  else
    make -C "$d" test MKSHEET="$here/src" > /tmp/check-$p.log 2>&1 || { tail -15 /tmp/check-$p.log; status=1; }
  fi
done
exit $status
