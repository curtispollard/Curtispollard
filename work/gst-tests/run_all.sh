#!/usr/bin/env bash
# Re-runnable GST & BAS tracker test suite (Athena QA v3.9, P1). Path-relative: run from anywhere.
#   bash work/gst-tests/run_all.sh [tracker.xlsx]
# Default tracker: the latest version in work/store-assets/for-curtis/.
# Needs: python3 + openpyxl, LibreOffice (soffice), faketime. Writes only to work/gst-tests/run/ (git-ignored).
# Every recalculation uses faketime so "today" is fixed: 2 Dec 2026, plus 1 and 2 Mar 2027 for the due-date cases,
# and (v3.22) 1, 20, 28, 29 Oct 2026 and 1 Sep 2027 for the paid-not-lodged cases; (v3.23) 28, 29 Oct 2026 and
# 1 Sep 2027 for the one-rule past-due count; (v3.24) Q2 due Tue 2 Mar 2027: the e39 Cover cases at 2 Dec 2026, 2 and 3 Mar
# 2027 (was 1 and 2 Mar), and 8, 9 Feb, 1, 2, 3 Mar 2027 for the v24 Q2 cases.
set -u
HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
WORK="$(cd "$HERE/.." && pwd)"
export GST_TRACKER="$(realpath "${1:-$WORK/store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.24.xlsx}")"
export GST_RUN="$HERE/run"
rm -rf "$GST_RUN"; mkdir -p "$GST_RUN"/{gst-v34/out,gst-v34/calc,e39/in,e39/calc,ath/in,ath/calc,rt/out,v22/in,v23/in,v24/in}
echo "Tracker: $GST_TRACKER"; md5sum "$GST_TRACKER"
calc() { # calc <date> <outdir> <files...>
  local d="$1" out="$2"; shift 2
  timeout 900 faketime "$d 10:00:00" soffice -env:UserInstallation="file://$GST_RUN/lo_profile" \
    --headless --calc --convert-to xlsx --outdir "$out" "$@" >/dev/null 2>&1
}
set -e
python3 "$WORK/gst-v34/scripts/build_tests.py" >/dev/null
python3 "$WORK/e39/scripts/build_e.py" >/dev/null
python3 "$HERE/scripts/build_v310.py" >/dev/null
python3 "$HERE/scripts/build_v311.py" >/dev/null
python3 "$HERE/scripts/build_v312.py" >/dev/null
python3 "$HERE/scripts/build_v313.py" >/dev/null
python3 "$HERE/scripts/build_v314.py" >/dev/null
python3 "$HERE/scripts/build_v316.py" >/dev/null
python3 "$HERE/scripts/build_v317.py" >/dev/null
python3 "$HERE/scripts/build_v318.py" >/dev/null
python3 "$HERE/scripts/build_v319.py" >/dev/null
python3 "$HERE/scripts/build_v320.py" >/dev/null
python3 "$HERE/scripts/build_v321.py" >/dev/null
python3 "$HERE/scripts/build_v322.py" >/dev/null
python3 "$HERE/scripts/build_v323.py" >/dev/null
python3 "$HERE/scripts/build_v324.py" >/dev/null
set +e
calc 2026-12-02 "$GST_RUN/gst-v34/calc" "$GST_RUN"/gst-v34/out/*.xlsx
calc 2026-12-02 "$GST_RUN/e39/calc" "$GST_RUN"/e39/in/*.xlsx
for d in 2026-12-02 2027-03-02 2027-03-03; do   # v3.24: Q2 due Tue 2 Mar 2027 (was 1 and 2 Mar)
  mkdir -p "$GST_RUN/e39/calc_$d"; calc "$d" "$GST_RUN/e39/calc_$d" "$GST_RUN"/e39/in/L*.xlsx "$GST_RUN/e39/in/RA1.xlsx"
done
calc 2026-12-02 "$GST_RUN/ath/calc" "$GST_RUN"/ath/in/*.xlsx
for d in 2026-10-01 2026-10-20 2026-10-28 2026-10-29 2026-12-02 2027-09-01; do   # v3.22: before, on and after due dates
  mkdir -p "$GST_RUN/v22/calc_$d"; calc "$d" "$GST_RUN/v22/calc_$d" "$GST_RUN"/v22/in/*.xlsx
done
for d in 2026-10-28 2026-10-29 2027-09-01; do   # v3.23: the due date itself, the day after, every quarter past due
  mkdir -p "$GST_RUN/v23/calc_$d"; calc "$d" "$GST_RUN/v23/calc_$d" "$GST_RUN"/v23/in/*.xlsx
done
for d in 2026-12-02 2027-02-08 2027-02-09 2027-03-01 2027-03-02 2027-03-03; do   # v3.24: Q2 window, WA Labour Day, due date, day after
  mkdir -p "$GST_RUN/v24/calc_$d"; calc "$d" "$GST_RUN/v24/calc_$d" "$GST_RUN"/v24/in/*.xlsx
done
cp "$GST_TRACKER" "$GST_RUN/rt/tracker.xlsx"; calc 2026-12-02 "$GST_RUN/rt/out" "$GST_RUN/rt/tracker.xlsx"
python3 "$WORK/gst-v34/scripts/check.py" > "$GST_RUN/check_v34.txt"; grep -E "FAIL|RESULT|fuzz|Fuzz|errors" "$GST_RUN/check_v34.txt"
python3 "$WORK/e39/scripts/check_e.py"   > "$GST_RUN/check_e39.txt"; grep -E "FAIL|RESULT|formula errors" "$GST_RUN/check_e39.txt"
python3 "$HERE/scripts/check_v310.py"    > "$GST_RUN/check_v310.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v310.txt"
python3 "$HERE/scripts/check_v311.py"    > "$GST_RUN/check_v311.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v311.txt"
python3 "$HERE/scripts/check_v312.py"    > "$GST_RUN/check_v312.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v312.txt"
python3 "$HERE/scripts/check_v313.py"    > "$GST_RUN/check_v313.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v313.txt"
python3 "$HERE/scripts/check_v314.py"    > "$GST_RUN/check_v314.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v314.txt"
python3 "$HERE/scripts/check_v315.py"    > "$GST_RUN/check_v315.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v315.txt"
python3 "$HERE/scripts/check_v316.py"    > "$GST_RUN/check_v316.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v316.txt"
python3 "$HERE/scripts/check_v317.py"    > "$GST_RUN/check_v317.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v317.txt"
python3 "$HERE/scripts/check_v318.py"    > "$GST_RUN/check_v318.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v318.txt"
python3 "$HERE/scripts/check_v319.py"    > "$GST_RUN/check_v319.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v319.txt"
python3 "$HERE/scripts/check_v320.py"    > "$GST_RUN/check_v320.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v320.txt"
python3 "$HERE/scripts/check_v321.py"    > "$GST_RUN/check_v321.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v321.txt"
python3 "$HERE/scripts/check_v322.py"    > "$GST_RUN/check_v322.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v322.txt"
python3 "$HERE/scripts/check_v323.py"    > "$GST_RUN/check_v323.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v323.txt"
python3 "$HERE/scripts/check_v324.py"    > "$GST_RUN/check_v324.txt"; grep -E "FAIL|RESULT" "$GST_RUN/check_v324.txt"
