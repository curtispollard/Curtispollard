set -e
SP=/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad
cd $SP
python3 gst-v34/scripts/make_v39.py
V="store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.9.xlsx"
cp "$V" tc39/orig.xlsx; cp "$V" ath39/src/v37.xlsx; cp "$V" brand371/rt39/v39.xlsx
(cd gst-v39 && python3 scripts/build_tests.py >/dev/null)
(cd tc39 && python3 scripts/build.py >/dev/null && python3 scripts/fuzz.py build >/dev/null)
(cd ath39 && python3 build.py scen/s1.xlsx && python3 build2.py scen/s2.xlsx)
python3 e39/scripts/build_e.py
set +e
(cd gst-v39 && timeout 500 soffice --headless --calc --convert-to xlsx --outdir calc out/*.xlsx >/dev/null 2>&1)
(cd tc39 && timeout 500 soffice --headless --calc --convert-to xlsx --outdir calc in/*.xlsx >/dev/null 2>&1)
(cd ath39 && timeout 300 soffice --headless --calc --convert-to xlsx --outdir calc scen/*.xlsx >/dev/null 2>&1)
(cd e39 && timeout 500 soffice --headless --calc --convert-to xlsx --outdir calc in/*.xlsx >/dev/null 2>&1)
(cd brand371 && timeout 200 soffice --headless --calc --convert-to xlsx --outdir rt39/out rt39/v39.xlsx >/dev/null 2>&1)
for d in 2026-12-02 2027-03-01 2027-03-02; do (cd e39 && timeout 300 faketime "$d 10:00:00" soffice -env:UserInstallation=file://$SP/lo_fake --headless --calc --convert-to xlsx --outdir calc_$d in/L*.xlsx in/RA1.xlsx >/dev/null 2>&1); done
python3 gst-v39/scripts/check.py > gst-v39/check_out.txt; grep -E "FAIL|RESULT|fuzz|Fuzz|errors" gst-v39/check_out.txt
python3 tc39/check_tc.py > tc39/check_out.txt; grep -E "FAIL|RESULT" tc39/check_out.txt
python3 e39/scripts/check_e.py > e39/check_out.txt; grep -E "FAIL|RESULT|formula errors" e39/check_out.txt
