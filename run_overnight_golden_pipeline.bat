@echo off
setlocal

set "BASE_DIR=%~dp0"
set "LOG=%BASE_DIR%overnight_golden_pipeline.log"
set "PYTHONUNBUFFERED=1"

echo ============================================================>> "%LOG%"
echo START %DATE% %TIME%>> "%LOG%"
echo BASE_DIR=%BASE_DIR%>> "%LOG%"
echo ============================================================>> "%LOG%"

echo [1/3] Generate bbox targets from Golden...
echo [1/3] Generate bbox targets from Golden...>> "%LOG%"
python -u "%BASE_DIR%generate_osm_bbox_targets_from_golden.py" ^
  --append ^
  --skip-existing ^
  --limit 0 ^
  --sleep 1.2 ^
  --timeout 60 ^
  --save-each >> "%LOG%" 2>&1

echo [2/3] Collect OSM street/place data slowly...
echo [2/3] Collect OSM street/place data slowly...>> "%LOG%"
python -u "%BASE_DIR%build_osm_street_golden_index.py" ^
  --bbox-file "%BASE_DIR%osm_bbox_targets_generated_from_golden.csv" ^
  --areas= ^
  --append ^
  --skip-existing-labels ^
  --limit 0 ^
  --timeout 240 ^
  --sleep 90 ^
  --save-each ^
  --retries 2 ^
  --retry-sleep 600 >> "%LOG%" 2>&1

echo [3/3] Rebuild Golden Jalan/Location candidates...
echo [3/3] Rebuild Golden Jalan/Location candidates...>> "%LOG%"
python -u "%BASE_DIR%build_golden_jalan_candidates.py" >> "%LOG%" 2>&1

echo ============================================================>> "%LOG%"
echo END %DATE% %TIME%>> "%LOG%"
echo ============================================================>> "%LOG%"

echo Done. Check log:
echo %LOG%

endlocal
