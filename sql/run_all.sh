#!/usr/bin/env bash
# Runs the SQL steps in order. Reads the database login from .env.
set -euo pipefail
cd "$(dirname "$0")/.."
set -a; source .env; set +a
for f in 01_schema 02_load 04_model; do echo ">> $f"; psql -v ON_ERROR_STOP=1 -q -f "sql/$f.sql"; done
for f in 03_quality_checks 05_analysis; do echo ">> $f"; psql -v ON_ERROR_STOP=1 -P pager=off -f "sql/$f.sql" | tee "outputs/$f.txt"; done
psql -v ON_ERROR_STOP=1 -tA -f sql/06_export_metrics.sql > outputs/sql_metrics.json
