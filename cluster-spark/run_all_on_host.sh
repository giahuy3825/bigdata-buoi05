#!/usr/bin/env bash
set -u

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
RES_DIR="$ROOT_DIR/results_cluster"
LOG_DIR="$RES_DIR/logs"
SHOT_DIR="$RES_DIR/screenshots"

mkdir -p "$LOG_DIR" "$SHOT_DIR"
chmod -R 777 "$RES_DIR"

CHROME_BIN="$(command -v google-chrome || command -v chromium-browser || command -v chromium || true)"

capture_web() {
  local url="$1"
  local out_png="$2"
  if [ -n "$CHROME_BIN" ]; then
    "$CHROME_BIN" --headless=new --no-sandbox --disable-gpu --disable-dev-shm-usage \
      --window-size=1440,900 --virtual-time-budget=6000 \
      --screenshot="$out_png" "$url" >/dev/null 2>&1 || true
    echo "Captured $out_png from $url"
  fi
}

run_master() {
  docker exec -u sparkuser spark-master bash -lc "source /etc/profile.d/spark_env.sh; $1"
}

echo "=== [INIT] Starting 3-node Spark 3.5.3 Standalone cluster ==="
run_master "start-master.sh && start-workers.sh"
sleep 8
run_master "jps && ssh spark-worker1 jps && ssh spark-worker2 jps"

echo "=== [DATA] Downloading real UCSD Amazon Metadata (Software) & converting via prepare_amazon.py ==="
run_master "mkdir -p /opt/spark/data && cd /opt/spark/data
curl -fSL --retry 3 'https://mcauleylab.ucsd.edu/public_datasets/data/amazon_v2/metaFiles2/meta_Software.json.gz' -o meta_Software.json.gz
python3 /scripts/prepare_amazon.py meta_Software.json.gz /opt/spark/data/amazon_metadata.csv /opt/spark/data/amazon_metadata_with_nulls.csv
ls -lh /opt/spark/data/*.csv
" | tee "$LOG_DIR/data_prep.log"

echo "=== [LOCAL MLLIB] Running BT01-BT14, BT16, BT18, BT21-BT24 ==="
run_master "python3 /scripts/run_mllib_all.py"

echo "=== [BT17] Save & Load RandomForestClassificationModel ==="
{
  echo "\$ spark-submit --master 'local[*]' bt17_save.py"
  run_master "/opt/spark/bin/spark-submit --master 'local[*]' /scripts/bt17_save.py 2>/tmp/bt17_save.err"
  echo ""
  echo "\$ spark-submit --master 'local[*]' bt17_load.py"
  run_master "/opt/spark/bin/spark-submit --master 'local[*]' /scripts/bt17_load.py 2>/tmp/bt17_load.err"
} | tee "$LOG_DIR/bt17.log"

echo "=== [BT15] Local vs Cluster benchmark (3 runs each, numTrees=50, train.cache()) ==="
{
  echo "### Che do 1: local[*]"
  run_master "/opt/spark/bin/spark-submit --master 'local[*]' /scripts/bt15_benchmark.py 'local[*]' 2>/tmp/bt15_loc.err"
  echo ""
  echo "### Che do 2: spark://172.30.0.10:7077 (2 workers, 2g, 2 cores)"
  run_master "/opt/spark/bin/spark-submit --master spark://172.30.0.10:7077 --executor-memory 2g --executor-cores 2 /scripts/bt15_benchmark.py spark://172.30.0.10:7077 2>/tmp/bt15_clu.err"
} | tee "$LOG_DIR/bt15.log"

echo "=== [BT20] Full pipeline on 2-worker cluster + capture Spark Master UI :8080 while running ==="
run_master "/opt/spark/bin/spark-submit --master spark://172.30.0.10:7077 --executor-memory 2g --executor-cores 2 /scripts/bt20_cluster_app.py >/results/logs/bt20.log 2>/tmp/bt20.err" &
BT20_PID=$!
sleep 18
capture_web "http://localhost:8080/" "$SHOT_DIR/bt20_2.png"
wait $BT20_PID || true
capture_web "http://localhost:8080/" "$SHOT_DIR/bt20_3.png"

echo "=== ALL BUOI 05 (BT01-BT25) COMPLETED ==="
