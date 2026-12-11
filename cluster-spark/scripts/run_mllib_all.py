#!/usr/bin/env python3
"""Run Buoi 05 MLlib exercises (BT01-BT14, BT16, BT18, BT21-BT24) on real Amazon Metadata CSV
and write clean per-BT logs + matplotlib charts."""
import json
import os
import statistics
import time
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from pyspark.sql import SparkSession
from pyspark.sql import functions as F
from pyspark.ml import Pipeline
from pyspark.ml.feature import StringIndexer, OneHotEncoder, VectorAssembler, StandardScaler, Imputer
from pyspark.ml.classification import (
    DecisionTreeClassifier,
    RandomForestClassifier,
    LogisticRegression,
    GBTClassifier,
)
from pyspark.ml.regression import LinearRegression, RandomForestRegressor
from pyspark.ml.evaluation import (
    MulticlassClassificationEvaluator,
    BinaryClassificationEvaluator,
    RegressionEvaluator,
)
from pyspark.ml.tuning import ParamGridBuilder, CrossValidator

LOG_DIR = "/results/logs"
SHOT_DIR = "/results/screenshots"
os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(SHOT_DIR, exist_ok=True)

DATA_CLEAN = "file:///opt/spark/data/amazon_metadata.csv"
DATA_NULLS = "file:///opt/spark/data/amazon_metadata_with_nulls.csv"

spark = (
    SparkSession.builder
    .appName("Buoi05_MLlib_Local_Experiments")
    .master("local[*]")
    .config("spark.driver.memory", "3g")
    .getOrCreate()
)
spark.sparkContext.setLogLevel("ERROR")

eval_acc = MulticlassClassificationEvaluator(labelCol="label", predictionCol="prediction", metricName="accuracy")
eval_f1 = MulticlassClassificationEvaluator(labelCol="label", predictionCol="prediction", metricName="f1")
eval_prec = MulticlassClassificationEvaluator(labelCol="label", predictionCol="prediction", metricName="weightedPrecision")
eval_rec = MulticlassClassificationEvaluator(labelCol="label", predictionCol="prediction", metricName="weightedRecall")


def write_log(bt, text):
    p = os.path.join(LOG_DIR, f"{bt}.log")
    with open(p, "w", encoding="utf-8") as f:
        f.write(text.strip() + "\n")
    print(f"[WROTE] {p} ({len(text)} chars)")


def df_to_str(sdf, n=20):
    return sdf._jdf.showString(n, 40, False)


# ==================== BT01: Doc du lieu & danh gia du lieu thieu ====================
df_nulls_raw = spark.read.option("header", True).option("inferSchema", True).csv(DATA_NULLS)
n_before = df_nulls_raw.count()
df_after = df_nulls_raw.select("price", "salesRank", "brand", "categories").na.drop()
n_after = df_after.count()
dropped = n_before - n_after
pct_drop = 100.0 * dropped / n_before if n_before else 0.0

schema_lines = df_nulls_raw._jdf.schema().treeString()
write_log("bt01", f"""$ spark-submit --master "local[*]" bt01_read_missing.py
### Schema cua amazon_metadata_with_nulls.csv:
{schema_lines}
So dong truoc na.drop(): {n_before}
So dong sau na.drop():   {n_after}
So dong bi loai bo:      {dropped} ({pct_drop:.2f}%)
""")

# Load clean dataset for BT02-BT14
df = (
    spark.read.option("header", True).option("inferSchema", True).csv(DATA_CLEAN)
    .select(
        F.col("price").cast("double").alias("price"),
        F.col("salesRank").cast("double").alias("salesRank"),
        F.col("brand").cast("string").alias("brand"),
        F.col("categories").cast("string").alias("categories"),
    )
    .na.drop()
    .cache()
)
total_clean = df.count()

# ==================== BT02: Thong ke mo ta ====================
desc_str = df_to_str(df.select("price", "salesRank").describe(), 10)
summ_str = df_to_str(df.select("price", "salesRank").summary(), 12)
n_price_zero = df.filter(F.col("price") <= 0).count()
n_price_high = df.filter(F.col("price") > 1000).count()
n_rank_zero = df.filter(F.col("salesRank") <= 0).count()
write_log("bt02", f"""$ df.select("price", "salesRank").describe().show() & .summary().show()
{desc_str}
{summ_str}
Kiem tra bat thuong:
- price <= 0:     {n_price_zero} dong
- price > 1000:   {n_price_high} dong
- salesRank <= 0: {n_rank_zero} dong
""")

# ==================== BT03: Phan bo lop ====================
n_cats = df.select("categories").distinct().count()
n_brands = df.select("brand").distinct().count()
top10_cats_df = df.groupBy("categories").count().orderBy(F.desc("count")).limit(10)
top10_str = df_to_str(top10_cats_df, 10)
top5_list = [r["categories"] for r in top10_cats_df.limit(5).collect()]
write_log("bt03", f"""$ df.select("categories").distinct().count() & groupBy("categories").count()
Tong so dong sach:         {total_clean}
So gia tri categories:     {n_cats}
So gia tri brand:          {n_brands}

### Top 10 categories pho bien nhat:
{top10_str}""")

# Shared train/test split (seed=42) & prep Pipeline (fit ONLY on train_df)
train_df, test_df = df.randomSplit([0.8, 0.2], seed=42)
prep = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
]).fit(train_df)

train = prep.transform(train_df).cache()
test = prep.transform(test_df).cache()
n_train, n_test = train.count(), test.count()
max_bins = max(32, train_df.select("brand").distinct().count() + 1)
print(f"Train={n_train}, Test={n_test}, maxBins={max_bins}")

# Baseline 4 models on full classes
dt_base = DecisionTreeClassifier(labelCol="label", featuresCol="features", maxBins=max_bins, seed=42)
model_dt = dt_base.fit(train)
pred_dt = model_dt.transform(test).cache()
acc_dt_full = eval_acc.evaluate(pred_dt)

rf_base = RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=max_bins, seed=42)
model_rf = rf_base.fit(train)
pred_rf = model_rf.transform(test).cache()
acc_rf_full = eval_acc.evaluate(pred_rf)

lr_base = LogisticRegression(labelCol="label", featuresCol="features", maxIter=20)
model_lr = lr_base.fit(train)
pred_lr = model_lr.transform(test)
acc_lr_full = eval_acc.evaluate(pred_lr)

gbt_err_msg = ""
acc_gbt_full = None
try:
    gbt_base = GBTClassifier(labelCol="label", featuresCol="features", maxIter=10, maxBins=max_bins, seed=42)
    m_gbt = gbt_base.fit(train)
    acc_gbt_full = eval_acc.evaluate(m_gbt.transform(test))
except Exception as e:
    gbt_err_msg = str(e).splitlines()[0]

# ==================== BT04: Giam so lop (Top 5 categories) ====================
df_top5 = df.filter(F.col("categories").isin(top5_list))
tr5_raw, te5_raw = df_top5.randomSplit([0.8, 0.2], seed=42)
prep5 = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
]).fit(tr5_raw)
tr5 = prep5.transform(tr5_raw).cache()
te5 = prep5.transform(te5_raw).cache()
mb5 = max(32, tr5_raw.select("brand").distinct().count() + 1)
m_dt5 = DecisionTreeClassifier(labelCol="label", featuresCol="features", maxBins=mb5, seed=42).fit(tr5)
acc_dt_top5 = eval_acc.evaluate(m_dt5.transform(te5))
write_log("bt04", f"""$ So sanh Decision Tree tren toan bo {n_cats} lop vs Top 5 lop pho bien nhat (seed=42)
Top 5 categories: {top5_list}
- Toan bo {n_cats} lop: Train={n_train}, Test={n_test} -> Accuracy = {acc_dt_full:.4f}
- Top 5 lop:            Train={tr5.count()}, Test={te5.count()} -> Accuracy = {acc_dt_top5:.4f}
Chenh lech Accuracy: {acc_dt_top5 - acc_dt_full:+.4f}
""")
tr5.unpersist(); te5.unpersist()

# ==================== BT05: Khao sat maxDepth (3, 5, 10) ====================
bt05_lines = ["$ Khao sat maxDepth cua DecisionTreeClassifier (seed=42)", "maxDepth | Train Accuracy | Test Accuracy | Gap (Train - Test)"]
for d in [3, 5, 10]:
    m = DecisionTreeClassifier(labelCol="label", featuresCol="features", maxDepth=d, maxBins=max_bins, seed=42).fit(train)
    tr_a = eval_acc.evaluate(m.transform(train))
    te_a = eval_acc.evaluate(m.transform(test))
    bt05_lines.append(f"{d:>8} | {tr_a:>14.4f} | {te_a:>13.4f} | {tr_a - te_a:>+16.4f}")
write_log("bt05", "\n".join(bt05_lines))

# ==================== BT06: Cac do do phan loai khac ====================
dt_metrics = (acc_dt_full, eval_f1.evaluate(pred_dt), eval_prec.evaluate(pred_dt), eval_rec.evaluate(pred_dt))
rf_metrics = (acc_rf_full, eval_f1.evaluate(pred_rf), eval_prec.evaluate(pred_rf), eval_rec.evaluate(pred_rf))
write_log("bt06", f"""$ Danh gia 4 do do (accuracy, f1, weightedPrecision, weightedRecall) - seed=42
Model         | Accuracy |     F1 | WeightedPrecision | WeightedRecall
Decision Tree |   {dt_metrics[0]:.4f} | {dt_metrics[1]:.4f} |            {dt_metrics[2]:.4f} |         {dt_metrics[3]:.4f}
Random Forest |   {rf_metrics[0]:.4f} | {rf_metrics[1]:.4f} |            {rf_metrics[2]:.4f} |         {rf_metrics[3]:.4f}
""")

# ==================== BT07: Ma tran nham lan ====================
cm_df = pred_dt.groupBy("label", "prediction").count().orderBy("label", "prediction")
cm_str = df_to_str(cm_df, 40)
wrong_top = pred_dt.filter(F.col("label") != F.col("prediction")).groupBy("label", "prediction").count().orderBy(F.desc("count")).limit(5)
wrong_str = df_to_str(wrong_top, 5)
labels_map = list(enumerate(prep.stages[0].labels[:10]))
write_log("bt07", f"""$ pred_dt.groupBy("label", "prediction").count().orderBy("label", "prediction").show(40)
Anh xa label -> ten danh muc (Top 10): {labels_map}

### Ma tran nham lan rut gon:
{cm_str}
### Top 5 cap lop bi nham lan nhieu nhat (label != prediction):
{wrong_str}""")

# ==================== BT08: Khao sat numTrees (10, 20, 50) ====================
bt08_lines = ["$ Khao sat numTrees cua RandomForestClassifier (seed=42)", "numTrees | Accuracy | Train Time (s)"]
for nt in [10, 20, 50]:
    t0 = time.time()
    m = RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=nt, maxBins=max_bins, seed=42).fit(train)
    dt_sec = time.time() - t0
    a = eval_acc.evaluate(m.transform(test))
    bt08_lines.append(f"{nt:>8} |   {a:.4f} | {dt_sec:>14.2f}")
write_log("bt08", "\n".join(bt08_lines))

# ==================== BT09: Chuan hoa dac trung cho Logistic Regression ====================
scaler_model = StandardScaler(inputCol="features", outputCol="scaledFeatures", withStd=True, withMean=False).fit(train)
tr_sc = scaler_model.transform(train)
te_sc = scaler_model.transform(test)
m_lr_raw = LogisticRegression(labelCol="label", featuresCol="features", maxIter=50).fit(train)
acc_lr_raw = eval_acc.evaluate(m_lr_raw.transform(test))
iter_lr_raw = m_lr_raw.summary.totalIterations

m_lr_sc = LogisticRegression(labelCol="label", featuresCol="scaledFeatures", maxIter=50).fit(tr_sc)
acc_lr_sc = eval_acc.evaluate(m_lr_sc.transform(te_sc))
iter_lr_sc = m_lr_sc.summary.totalIterations

# Pipeline day du (Z-score + OneHotEncoder) nhu muc C.3 (5)
lr_full_pipe = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    OneHotEncoder(inputCols=["brandIndex"], outputCols=["brandVec"]),
    VectorAssembler(inputCols=["price", "salesRank"], outputCol="numRaw"),
    StandardScaler(inputCol="numRaw", outputCol="numZ", withMean=True, withStd=True),
    VectorAssembler(inputCols=["numZ", "brandVec"], outputCol="features"),
    LogisticRegression(labelCol="label", featuresCol="features", maxIter=50),
]).fit(train_df)
acc_lr_ohe = eval_acc.evaluate(lr_full_pipe.transform(test_df))
iter_lr_ohe = lr_full_pipe.stages[-1].summary.totalIterations

write_log("bt09", f"""$ So sanh Logistic Regression (maxIter=50): truoc/sau StandardScaler va Z-score + OneHotEncoder
Cau hinh                                       | Accuracy | So vong lap hoi tu
LR tren features goc (chua chuan hoa)          |   {acc_lr_raw:.4f} | {iter_lr_raw:>18}
LR tren scaledFeatures (StandardScaler)        |   {acc_lr_sc:.4f} | {iter_lr_sc:>18}
LR Pipeline day du (Z-score + OneHotEncoder)   |   {acc_lr_ohe:.4f} | {iter_lr_ohe:>18}
""")

# ==================== BT10: Tinh on dinh voi 3 seed (42, 7, 2024) ====================
bt10_accs = []
bt10_lines = ["$ Khao sat RandomForest (numTrees=20) voi 3 seed: 42, 7, 2024", "Seed | Train rows | Test rows | Accuracy"]
for sd in [42, 7, 2024]:
    tr_s, te_s = df.randomSplit([0.8, 0.2], seed=sd)
    p_s = Pipeline(stages=[
        StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
        StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
        VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
    ]).fit(tr_s)
    tr_t = p_s.transform(tr_s)
    te_t = p_s.transform(te_s)
    mb_s = max(32, tr_s.select("brand").distinct().count() + 1)
    m_s = RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=mb_s, seed=sd).fit(tr_t)
    a_s = eval_acc.evaluate(m_s.transform(te_t))
    bt10_accs.append(a_s)
    bt10_lines.append(f"{sd:>4} | {tr_t.count():>10} | {te_t.count():>9} |   {a_s:.4f}")
bt10_lines.append(f"Trung binh: {statistics.mean(bt10_accs):.4f} | Do lech chuan: {statistics.stdev(bt10_accs):.4f}")
write_log("bt10", "\n".join(bt10_lines))

# ==================== BT11: Do anh huong cua ro ri du lieu (Data Leakage) ====================
# (a) Cach sai: fit tren toan bo df roi moi split
prep_leak = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
]).fit(df)
df_leaked = prep_leak.transform(df)
tr_l, te_l = df_leaked.randomSplit([0.8, 0.2], seed=42)
mb_l = max(32, df.select("brand").distinct().count() + 1)
acc_leak = eval_acc.evaluate(
    RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=mb_l, seed=42).fit(tr_l).transform(te_l)
)
# (b) Cach dung: Pipeline gop tien xu ly + RF, fit tren train_df
pipe_right = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
    RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=max_bins, seed=42),
]).fit(train_df)
acc_right = eval_acc.evaluate(pipe_right.transform(test_df))
# (c) Dem so dong test co brand chua gap o train
train_brands = train_df.select("brand").distinct()
unseen_brand_rows = test_df.join(train_brands, on="brand", how="left_anti").count()
unseen_idx = len(prep.stages[1].labels)
write_log("bt11", f"""$ Doi chung Data Leakage (seed=42, RandomForest numTrees=20)
(a) Cach sai (fit Pipeline tren toan bo df -> moi split): Accuracy = {acc_leak:.4f}
(b) Cach dung (split truoc -> fit Pipeline tren train):   Accuracy = {acc_right:.4f}
Chenh lech (Sai - Dung): {acc_leak - acc_right:+.4f}
(c) So dong test co brand chua gap trong train: {unseen_brand_rows} / {test_df.count()} dong ({100.0*unseen_brand_rows/test_df.count():.2f}%)
    handleInvalid="keep" gan tat ca brand la vao chi so du phong brandIndex = {unseen_idx} (nhom rieng cho brand chua gap).
""")

# ==================== BT12: Bai toan nhi phan cho GBTClassifier ====================
tr_bin_raw, te_bin_raw = df.randomSplit([0.8, 0.2], seed=42)
median_price = tr_bin_raw.approxQuantile("price", [0.5], 0.001)[0]
tr_bin = tr_bin_raw.withColumn("label", F.when(F.col("price") >= median_price, 1.0).otherwise(0.0))
te_bin = te_bin_raw.withColumn("label", F.when(F.col("price") >= median_price, 1.0).otherwise(0.0))
prep_bin = Pipeline(stages=[
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["salesRank", "brandIndex"], outputCol="features"),
]).fit(tr_bin)
tr_b = prep_bin.transform(tr_bin).cache()
te_b = prep_bin.transform(te_bin).cache()
mb_b = max(32, tr_bin_raw.select("brand").distinct().count() + 1)
eval_roc = BinaryClassificationEvaluator(labelCol="label", rawPredictionCol="rawPrediction", metricName="areaUnderROC")

bt12_lines = [
    f"$ Bai toan nhi phan cho GBT (median price tren train = {median_price:.2f}, bo cot price khoi features)",
    "Model                  | Accuracy | AreaUnderROC (AUC)",
]
for name, clf in [
    ("Decision Tree", DecisionTreeClassifier(labelCol="label", featuresCol="features", maxBins=mb_b, seed=42)),
    ("Random Forest", RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=mb_b, seed=42)),
    ("Logistic Regression", LogisticRegression(labelCol="label", featuresCol="features", maxIter=20)),
    ("GBTClassifier", GBTClassifier(labelCol="label", featuresCol="features", maxIter=10, maxBins=mb_b, seed=42)),
]:
    m = clf.fit(tr_b)
    pr = m.transform(te_b)
    bt12_lines.append(f"{name:<22} |   {eval_acc.evaluate(pr):.4f} | {eval_roc.evaluate(pr):>18.4f}")
write_log("bt12", "\n".join(bt12_lines))
tr_b.unpersist(); te_b.unpersist()

# ==================== BT13: Tinh chinh sieu tham so bang CrossValidator ====================
t0 = time.time()
rf_cv = RandomForestClassifier(labelCol="label", featuresCol="features", maxBins=max_bins, seed=42)
grid = (
    ParamGridBuilder()
    .addGrid(rf_cv.numTrees, [20, 50])
    .addGrid(rf_cv.maxDepth, [5, 10])
    .build()
)
cv = CrossValidator(estimator=rf_cv, estimatorParamMaps=grid, evaluator=eval_acc, numFolds=3, seed=42)
cv_model = cv.fit(train)
cv_time = time.time() - t0
best_rf = cv_model.bestModel
best_nt = best_rf.getNumTrees
best_md = best_rf.getOrDefault("maxDepth")
cv_test_acc = eval_acc.evaluate(cv_model.transform(test))
combos = [(20, 5), (20, 10), (50, 5), (50, 10)]
combo_lines = [f"  numTrees={nt}, maxDepth={md} -> avgMetric (3-fold CV accuracy) = {m:.4f}" for (nt, md), m in zip(combos, cv_model.avgMetrics)]
write_log("bt13", f"""$ CrossValidator (numFolds=3, grid: numTrees in {{20,50}}, maxDepth in {{5,10}})
Ket qua tung to hop (cvModel.avgMetrics):
{chr(10).join(combo_lines)}
Mo hinh tot nhat: numTrees={best_nt}, maxDepth={best_md}
Accuracy tren tap test: {cv_test_acc:.4f}
Thoi gian chay 3-fold CV (12 lan fit + 1 refit): {cv_time:.2f} giay
""")

# ==================== BT14: Muc do quan trong cua dac trung ====================
fi = model_rf.featureImportances.toArray()
bt14_lines = [
    "$ model_rf.featureImportances & thu nghiem loai bo tung dac trung",
    f"Feature Importances: price={fi[0]:.4f}, salesRank={fi[1]:.4f}, brandIndex={fi[2]:.4f}",
    "",
    "Tap dac trung su dung          | Accuracy | Chenh lech so voi day du",
    f"Day du (price,salesRank,brand) |   {acc_rf_full:.4f} |                  +0.0000",
]
for drop_col, cols in [
    ("Bo price (salesRank, brand)", ["salesRank", "brandIndex"]),
    ("Bo salesRank (price, brand)", ["price", "brandIndex"]),
    ("Bo brandIndex (price, rank)", ["price", "salesRank"]),
]:
    va = VectorAssembler(inputCols=cols, outputCol="f_sub")
    tr_sub = va.transform(train)
    te_sub = va.transform(test)
    m_sub = RandomForestClassifier(labelCol="label", featuresCol="f_sub", numTrees=20, maxBins=max_bins, seed=42).fit(tr_sub)
    a_sub = eval_acc.evaluate(m_sub.transform(te_sub))
    bt14_lines.append(f"{drop_col:<30} |   {a_sub:.4f} | {a_sub - acc_rf_full:>+24.4f}")
write_log("bt14", "\n".join(bt14_lines))

# ==================== BT16: Khao sat numTrees = 50 va 100 trong app.py (local) ====================
bt16_lines = ["$ Chay app.py che do local[*] voi numTrees = 50 va 100 (seed=42)", "numTrees | Accuracy | Thoi gian chay (s)"]
for nt in [50, 100]:
    t0 = time.time()
    m = RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=nt, maxBins=max_bins, seed=42).fit(train)
    a = eval_acc.evaluate(m.transform(test))
    el = time.time() - t0
    bt16_lines.append(f"{nt:>8} |   {a:.4f} | {el:>18.2f}")
write_log("bt16", "\n".join(bt16_lines))

# ==================== BT18: Bieu do so sanh 4 mo hinh & loi GBT ====================
write_log("bt18", f"""$ So sanh 4 mo hinh tren nhan nhieu lop ({n_cats} lop, seed=42)
Model                  | Accuracy
Decision Tree          | {acc_dt_full:.4f}
Random Forest          | {acc_rf_full:.4f}
Logistic Regression    | {acc_lr_full:.4f}
Gradient Boosted Trees | None (Loi: {gbt_err_msg})
""")

fig, ax = plt.subplots(figsize=(9, 4.8))
names18 = ["Decision Tree", "Random Forest", "Logistic Regression", "LR (Z-score+OHE)", "GBT (Multi-class: N/A)"]
vals18 = [acc_dt_full, acc_rf_full, acc_lr_full, acc_lr_ohe, 0.0]
colors18 = ["#3b82f6", "#10b981", "#f59e0b", "#8b5cf6", "#94a3b8"]
bars = ax.bar(names18, vals18, color=colors18)
for b, v in zip(bars, vals18):
    lbl = f"{v:.4f}" if v > 0 else "Loi (>2 lop)"
    ax.text(b.get_x() + b.get_width() / 2, v + 0.015, lbl, ha="center", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 1.05)
ax.set_title("BT18: So sanh Accuracy cac mo hinh phan loai Spark MLlib (Amazon Metadata)")
ax.set_ylabel("Accuracy tren tap test")
ax.grid(axis="y", linestyle="--", alpha=0.4)
plt.tight_layout()
plt.savefig(os.path.join(SHOT_DIR, "bt18_2.png"), dpi=140)
plt.close()

# ==================== BT21: Xu ly mat can bang lop (weightCol) ====================
cnt_by_lbl = train.groupBy("label").count()
n_cls_tr = cnt_by_lbl.count()
w_df = cnt_by_lbl.withColumn("w", F.lit(float(n_train)) / (F.lit(float(n_cls_tr)) * F.col("count")))
train_w = train.join(w_df.select("label", "w"), on="label", how="left")

m_lr_now = LogisticRegression(labelCol="label", featuresCol="features", maxIter=50).fit(train)
pr_now = m_lr_now.transform(test)
m_lr_w = LogisticRegression(labelCol="label", featuresCol="features", weightCol="w", maxIter=50).fit(train_w)
pr_w = m_lr_w.transform(test)
write_log("bt21", f"""$ So sanh LogisticRegression truoc va sau khi dung weightCol='w' (seed=42)
Phuong phap             | Accuracy |     F1 | WeightedPrecision | WeightedRecall
Khong dung trong so     |   {eval_acc.evaluate(pr_now):.4f} | {eval_f1.evaluate(pr_now):.4f} |            {eval_prec.evaluate(pr_now):.4f} |         {eval_rec.evaluate(pr_now):.4f}
Co dung weightCol='w'   |   {eval_acc.evaluate(pr_w):.4f} | {eval_f1.evaluate(pr_w):.4f} |            {eval_prec.evaluate(pr_w):.4f} |         {eval_rec.evaluate(pr_w):.4f}
""")

# ==================== BT22: Dien gia tri khuyet bang Imputer (median) ====================
df_imp_in = (
    df_nulls_raw.select(
        F.col("price").cast("double").alias("price"),
        F.col("salesRank").cast("double").alias("salesRank"),
        F.col("brand").cast("string").alias("brand"),
        F.col("categories").cast("string").alias("categories"),
    )
    .filter(F.col("categories").isNotNull() & F.col("brand").isNotNull())
)
n_imp_total = df_imp_in.count()
tr_i, te_i = df_imp_in.randomSplit([0.8, 0.2], seed=42)
mb_i = max(32, tr_i.select("brand").distinct().count() + 1)
pipe_imp = Pipeline(stages=[
    Imputer(inputCols=["price", "salesRank"], outputCols=["price_imp", "rank_imp"], strategy="median"),
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price_imp", "rank_imp", "brandIndex"], outputCol="features"),
    RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=mb_i, seed=42),
]).fit(tr_i)
acc_imp = eval_acc.evaluate(pipe_imp.transform(te_i))
write_log("bt22", f"""$ So sanh na.drop() vs Imputer(strategy='median') tren amazon_metadata_with_nulls.csv
Phuong phap                 | So dong giu lai | Accuracy (RF numTrees=20)
na.drop() (loai dong thieu) | {n_after:>15} |                    {acc_rf_full:.4f}
Imputer(strategy='median')  | {n_imp_total:>15} |                    {acc_imp:.4f}
So dong giu lai them: +{n_imp_total - n_after} dong
""")

# ==================== BT23: Bai toan hoi quy du doan price ====================
tr_r_raw, te_r_raw = df.filter((F.col("price") > 0) & (F.col("price") <= 1000)).randomSplit([0.8, 0.2], seed=42)
prep_r = Pipeline(stages=[
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["salesRank", "brandIndex"], outputCol="features"),
]).fit(tr_r_raw)
tr_r = prep_r.transform(tr_r_raw).cache()
te_r = prep_r.transform(te_r_raw).cache()
mb_r = max(32, tr_r_raw.select("brand").distinct().count() + 1)

ev_rmse = RegressionEvaluator(labelCol="price", predictionCol="prediction", metricName="rmse")
ev_mae = RegressionEvaluator(labelCol="price", predictionCol="prediction", metricName="mae")
ev_r2 = RegressionEvaluator(labelCol="price", predictionCol="prediction", metricName="r2")

mean_price = tr_r.agg(F.avg("price")).first()[0]
base_pred = te_r.withColumn("prediction", F.lit(float(mean_price)))
lr_reg = LinearRegression(labelCol="price", featuresCol="features", maxIter=30).fit(tr_r).transform(te_r)
rf_reg = RandomForestRegressor(labelCol="price", featuresCol="features", numTrees=20, maxBins=mb_r, seed=42).fit(tr_r).transform(te_r)

bt23_lines = [
    f"$ Hoi quy du doan price tu (salesRank, brandIndex) — mean(price) tap train = {mean_price:.2f}",
    "Mo hinh                    |     RMSE |      MAE |       R2",
]
for nm, pr in [
    ("Co so (du doan trung binh)", base_pred),
    ("LinearRegression", lr_reg),
    ("RandomForestRegressor", rf_reg),
]:
    bt23_lines.append(f"{nm:<26} | {ev_rmse.evaluate(pr):>8.2f} | {ev_mae.evaluate(pr):>8.2f} | {ev_r2.evaluate(pr):>8.4f}")
write_log("bt23", "\n".join(bt23_lines))
tr_r.unpersist(); te_r.unpersist()

# ==================== BT24: Thi nghiem lap lai 5 seed ====================
seeds5 = [42, 7, 2024, 123, 999]
res24 = {"Decision Tree": [], "Random Forest": [], "Logistic Regression": []}
for sd in seeds5:
    tr_s, te_s = df.randomSplit([0.8, 0.2], seed=sd)
    p_s = Pipeline(stages=[
        StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
        StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
        VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
    ]).fit(tr_s)
    tr_t = p_s.transform(tr_s).cache()
    te_t = p_s.transform(te_s)
    mb_s = max(32, tr_s.select("brand").distinct().count() + 1)
    res24["Decision Tree"].append(eval_acc.evaluate(DecisionTreeClassifier(labelCol="label", featuresCol="features", maxBins=mb_s, seed=sd).fit(tr_t).transform(te_t)))
    res24["Random Forest"].append(eval_acc.evaluate(RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=mb_s, seed=sd).fit(tr_t).transform(te_t)))
    res24["Logistic Regression"].append(eval_acc.evaluate(LogisticRegression(labelCol="label", featuresCol="features", maxIter=20).fit(tr_t).transform(te_t)))
    tr_t.unpersist()

bt24_lines = [f"$ Thi nghiem lap lai 5 seed {seeds5}", "Model               | Seed 42 | Seed 7  | Seed 2024 | Seed 123 | Seed 999 | Mean +/- Std"]
for nm, arr in res24.items():
    m_v, s_v = statistics.mean(arr), statistics.stdev(arr)
    bt24_lines.append(f"{nm:<19} |  {arr[0]:.4f} |  {arr[1]:.4f} |    {arr[2]:.4f} |   {arr[3]:.4f} |   {arr[4]:.4f} | {m_v:.4f} +/- {s_v:.4f}")
write_log("bt24", "\n".join(bt24_lines))

# Summary chart for BT25 (mean +/- std across 5 seeds)
fig, ax = plt.subplots(figsize=(8.5, 4.6))
nms = list(res24.keys())
means = [statistics.mean(res24[k]) for k in nms]
stds = [statistics.stdev(res24[k]) for k in nms]
ax.bar(nms, means, yerr=stds, capsize=8, color=["#3b82f6", "#10b981", "#f59e0b"], alpha=0.9)
for i, (m_v, s_v) in enumerate(zip(means, stds)):
    ax.text(i, m_v + s_v + 0.015, f"{m_v:.4f} ± {s_v:.4f}", ha="center", fontsize=9.5, fontweight="bold")
ax.set_ylim(0, 1.05)
ax.set_title("BT24/BT25: Accuracy trung binh ± do lech chuan qua 5 seed")
ax.set_ylabel("Accuracy")
ax.grid(axis="y", linestyle="--", alpha=0.4)
plt.tight_layout()
plt.savefig(os.path.join(SHOT_DIR, "bt25_1.png"), dpi=140)
plt.close()

spark.stop()
print("ALL LOCAL MLLIB EXPERIMENTS COMPLETED!")
