#!/usr/bin/env python3
"""BT15: Chay RandomForest (numTrees=50, seed=42, train.cache()) 3 lan o local[*] hoac cluster."""
import sys
import time
from pyspark.sql import SparkSession
from pyspark.sql import functions as F
from pyspark.ml import Pipeline
from pyspark.ml.feature import StringIndexer, VectorAssembler
from pyspark.ml.classification import RandomForestClassifier
from pyspark.ml.evaluation import MulticlassClassificationEvaluator

master_url = sys.argv[1]
builder = SparkSession.builder.appName(f"BT15_Bench_{master_url}").master(master_url)
if master_url.startswith("spark://"):
    builder = builder.config("spark.executor.memory", "2g").config("spark.executor.cores", "2")
spark = builder.getOrCreate()
spark.sparkContext.setLogLevel("ERROR")

df = (
    spark.read.option("header", True).option("inferSchema", True)
    .csv("file:///opt/spark/data/amazon_metadata.csv")
    .select(
        F.col("price").cast("double").alias("price"),
        F.col("salesRank").cast("double").alias("salesRank"),
        F.col("brand").cast("string").alias("brand"),
        F.col("categories").cast("string").alias("categories"),
    )
    .na.drop()
)
train_df, test_df = df.randomSplit([0.8, 0.2], seed=42)
prep = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
]).fit(train_df)
train = prep.transform(train_df).select("features", "label").cache()
train.count()  # materialize cache
test = prep.transform(test_df).select("features", "label")
max_bins = max(32, train_df.select("brand").distinct().count() + 1)
evaluator = MulticlassClassificationEvaluator(labelCol="label", metricName="accuracy")

times = []
for run_idx in range(1, 4):
    t0 = time.time()
    m = RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=50, maxBins=max_bins, seed=42).fit(train)
    acc = evaluator.evaluate(m.transform(test))
    el = time.time() - t0
    times.append(el)
    print(f"[{master_url}] Run {run_idx}: time={el:.2f}s | accuracy={acc:.4f}")

print(f"[{master_url}] Average time (3 runs): {sum(times)/len(times):.2f}s")
spark.stop()
