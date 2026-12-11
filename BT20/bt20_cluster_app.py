#!/usr/bin/env python3
"""BT20: Chay toan bo quy trinh 4 mo hinh tren cum Master-Worker (2 worker) va giu UI 15s de chup :8080."""
import time
from pyspark.sql import SparkSession
from pyspark.sql import functions as F
from pyspark.ml import Pipeline
from pyspark.ml.feature import StringIndexer, VectorAssembler
from pyspark.ml.classification import (
    DecisionTreeClassifier,
    RandomForestClassifier,
    LogisticRegression,
)
from pyspark.ml.evaluation import MulticlassClassificationEvaluator

t0 = time.time()
spark = (
    SparkSession.builder
    .appName("AmazonMetadataCluster")
    .master("spark://172.30.0.10:7077")
    .config("spark.executor.memory", "2g")
    .config("spark.executor.cores", "2")
    .getOrCreate()
)
spark.sparkContext.setLogLevel("ERROR")

df = (
    spark.read.option("header", True).option("inferSchema", True)
    .csv("file:///opt/spark/data/amazon_metadata.csv")
    .select(F.col("price").cast("double"), F.col("salesRank").cast("double"), "brand", "categories")
    .na.drop()
)
train_df, test_df = df.randomSplit([0.8, 0.2], seed=42)
prep = Pipeline(stages=[
    StringIndexer(inputCol="categories", outputCol="label", handleInvalid="skip"),
    StringIndexer(inputCol="brand", outputCol="brandIndex", handleInvalid="keep"),
    VectorAssembler(inputCols=["price", "salesRank", "brandIndex"], outputCol="features"),
]).fit(train_df)
train = prep.transform(train_df).cache()
test = prep.transform(test_df)
max_bins = max(32, train_df.select("brand").distinct().count() + 1)
ev = MulticlassClassificationEvaluator(labelCol="label", metricName="accuracy")

acc_dt = ev.evaluate(DecisionTreeClassifier(labelCol="label", featuresCol="features", maxBins=max_bins, seed=42).fit(train).transform(test))
acc_rf = ev.evaluate(RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=max_bins, seed=42).fit(train).transform(test))
acc_lr = ev.evaluate(LogisticRegression(labelCol="label", featuresCol="features", maxIter=20).fit(train).transform(test))

elapsed = time.time() - t0
print(f"App Name: AmazonMetadataCluster | Master: spark://172.30.0.10:7077")
print(f"Decision Tree Accuracy:       {acc_dt:.4f}")
print(f"Random Forest Accuracy:       {acc_rf:.4f}")
print(f"Logistic Regression Accuracy: {acc_lr:.4f}")
print(f"Tong thoi gian chay tren cum: {elapsed:.2f} s")

# Hold 15s so host headless Chrome captures Master UI :8080 with Running Application
time.sleep(15)
spark.stop()
