#!/usr/bin/env python3
"""BT17 (2/2): Nap lai mo hinh RandomForestClassificationModel tu /tmp/rf_model va du doan 10 dong dau tap test."""
from pyspark.sql import SparkSession
from pyspark.ml.classification import RandomForestClassificationModel
from pyspark.ml.evaluation import MulticlassClassificationEvaluator

spark = SparkSession.builder.appName("BT17_LoadModel").master("local[*]").getOrCreate()
spark.sparkContext.setLogLevel("ERROR")

model = RandomForestClassificationModel.load("file:///tmp/rf_model")
test = spark.read.parquet("file:///tmp/bt17_test.parquet")
pred = model.transform(test)
print("Du doan 10 dong dau tien cua tap test:")
pred.select("label", "prediction").show(10, truncate=False)
acc = MulticlassClassificationEvaluator(labelCol="label", metricName="accuracy").evaluate(pred)
print(f"Accuracy sau khi nap lai mo hinh: {acc:.4f}")
spark.stop()
