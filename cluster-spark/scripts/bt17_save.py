#!/usr/bin/env python3
"""BT17 (1/2): Huan luyen va luu RandomForestClassificationModel ra thu muc /tmp/rf_model."""
from pyspark.sql import SparkSession
from pyspark.sql import functions as F
from pyspark.ml import Pipeline
from pyspark.ml.feature import StringIndexer, VectorAssembler
from pyspark.ml.classification import RandomForestClassifier

spark = SparkSession.builder.appName("BT17_SaveModel").master("local[*]").getOrCreate()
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
train = prep.transform(train_df).select("features", "label")
test = prep.transform(test_df).select("features", "label")
test.write.mode("overwrite").parquet("file:///tmp/bt17_test.parquet")

max_bins = max(32, train_df.select("brand").distinct().count() + 1)
model = RandomForestClassifier(labelCol="label", featuresCol="features", numTrees=20, maxBins=max_bins, seed=42).fit(train)
model.write().overwrite().save("file:///tmp/rf_model")
print("Da luu thanh cong mo hinh RandomForest tai /tmp/rf_model")
spark.stop()
