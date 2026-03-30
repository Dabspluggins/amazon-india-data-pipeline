"""
Amazon India Product & Reviews ETL Pipeline
============================================
Author  : Enyinnaya Daberechi
Dataset : Amazon.xlsx — 1,465 rows, 16 columns
Output  : SQLite database + cleaned CSVs + pipeline log
"""

import pandas as pd
import numpy as np
import sqlite3
import re
import os
import logging
from datetime import datetime

# ── Paths ─────────────────────────────────────────────────────────────────────
INPUT_FILE  = "/sessions/modest-keen-allen/mnt/Desktop/My Excel jobs/amazon.xlsx"
OUTPUT_DIR  = "/sessions/modest-keen-allen/mnt/Desktop/Amazon_DE"
DB_PATH     = "/sessions/modest-keen-allen/amazon_pipeline.db"
LOG_PATH    = f"{OUTPUT_DIR}/logs/pipeline_run.log"

os.makedirs(f"{OUTPUT_DIR}/output", exist_ok=True)
os.makedirs(f"{OUTPUT_DIR}/logs",   exist_ok=True)

# ── Logger ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(LOG_PATH),
        logging.StreamHandler()
    ]
)
log = logging.getLogger("amazon_pipeline")

# ══════════════════════════════════════════════════════════════════════════════
# STAGE 1 — EXTRACT
# ══════════════════════════════════════════════════════════════════════════════
def extract():
    log.info("=" * 60)
    log.info("STAGE 1 — EXTRACT")
    log.info("=" * 60)
    log.info(f"Source: {INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE, sheet_name='amazon Proposed')

    log.info(f"Raw rows extracted   : {len(df):,}")
    log.info(f"Columns              : {len(df.columns)}")
    log.info(f"Duplicate product_ids: {df['product_id'].duplicated().sum()}")
    log.info(f"Null values          : {df.isnull().sum().sum()}")

    return df


# ══════════════════════════════════════════════════════════════════════════════
# STAGE 2 — TRANSFORM
# ══════════════════════════════════════════════════════════════════════════════
def clean_price(val):
    """Strip corrupted ₹ prefix and Indian comma formatting, return float."""
    if pd.isna(val):
        return np.nan
    s = str(val)
    # Remove any prefix up to and including the last non-digit/non-dot char before numbers
    s = re.sub(r'^[^\d]+', '', s)   # strip leading non-digits (incl. â‚¹)
    s = s.replace(',', '')           # remove commas
    try:
        return float(s)
    except ValueError:
        return np.nan

def clean_rating_count(val):
    """Handle Indian number format strings like '1,79,691' and nulls."""
    if pd.isna(val):
        return np.nan
    s = str(val).replace(',', '').strip()
    try:
        return int(float(s))
    except ValueError:
        return np.nan

def validate_url(url):
    """Simple URL format check."""
    if pd.isna(url):
        return False
    pattern = r'^https?://[^\s/$.?#].[^\s]*$'
    return bool(re.match(pattern, str(url)))

def transform(df):
    log.info("=" * 60)
    log.info("STAGE 2 — TRANSFORM (8 steps)")
    log.info("=" * 60)

    # ── Step 1: Fix price columns ─────────────────────────────────────────────
    log.info("Step 1 | Cleaning price columns (strip ₹, remove commas, cast to float)...")
    df['discounted_price_clean'] = df['discounted_price'].apply(clean_price)
    df['actual_price_clean']     = df['actual_price'].apply(clean_price)

    price_nulls_disc = df['discounted_price_clean'].isna().sum()
    price_nulls_act  = df['actual_price_clean'].isna().sum()
    log.info(f"  discounted_price: {len(df) - price_nulls_disc:,} valid | {price_nulls_disc} failed")
    log.info(f"  actual_price    : {len(df) - price_nulls_act:,} valid | {price_nulls_act} failed")
    log.info(f"  Sample cleaned  : {df['discounted_price_clean'].head(3).tolist()}")

    # ── Step 2: Convert discount % from decimal to percentage ─────────────────
    log.info("Step 2 | Converting discount_percentage from decimal to % (×100)...")
    df['discount_pct'] = (df['discount_percentage'] * 100).round(1)
    log.info(f"  Range: {df['discount_pct'].min()}% – {df['discount_pct'].max()}%")
    log.info(f"  Mean discount: {df['discount_pct'].mean():.1f}%")

    # ── Step 3: Fix rating_count ───────────────────────────────────────────────
    log.info("Step 3 | Cleaning rating_count (Indian number format + nulls)...")
    df['rating_count_clean'] = df['rating_count'].apply(clean_rating_count)
    median_rc = df['rating_count_clean'].median()
    df['rating_count_clean'] = df['rating_count_clean'].fillna(median_rc).astype(int)
    log.info(f"  Nulls filled with median: {int(median_rc):,}")
    log.info(f"  Max rating count: {df['rating_count_clean'].max():,}")
    log.info(f"  Min rating count: {df['rating_count_clean'].min():,}")

    # ── Step 4: Cast rating to float ──────────────────────────────────────────
    log.info("Step 4 | Standardising rating column to float...")
    df['rating_clean'] = pd.to_numeric(df['rating'], errors='coerce')
    invalid_ratings = df['rating_clean'].isna().sum()
    log.info(f"  Rating range: {df['rating_clean'].min()} – {df['rating_clean'].max()}")
    log.info(f"  Invalid ratings found: {invalid_ratings}")

    # ── Step 5: Split category hierarchy ─────────────────────────────────────
    log.info("Step 5 | Splitting pipe-delimited category hierarchy into 4 columns...")
    cat_split = df['category'].str.split('|', expand=True)
    df['main_category']    = cat_split[0].str.strip() if 0 in cat_split else ''
    df['sub_category']     = cat_split[1].str.strip() if 1 in cat_split else ''
    df['product_type']     = cat_split[2].str.strip() if 2 in cat_split else ''
    df['product_subtype']  = cat_split[3].str.strip() if 3 in cat_split else ''

    top_cats = df['main_category'].value_counts().head(5)
    log.info(f"  Top 5 main categories:")
    for cat, cnt in top_cats.items():
        log.info(f"    {cat}: {cnt:,} products")

    # ── Step 6: Extract product summary from about_product ───────────────────
    log.info("Step 6 | Extracting first feature bullet from about_product...")
    df['product_summary'] = df['about_product'].str.split('|').str[0].str.strip()
    df['feature_count']   = df['about_product'].str.count(r'\|') + 1
    log.info(f"  Avg features per product: {df['feature_count'].mean():.1f}")

    # ── Step 7: Validate URLs ─────────────────────────────────────────────────
    log.info("Step 7 | Validating URL fields...")
    df['img_link_valid']     = df['img_link'].apply(validate_url)
    df['product_link_valid'] = df['product_link'].apply(validate_url)
    log.info(f"  Valid img_link    : {df['img_link_valid'].sum():,} / {len(df):,}")
    log.info(f"  Valid product_link: {df['product_link_valid'].sum():,} / {len(df):,}")

    # ── Step 8: Pipeline metadata ─────────────────────────────────────────────
    log.info("Step 8 | Adding pipeline metadata columns...")
    df['pipeline_run_date'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    df['pipeline_version']  = 'v1.0'
    df['data_source']       = 'Amazon.xlsx'

    log.info(f"Transform complete. Output shape: {df.shape}")
    return df


# ══════════════════════════════════════════════════════════════════════════════
# STAGE 3 — ENTITY SEPARATION & AGGREGATIONS
# ══════════════════════════════════════════════════════════════════════════════
def build_tables(df):
    log.info("=" * 60)
    log.info("STAGE 3 — BUILD TABLES")
    log.info("=" * 60)

    # ── dim_products: one row per unique product ───────────────────────────────
    log.info("Building dim_products (one row per unique product_id)...")
    product_cols = [
        'product_id', 'product_name', 'category',
        'main_category', 'sub_category', 'product_type', 'product_subtype',
        'discounted_price_clean', 'actual_price_clean', 'discount_pct',
        'rating_clean', 'rating_count_clean',
        'product_summary', 'feature_count',
        'img_link', 'img_link_valid', 'product_link', 'product_link_valid',
        'pipeline_run_date', 'pipeline_version', 'data_source'
    ]
    dim_products = (
        df[product_cols]
        .sort_values('rating_count_clean', ascending=False)
        .drop_duplicates(subset='product_id', keep='first')
        .reset_index(drop=True)
    )
    dim_products.rename(columns={
        'discounted_price_clean': 'discounted_price',
        'actual_price_clean':     'actual_price',
        'rating_clean':           'rating',
        'rating_count_clean':     'rating_count'
    }, inplace=True)
    log.info(f"  dim_products: {len(dim_products):,} unique products")

    # ── fact_reviews: one row per review ──────────────────────────────────────
    log.info("Building fact_reviews (one row per review)...")
    review_cols = [
        'review_id', 'product_id', 'user_id', 'user_name',
        'review_title', 'review_content', 'rating_clean',
        'pipeline_run_date', 'data_source'
    ]
    fact_reviews = df[review_cols].copy()
    fact_reviews.rename(columns={'rating_clean': 'review_rating'}, inplace=True)
    fact_reviews = fact_reviews.drop_duplicates(subset='review_id').reset_index(drop=True)
    log.info(f"  fact_reviews: {len(fact_reviews):,} unique reviews")

    # ── agg_category_performance ──────────────────────────────────────────────
    log.info("Building agg_category_performance...")
    agg_cat = (
        dim_products
        .groupby('main_category')
        .agg(
            product_count      = ('product_id', 'count'),
            avg_rating         = ('rating', 'mean'),
            avg_discount_pct   = ('discount_pct', 'mean'),
            avg_discounted_price = ('discounted_price', 'mean'),
            avg_actual_price   = ('actual_price', 'mean'),
            total_reviews      = ('rating_count', 'sum'),
            max_rating         = ('rating', 'max'),
            min_rating         = ('rating', 'min'),
        )
        .round(2)
        .sort_values('product_count', ascending=False)
        .reset_index()
    )
    log.info(f"  agg_category_performance: {len(agg_cat):,} categories")

    # ── agg_price_analysis ────────────────────────────────────────────────────
    log.info("Building agg_price_analysis...")
    agg_price = (
        dim_products
        .groupby('sub_category')
        .agg(
            product_count        = ('product_id', 'count'),
            avg_discounted_price = ('discounted_price', 'mean'),
            avg_actual_price     = ('actual_price', 'mean'),
            avg_discount_pct     = ('discount_pct', 'mean'),
            avg_rating           = ('rating', 'mean'),
            total_reviews        = ('rating_count', 'sum'),
        )
        .round(2)
        .sort_values('total_reviews', ascending=False)
        .reset_index()
    )
    log.info(f"  agg_price_analysis: {len(agg_price):,} sub-categories")

    # ── agg_discount_vs_rating ────────────────────────────────────────────────
    log.info("Building agg_discount_vs_rating correlation table...")
    dim_products['discount_band'] = pd.cut(
        dim_products['discount_pct'],
        bins=[0, 20, 40, 60, 80, 100],
        labels=['0-20%', '21-40%', '41-60%', '61-80%', '81-100%']
    )
    agg_disc_rating = (
        dim_products
        .groupby('discount_band', observed=True)
        .agg(
            product_count = ('product_id', 'count'),
            avg_rating    = ('rating', 'mean'),
            avg_reviews   = ('rating_count', 'mean'),
        )
        .round(2)
        .reset_index()
    )
    log.info(f"  agg_discount_vs_rating: {len(agg_disc_rating)} discount bands")

    # ── agg_top_products ─────────────────────────────────────────────────────
    log.info("Building agg_top_products (top 50 by review count)...")
    agg_top = (
        dim_products
        .sort_values('rating_count', ascending=False)
        .head(50)[['product_id', 'product_name', 'main_category', 'sub_category',
                   'rating', 'rating_count', 'discounted_price', 'discount_pct']]
        .reset_index(drop=True)
    )
    agg_top['rank'] = agg_top.index + 1
    log.info(f"  agg_top_products: {len(agg_top)} products")

    return {
        'dim_products':            dim_products,
        'fact_reviews':            fact_reviews,
        'agg_category_performance': agg_cat,
        'agg_price_analysis':      agg_price,
        'agg_discount_vs_rating':  agg_disc_rating,
        'agg_top_products':        agg_top,
    }


# ══════════════════════════════════════════════════════════════════════════════
# STAGE 4 — LOAD
# ══════════════════════════════════════════════════════════════════════════════
def load(tables):
    log.info("=" * 60)
    log.info("STAGE 4 — LOAD")
    log.info("=" * 60)
    log.info(f"Target DB: {DB_PATH}")

    conn = sqlite3.connect(DB_PATH)
    for table_name, df_table in tables.items():
        df_table.to_sql(table_name, conn, if_exists='replace', index=False)
        log.info(f"  Loaded {table_name}: {len(df_table):,} rows")

    # Save cleaned CSVs
    csv_dir = f"{OUTPUT_DIR}/output"
    for table_name, df_table in tables.items():
        csv_path = f"{csv_dir}/{table_name}.csv"
        df_table.to_csv(csv_path, index=False)
        log.info(f"  CSV saved: {csv_path}")

    conn.commit()
    conn.close()
    log.info("All tables loaded successfully.")
    return True


# ══════════════════════════════════════════════════════════════════════════════
# STAGE 5 — VALIDATE
# ══════════════════════════════════════════════════════════════════════════════
def validate(tables):
    log.info("=" * 60)
    log.info("STAGE 5 — VALIDATE")
    log.info("=" * 60)

    errors = []
    dim_products = tables['dim_products']
    fact_reviews = tables['fact_reviews']

    # Check 1: No duplicate product_ids in dim_products
    dupes = dim_products['product_id'].duplicated().sum()
    if dupes == 0:
        log.info("  ✓ PASS | dim_products has no duplicate product_ids")
    else:
        log.error(f"  ✗ FAIL | {dupes} duplicate product_ids in dim_products")
        errors.append("duplicate product_ids")

    # Check 2: All prices are positive
    neg_prices = (dim_products['discounted_price'] <= 0).sum()
    if neg_prices == 0:
        log.info("  ✓ PASS | All discounted prices are positive")
    else:
        log.warning(f"  ✗ FAIL | {neg_prices} rows with non-positive discounted price")
        errors.append("non-positive prices")

    # Check 3: Ratings in valid range
    bad_ratings = ((dim_products['rating'] < 0) | (dim_products['rating'] > 5)).sum()
    if bad_ratings == 0:
        log.info("  ✓ PASS | All ratings are within 0–5 range")
    else:
        log.error(f"  ✗ FAIL | {bad_ratings} ratings outside valid range")
        errors.append("invalid ratings")

    # Check 4: Discount pct in valid range
    bad_disc = ((dim_products['discount_pct'] < 0) | (dim_products['discount_pct'] > 100)).sum()
    if bad_disc == 0:
        log.info("  ✓ PASS | All discount percentages are within 0–100%")
    else:
        log.error(f"  ✗ FAIL | {bad_disc} discount values outside valid range")
        errors.append("invalid discount pct")

    # Check 5: review_ids are unique
    dup_reviews = fact_reviews['review_id'].duplicated().sum()
    if dup_reviews == 0:
        log.info("  ✓ PASS | All review_ids are unique in fact_reviews")
    else:
        log.error(f"  ✗ FAIL | {dup_reviews} duplicate review_ids")
        errors.append("duplicate review_ids")

    # ── KPI Spot-Check ────────────────────────────────────────────────────────
    log.info("=" * 60)
    log.info("KPI SPOT-CHECK")
    log.info("=" * 60)
    log.info(f"  Total unique products     : {len(dim_products):,}")
    log.info(f"  Total reviews             : {len(fact_reviews):,}")
    log.info(f"  Avg discounted price (₹)  : {dim_products['discounted_price'].mean():,.2f}")
    log.info(f"  Avg actual price (₹)      : {dim_products['actual_price'].mean():,.2f}")
    log.info(f"  Avg discount               : {dim_products['discount_pct'].mean():.1f}%")
    log.info(f"  Avg rating                 : {dim_products['rating'].mean():.2f} / 5.0")
    log.info(f"  Total review volume        : {dim_products['rating_count'].sum():,}")
    log.info(f"  Most-reviewed product      : {dim_products.sort_values('rating_count', ascending=False).iloc[0]['product_name'][:60]}")
    log.info(f"  Top main category          : {dim_products['main_category'].value_counts().idxmax()}")
    log.info(f"  Highest-rated category avg : {tables['agg_category_performance'].sort_values('avg_rating', ascending=False).iloc[0]['main_category']} ({tables['agg_category_performance']['avg_rating'].max():.2f})")

    # Discount vs Rating insight
    disc_corr = dim_products[['discount_pct', 'rating']].corr().iloc[0, 1]
    log.info(f"  Discount vs Rating correlation: {disc_corr:.3f} ({'weak negative' if disc_corr < -0.1 else 'weak positive' if disc_corr > 0.1 else 'negligible'})")

    if errors:
        log.error(f"Pipeline completed with {len(errors)} validation error(s): {errors}")
    else:
        log.info("=" * 60)
        log.info("PIPELINE COMPLETE — ALL VALIDATIONS PASSED")
        log.info("=" * 60)

    return len(errors) == 0


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    log.info("╔══════════════════════════════════════════════════════════╗")
    log.info("║  AMAZON INDIA PRODUCT & REVIEWS ETL PIPELINE  v1.0      ║")
    log.info("║  Author: Enyinnaya Daberechi                             ║")
    log.info(f"║  Run date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}                          ║")
    log.info("╚══════════════════════════════════════════════════════════╝")

    raw       = extract()
    cleaned   = transform(raw)
    tables    = build_tables(cleaned)
    load(tables)
    validate(tables)

    log.info(f"\nOutputs saved to: {OUTPUT_DIR}")
    log.info(f"  Database : {DB_PATH}")
    log.info(f"  CSVs     : {OUTPUT_DIR}/output/")
    log.info(f"  Log      : {LOG_PATH}")
