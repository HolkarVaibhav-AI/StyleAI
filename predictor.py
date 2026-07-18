# predictor.py
# Placeholder prediction engine for ShopIQ
# Replace the logic inside each function with your real ML model later.

import random
from datetime import datetime


def predict_cloth(platform: str, params: dict) -> dict:
    """
    Predicts best cloth product based on user parameters.
    Params vary by platform:
      - Amazon/Flipkart: price_range, gender, size, occasion, color_pref, brand_pref
    Returns: dict with suggestion, reasoning, score
    """
    price     = params.get("price_range", "500-2000")
    gender    = params.get("gender", "female")
    size      = params.get("size", "M")
    occasion  = params.get("occasion", "casual")
    color     = params.get("color_pref", "neutral")
    brand     = params.get("brand_pref", "any")

    # --- Placeholder rule-based logic (replace with ML model) ---
    suggestions = {
        ("female", "casual"):  "Women's Cotton Floral Kurta",
        ("female", "formal"):  "Women's Formal Blazer Set",
        ("female", "wedding"): "Women's Designer Lehenga",
        ("male",   "casual"):  "Men's Regular Fit T-Shirt",
        ("male",   "formal"):  "Men's Slim Fit Formal Shirt",
        ("male",   "wedding"): "Men's Sherwani Set",
    }
    key = (gender.lower(), occasion.lower())
    product = suggestions.get(key, "Unisex Casual Coord Set")

    if brand.lower() not in ("any", ""):
        product = f"{brand} {product}"

    score = random.randint(82, 97)
    return {
        "product":   product,
        "platform":  platform,
        "price":     price,
        "size":      size,
        "score":     score,
        "reason":    f"Based on {gender} body profile, {occasion} occasion, size {size}, and {color} colour preference.",
        "predicted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def predict_footwear(platform: str, params: dict) -> dict:
    """
    Predicts best footwear product.
    Params: price_range, gender, shoe_size, foot_type, use_case, brand_pref
    """
    price     = params.get("price_range", "500-3000")
    gender    = params.get("gender", "female")
    shoe_size = params.get("shoe_size", "7")
    foot_type = params.get("foot_type", "normal")
    use_case  = params.get("use_case", "daily")
    brand     = params.get("brand_pref", "any")

    suggestions = {
        ("female", "daily"):   "Women's Comfort Walking Flats",
        ("female", "formal"):  "Women's Block Heel Pumps",
        ("female", "sports"):  "Women's Running Sneakers",
        ("male",   "daily"):   "Men's Casual Loafers",
        ("male",   "formal"):  "Men's Leather Derby Shoes",
        ("male",   "sports"):  "Men's Performance Sports Shoes",
    }
    key = (gender.lower(), use_case.lower())
    product = suggestions.get(key, "Unisex Slip-On Sneakers")

    if brand.lower() not in ("any", ""):
        product = f"{brand} {product}"

    score = random.randint(80, 96)
    return {
        "product":   product,
        "platform":  platform,
        "price":     price,
        "shoe_size": shoe_size,
        "foot_type": foot_type,
        "score":     score,
        "reason":    f"Selected for {use_case} use, size {shoe_size}, {foot_type} foot type on {platform}.",
        "predicted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def predict_cosmetics(platform: str, params: dict) -> dict:
    """
    Predicts best cosmetics product.
    Params: price_range, skin_type, skin_tone, concern, product_type, brand_pref
    """
    price        = params.get("price_range", "300-2000")
    skin_type    = params.get("skin_type", "normal")
    skin_tone    = params.get("skin_tone", "medium")
    concern      = params.get("concern", "hydration")
    product_type = params.get("product_type", "moisturiser")
    brand        = params.get("brand_pref", "any")

    suggestions = {
        ("oily",   "acne"):       "Salicylic Acid Face Wash + Niacinamide Serum",
        ("oily",   "hydration"):  "Oil-Free Gel Moisturiser",
        ("dry",    "hydration"):  "Hyaluronic Acid Cream Moisturiser",
        ("dry",    "anti-aging"): "Retinol Night Cream",
        ("normal", "brightening"):"Vitamin C Face Serum",
        ("normal", "hydration"):  "Daily Hydrating Moisturiser",
        ("sensitive","redness"):  "Centella Asiatica Soothing Cream",
        ("combination","pores"):  "Clay Pore-Minimising Mask",
    }
    key = (skin_type.lower(), concern.lower())
    product = suggestions.get(key, f"{product_type.title()} for {skin_tone} skin")

    if brand.lower() not in ("any", ""):
        product = f"{brand} {product}"

    score = random.randint(83, 98)
    return {
        "product":     product,
        "platform":    platform,
        "price":       price,
        "skin_type":   skin_type,
        "skin_tone":   skin_tone,
        "concern":     concern,
        "score":       score,
        "reason":      f"Matched for {skin_type} skin, {concern} concern, {skin_tone} tone on {platform}.",
        "predicted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def predict(category: str, platform: str, params: dict) -> dict:
    """
    Master entry point — routes to correct predictor.
    category: 'cloth' | 'footwear' | 'cosmetics'
    platform: 'amazon' | 'flipkart' | 'nykaa'
    params:   dict of form inputs
    """
    category = category.lower().strip()
    platform = platform.lower().strip()

    if category == "cloth":
        return predict_cloth(platform, params)
    elif category == "footwear":
        return predict_footwear(platform, params)
    elif category == "cosmetics":
        return predict_cosmetics(platform, params)
    else:
        return {
            "product":  "Unknown category",
            "platform": platform,
            "score":    0,
            "reason":   "Category not recognised.",
            "predicted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
