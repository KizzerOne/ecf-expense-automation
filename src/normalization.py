"""Normalization utilities for expenses (language, vendors, VAT, addresses)."""
from typing import Dict
from pathlib import Path
import json
import re


CATEGORY_EN_MAP = {
    'transportation': 'Transportation',
    'traffic': 'Transportation',
    'taxi': 'Transportation',
    '滴滴': 'Transportation',
    'didi': 'Transportation',
    'yuedao': 'Transportation',
    '悦道': 'Transportation',
    'meals': 'Meals',
    'meal': 'Meals',
    'restaurant': 'Meals',
    '餐饮': 'Meals',
    'coffee': 'Meals',
    'mobile': 'Mobile',
    'mobile fee': 'Mobile',
    'phone': 'Mobile',
}

RESTAURANT_KEYWORDS = ['餐饮', '饭', '餐馆', '餐厅', '小馆', '咖啡', 'coffee', 'restaurant']
DIDI_KEYWORDS = ['滴滴', 'didi', '上海滴滴畅行科技有限公司']
HOME_KEYWORDS = ['阳光城']


def to_english_category(raw_category: str) -> str:
    if not raw_category:
        return 'Other'
    key = raw_category.strip().lower()
    for k, v in CATEGORY_EN_MAP.items():
        if k in key:
            return v
    return 'Other'


def mask_vendor_name(vendor: str, category: str) -> str:
    if not vendor:
        return vendor
    if category == 'Meals' or any(kw in vendor for kw in RESTAURANT_KEYWORDS):
        return 'Restaurant'
    if any(kw in vendor for kw in DIDI_KEYWORDS):
        return 'DiDi'
    return vendor


def split_didi_vat(expense: Dict) -> Dict:
    category = (expense.get('category') or '').lower()
    vendor = expense.get('vendor') or ''
    total = expense.get('amount') or expense.get('total_amount')
    if total is None:
        return expense
    try:
        total_val = float(total)
    except Exception:
        return expense

    if 'transport' in category or any(kw in vendor for kw in DIDI_KEYWORDS):
        # Assume 6% VAT for DiDi service unless already provided
        if expense.get('vat_amount') is None and expense.get('amount_excluding_vat') is None:
            vat = round(total_val * 0.06 / 1.06, 2)
            pre_tax = round(total_val - vat, 2)
            expense['vat_amount'] = vat
            expense['amount_excluding_vat'] = pre_tax
    return expense


def normalize_addresses(expense: Dict) -> Dict:
    def norm_one(value: str) -> str:
        if not value:
            return value
        v = value
        # Home mapping
        if any(kw in v for kw in HOME_KEYWORDS):
            return 'Home'
        # Company address → T9
        # Detect common company words, building zones, or office names
        if re.search(r'(公司|大厦|园区|中心|广场|科技|信息|研发|办公|总部|T9)', v, re.I):
            return 'T9'
        # Use learned abbreviations from knowledge base file (avoid circular import)
        try:
            kb_file = Path('excel_format_knowledge.json')
            if kb_file.exists():
                with open(kb_file, 'r', encoding='utf-8') as f:
                    knowledge = json.load(f)
                addr_norm = knowledge.get('address_normalization', {})
                abbr = addr_norm.get('abbreviations', {})
                for key, short in abbr.items():
                    if key and key in v:
                        return short
        except Exception:
            pass
        return v

    for field in ['from_location', 'to_location', 'pickup_location', 'dropoff_location', 'address']:
        if expense.get(field):
            expense[field] = norm_one(str(expense[field]))
    return expense


def enforce_english(expense: Dict) -> Dict:
    # Category to English
    expense['category'] = to_english_category(expense.get('category') or '')
    # Vendor masking in English
    expense['vendor'] = mask_vendor_name(str(expense.get('vendor') or ''), expense['category'])
    return expense


def normalize_expense(expense: Dict) -> Dict:
    """Apply all normalization rules in sequence."""
    exp = dict(expense)
    exp = enforce_english(exp)
    exp = split_didi_vat(exp)
    exp = normalize_addresses(exp)
    return exp


