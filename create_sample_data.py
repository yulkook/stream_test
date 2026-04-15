import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

# 시드 고정 (재현 가능한 데이터)
random.seed(42)
np.random.seed(42)

# ─────────────────────────────────────────────
# 1번 시트: 고객정보
# ─────────────────────────────────────────────
customer_ids = [f"C{str(i).zfill(4)}" for i in range(1, 51)]  # C0001 ~ C0050

regions = ["서울", "부산", "대구", "인천", "광주", "대전", "수원", "울산", "창원", "고양"]
grades  = ["VIP", "Gold", "Silver", "Bronze"]
genders = ["남", "여"]

first_names = ["김", "이", "박", "최", "정", "강", "조", "윤", "장", "임"]
last_names  = ["민준", "서연", "지호", "수빈", "예은", "도윤", "하은", "지우", "수현", "태양",
               "나은", "준서", "유진", "민서", "지민", "현우", "세진", "아름", "성훈", "채원"]

names = [random.choice(first_names) + random.choice(last_names) for _ in range(50)]

join_dates = [
    (datetime(2020, 1, 1) + timedelta(days=random.randint(0, 365 * 5))).strftime("%Y-%m-%d")
    for _ in range(50)
]

df_customers = pd.DataFrame({
    "고객ID":   customer_ids,
    "고객명":   names,
    "성별":     [random.choice(genders) for _ in range(50)],
    "나이":     [random.randint(20, 70) for _ in range(50)],
    "지역":     [random.choice(regions) for _ in range(50)],
    "등급":     [random.choice(grades) for _ in range(50)],
    "연락처":   [f"010-{random.randint(1000,9999)}-{random.randint(1000,9999)}" for _ in range(50)],
    "이메일":   [f"user{i}@example.com" for i in range(1, 51)],
    "가입일":   join_dates,
    "총구매금액(원)": [random.randint(50000, 5000000) for _ in range(50)],
})

# ─────────────────────────────────────────────
# 2번 시트: 구매정보
# ─────────────────────────────────────────────
product_names = ["노트북", "스마트폰", "태블릿", "이어폰", "스마트워치",
                 "키보드", "마우스", "모니터", "웹캠", "외장SSD"]
categories    = ["전자제품", "모바일", "액세서리", "주변기기"]

order_ids = [f"ORD{str(i).zfill(5)}" for i in range(1, 201)]  # 200건

purchase_dates = [
    (datetime(2024, 1, 1) + timedelta(days=random.randint(0, 365))).strftime("%Y-%m-%d")
    for _ in range(200)
]

quantities  = [random.randint(1, 5) for _ in range(200)]
unit_prices = [random.choice([29900, 49900, 89900, 149900, 199900, 299900, 599900, 1290000, 1890000]) for _ in range(200)]
totals      = [q * p for q, p in zip(quantities, unit_prices)]

payment_methods = ["신용카드", "카카오페이", "네이버페이", "계좌이체", "무통장입금"]
statuses        = ["배송완료", "배송중", "주문취소", "반품처리", "결제완료"]
status_weights  = [0.6, 0.2, 0.08, 0.07, 0.05]

df_purchases = pd.DataFrame({
    "주문ID":      order_ids,
    "고객ID":      [random.choice(customer_ids) for _ in range(200)],
    "상품명":      [random.choice(product_names) for _ in range(200)],
    "카테고리":    [random.choice(categories) for _ in range(200)],
    "구매일":      purchase_dates,
    "수량":        quantities,
    "단가(원)":    unit_prices,
    "총금액(원)":  totals,
    "결제수단":    [random.choice(payment_methods) for _ in range(200)],
    "주문상태":    [random.choices(statuses, weights=status_weights)[0] for _ in range(200)],
})

# ─────────────────────────────────────────────
# 3번 시트: 재고정보
# ─────────────────────────────────────────────
product_ids = [f"P{str(i).zfill(3)}" for i in range(1, 31)]  # 30개 상품

warehouses     = ["서울 물류센터", "부산 물류센터", "대전 물류센터"]
suppliers      = ["삼성전자", "LG전자", "애플코리아", "소니코리아", "레노버코리아",
                  "Dell코리아", "HP코리아", "로지텍", "브리츠", "자체제조"]

stock_quantities = [random.randint(0, 500) for _ in range(30)]
min_stocks       = [random.randint(10, 50) for _ in range(30)]
statuses_inv     = ["정상" if s > m else "부족" for s, m in zip(stock_quantities, min_stocks)]

last_restock = [
    (datetime(2025, 1, 1) + timedelta(days=random.randint(0, 470))).strftime("%Y-%m-%d")
    for _ in range(30)
]

df_inventory = pd.DataFrame({
    "상품ID":        product_ids,
    "상품명":        [random.choice(product_names) for _ in range(30)],
    "카테고리":      [random.choice(categories) for _ in range(30)],
    "공급업체":      [random.choice(suppliers) for _ in range(30)],
    "창고":          [random.choice(warehouses) for _ in range(30)],
    "현재재고(개)":  stock_quantities,
    "최소재고(개)":  min_stocks,
    "단가(원)":      [random.choice([29900, 49900, 89900, 149900, 199900, 299900, 599900]) for _ in range(30)],
    "재고상태":      statuses_inv,
    "최근입고일":    last_restock,
})

# ─────────────────────────────────────────────
# 엑셀 파일로 저장
# ─────────────────────────────────────────────
output_path = "sample_dashboard_data.xlsx"

with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    df_customers.to_excel(writer, sheet_name="고객정보", index=False)
    df_purchases.to_excel(writer, sheet_name="구매정보", index=False)
    df_inventory.to_excel(writer, sheet_name="재고정보", index=False)

print(f"✅ 엑셀 파일 생성 완료: {output_path}")
print(f"   - 고객정보: {len(df_customers)}행")
print(f"   - 구매정보: {len(df_purchases)}행")
print(f"   - 재고정보: {len(df_inventory)}행")
