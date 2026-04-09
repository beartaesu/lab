import csv

# 정산표 읽기
with open('result/정산표.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

# 필터링: 항목명이 있는데 단가가 없는 행 제거
cleaned_rows = []
for r in rows:
    item = r.get('항목명', '').strip()
    price = r.get('단가', '').strip()
    
    # 항목명이 있는데 단가가 없으면 제외
    if item and not price:
        print(f"제거: {r.get('의뢰번호', '')} - {item}")
        continue
    
    cleaned_rows.append(r)

# 저장
with open('result/정산표.csv', 'w', encoding='utf-8-sig', newline='') as f:
    fieldnames = ['날짜', '의뢰번호', '업체명', '비고', '시료수', '항목명', '수량', '단가', '공급가액']
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(cleaned_rows)

print(f'\n정리 완료: {len(rows)}개 → {len(cleaned_rows)}개 행')
