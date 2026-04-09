import csv

# 단가 매핑 (항목명: 단가)
PRICE_MAP = {
    # 무료 항목
    'MLSS': 0,
    'MLVSS': 0,
    
    # 실제 분석 항목 (기본 단가 설정)
    '보론': 25000,  # 중금속류 기본 단가
    '주석': 25000,  # 중금속류 기본 단가
    '용해성철': 25000,  # 철 관련 항목
    '총노말헥산추출물질': 70000,  # 노말헥산 기본 단가
    'CODMN': 25000,  # COD 기본 단가
    'F-': 35000,  # 불소 기본 단가
    'NaCIO3': 0,  # 확인 필요
    'NaCIO4': 0,  # 확인 필요
}

# 제거할 메타 정보
META_ITEMS = ['22200', '분석항목', '실험실', '현장', '혹시 몰라서 BOD 1차']

# 정산표 읽기
with open('result/정산표.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

# 처리
updated_count = 0
removed_count = 0
cleaned_rows = []

for r in rows:
    item = r.get('항목명', '').strip()
    
    # 메타 정보 제거
    if item in META_ITEMS:
        print(f"제거: {r.get('의뢰번호', '')} - {item}")
        removed_count += 1
        continue
    
    # 단가 설정
    if item in PRICE_MAP and not r.get('단가', '').strip():
        price = PRICE_MAP[item]
        r['단가'] = str(price) if price > 0 else ''
        
        # 공급가액 계산
        qty = r.get('수량', '').strip()
        if qty and price > 0:
            try:
                r['공급가액'] = str(int(qty) * price)
            except:
                pass
        
        print(f"단가 설정: {item} → {price:,}원")
        updated_count += 1
    
    cleaned_rows.append(r)

# 저장
with open('result/정산표.csv', 'w', encoding='utf-8-sig', newline='') as f:
    fieldnames = ['날짜', '의뢰번호', '업체명', '비고', '시료수', '항목명', '수량', '단가', '공급가액']
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(cleaned_rows)

print(f'\n처리 완료:')
print(f'  - 단가 설정: {updated_count}개')
print(f'  - 메타 정보 제거: {removed_count}개')
print(f'  - 총 행 수: {len(rows)} → {len(cleaned_rows)}')

print('\n※ 주의: NaCIO3, NaCIO4는 단가를 확인 후 수동으로 설정해주세요.')
