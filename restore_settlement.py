import csv

# 백업에서 읽기
with open('result/정산표.csv.backup', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

# 시료명/메타 정보만 필터링 (단가 없는 항목은 유지)
cleaned_rows = []
removed_items = []

for r in rows:
    item = r.get('항목명', '').strip()
    
    # 시료명이나 메타 정보 키워드 체크
    if any(keyword in item for keyword in ['공장', '방류수', '원수', 'Sample', '정량한계', '순번', '시험결과']):
        removed_items.append(f"{r.get('의뢰번호', '')} - {item}")
        continue
    
    # "노말헥산"을 "총노말헥산추출물질"로 변환
    if item == '노말헥산':
        r['항목명'] = '총노말헥산추출물질'
        print(f"변환: {r.get('의뢰번호', '')} - 노말헥산 → 총노말헥산추출물질")
    
    cleaned_rows.append(r)

# 저장
with open('result/정산표.csv', 'w', encoding='utf-8-sig', newline='') as f:
    fieldnames = ['날짜', '의뢰번호', '업체명', '비고', '시료수', '항목명', '수량', '단가', '공급가액']
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(cleaned_rows)

print(f'\n정리 완료: {len(rows)}개 → {len(cleaned_rows)}개 행')
print(f'제거된 항목: {len(removed_items)}개')
if removed_items:
    print('\n제거된 항목 목록:')
    for item in removed_items[:10]:
        print(f"  - {item}")
    if len(removed_items) > 10:
        print(f"  ... 외 {len(removed_items) - 10}개")
