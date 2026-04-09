import csv

# 정산표 읽기
with open('result/정산표.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

# "노말헥산"을 "총노말헥산추출물질"로 변환하고 단가 추가
fixed_count = 0
for r in rows:
    if r.get('항목명', '').strip() == '노말헥산':
        r['항목명'] = '총노말헥산추출물질'
        # 단가가 없으면 기본 단가 70000 설정
        if not r.get('단가', '').strip():
            r['단가'] = '70000'
            qty = r.get('수량', '').strip()
            if qty:
                try:
                    r['공급가액'] = str(int(qty) * 70000)
                except:
                    pass
        fixed_count += 1
        print(f"변환: {r.get('의뢰번호', '')} - 노말헥산 → 총노말헥산추출물질 (수량: {r.get('수량', '')}, 단가: {r.get('단가', '')})")

# 저장
with open('result/정산표.csv', 'w', encoding='utf-8-sig', newline='') as f:
    fieldnames = ['날짜', '의뢰번호', '업체명', '비고', '시료수', '항목명', '수량', '단가', '공급가액']
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(rows)

print(f'\n변환 완료: {fixed_count}개 항목')
