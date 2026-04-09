import csv

with open('result/정산표.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

# ENE-260225-043 관련 행 찾기
in_section = False
ene_rows = []
for r in rows:
    if r.get('의뢰번호') == 'ENE-260225-043':
        in_section = True
        ene_rows.append(r)
    elif in_section and not r.get('의뢰번호', '').strip():
        ene_rows.append(r)
    elif in_section and r.get('의뢰번호', '').strip():
        break

print(f'ENE-260225-043 관련 행: {len(ene_rows)}개')
print('\n항목명 목록:')
for r in ene_rows:
    item = r.get('항목명', '')
    qty = r.get('수량', '')
    price = r.get('단가', '')
    if item:
        print(f"  {item} (수량: {qty}, 단가: {price})")
