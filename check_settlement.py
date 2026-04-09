import csv

with open('result/정산표.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

print(f'총 {len(rows)}개 행\n')
print('처음 20개 의뢰:')
count = 0
for i, r in enumerate(rows):
    if r.get('의뢰번호', '').strip():
        count += 1
        print(f"{count}. {r['날짜']} - {r['의뢰번호']} - {r['업체명']}")
        if count >= 20:
            break

print(f'\n마지막 10개 의뢰:')
last_requests = [r for r in rows if r.get('의뢰번호', '').strip()][-10:]
for i, r in enumerate(last_requests, 1):
    print(f"{i}. {r['날짜']} - {r['의뢰번호']} - {r['업체명']}")
