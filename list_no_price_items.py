import csv
from collections import defaultdict

# 정산표 읽기
with open('result/정산표.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

# 단가가 없는 항목 수집 (의뢰번호별로)
no_price_items = defaultdict(list)

for r in rows:
    item = r.get('항목명', '').strip()
    price = r.get('단가', '').strip()
    req_num = r.get('의뢰번호', '').strip()
    qty = r.get('수량', '').strip()
    
    if item and not price:
        no_price_items[item].append({
            'request': req_num if req_num else '(연속행)',
            'qty': qty
        })

# 결과 출력
print("=" * 80)
print("단가가 입력되지 않은 항목 목록")
print("=" * 80)

if not no_price_items:
    print("\n모든 항목에 단가가 입력되어 있습니다!")
else:
    print(f"\n총 {len(no_price_items)}개 항목에 단가가 없습니다:\n")
    
    for idx, (item, occurrences) in enumerate(sorted(no_price_items.items()), 1):
        print(f"{idx}. {item}")
        print(f"   발생 횟수: {len(occurrences)}회")
        
        # 처음 3개 의뢰번호만 표시
        for occ in occurrences[:3]:
            if occ['request']:
                print(f"   - {occ['request']} (수량: {occ['qty']})")
        
        if len(occurrences) > 3:
            print(f"   ... 외 {len(occurrences) - 3}건")
        print()

print("=" * 80)
print("\n이 항목들의 기본 단가를 설정하시겠습니까?")
print("csv_manager.py의 ITEMS_DATA에 단가를 추가하거나")
print("정산표를 직접 수정하실 수 있습니다.")
