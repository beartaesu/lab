import csv
import re
from datetime import datetime

# 백업 파일 읽기
with open('result/정산표.csv.backup', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    rows = list(reader)

print(f'총 {len(rows)}개 행 읽음')

# 의뢰번호별로 그룹화
groups = []
i = 0
while i < len(rows):
    row = rows[i]
    if row.get('의뢰번호', '').strip():
        # 의뢰번호가 있는 행 - 그룹 시작
        group = [row]
        i += 1
        # 연속된 항목 행들 수집
        while i < len(rows) and not rows[i].get('의뢰번호', '').strip():
            group.append(rows[i])
            i += 1
        groups.append(group)
    else:
        # 의뢰번호 없는 독립 행
        groups.append([row])
        i += 1

print(f'{len(groups)}개 그룹으로 분류')

# 각 그룹의 날짜 추출 및 업데이트
updated_count = 0
for group in groups:
    first_row = group[0]
    req_num = first_row.get('의뢰번호', '').strip()
    
    if req_num:
        # 의뢰번호에서 날짜 추출
        if req_num.startswith('ENE-'):
            match = re.match(r'ENE-(\d{2})(\d{2})(\d{2})-\d{3}', req_num)
            if match:
                year = int('20' + match.group(1))
                month = int(match.group(2))
                day = int(match.group(3))
                new_date = f'{year}-{month:02d}-{day:02d}'
                first_row['날짜'] = new_date
                updated_count += 1
        elif req_num.startswith('ES-DR-'):
            # ES-DR은 날짜 정보가 없으므로 기존 날짜 유지
            pass

print(f'{updated_count}개 날짜 업데이트')

# 날짜순 정렬
def get_sort_key(group):
    first_row = group[0]
    date_str = first_row.get('날짜', '').strip()
    if date_str:
        try:
            return datetime.strptime(date_str, '%Y-%m-%d')
        except:
            pass
    return datetime.min

groups.sort(key=get_sort_key)

# 평탄화
all_rows = []
for group in groups:
    all_rows.extend(group)

# 새 파일로 저장
fieldnames = ['날짜', '의뢰번호', '업체명', '비고', '시료수', '항목명', '수량', '단가', '공급가액']
with open('result/정산표.csv', 'w', encoding='utf-8-sig', newline='') as f:
    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(all_rows)

print(f'정산표.csv 저장 완료 ({len(all_rows)}개 행)')

# 처음 10개 그룹의 날짜와 의뢰번호 출력
print('\n처음 10개 의뢰:')
for i, group in enumerate(groups[:10]):
    first_row = group[0]
    print(f"{i+1}. {first_row.get('날짜', '')} - {first_row.get('의뢰번호', '')} - {first_row.get('업체명', '')}")
