# -*- coding: utf-8 -*-
import csv
import os
import re
from datetime import datetime
from typing import List, Dict, Optional
from collections import OrderedDict
import shutil

class CSVManager:
    def __init__(self):
        # CSV 파일 경로 설정 (result 폴더에 저장)
        os.makedirs('result', exist_ok=True)
        self.settlement_csv = os.path.join('result', '정산표.csv')
        
        # 업체별 특별 단가 테이블 (기본 단가와 다른 항목만 기재)
        # { '업체명': { '항목명(한글/약어)': 단가, ... } }
        self.client_price_table = {
            '코스모이엔텍': {
                'pH': 5000, '수소이온농도': 5000,
                'BOD': 27000, '생물화학적산소요구량': 27000,
                'COD': 18000, 'CODMn': 18000, 'CODCr': 18000, 'CODcr': 18000, '화학적산소요구량': 18000,
                'SS': 8000, '부유물질': 8000,
                'T-P': 9000, '총인': 9000,
                'T-N': 11000, '총질소': 11000,
                '총노말헥산추출물질': 22000, '총노말헥산': 22000,
                '노말헥산추출물질(동식물유지류)': 35000, 'n-H(동)': 35000,
                '노말헥산추출물질(광유류)': 35000, 'n-H(광)': 35000,
                'Pb': 19000, '납': 19000,
                'Cu': 19000, '구리': 19000,
                'Zn': 19000, '아연': 19000,
                'Mn': 19000, '망간': 19000,
                'Cd': 19000, '카드뮴': 19000,
                'Ni': 19000, '니켈': 19000,
                'Cr': 19000, '크롬': 19000,
                'As': 31000, '비소': 31000,
                'Hg': 28000, '수은': 28000,
                'Se': 15000, '셀레늄': 15000,
                'TOC': 33000, '총유기탄소': 33000,
                'DO': 8000, '용존산소': 8000,
                '생태독성': 330000,
                '총대장균군': 19000, '총대장균군수': 19000,
                '질산성질소': 19000, 'NO3-N': 19000,
                '염소이온': 19000, 'Cl-': 19000,
                '시안': 19000, 'CN': 19000,
                '다이아지논': 45000,
                '파라티온': 45000,
                '페놀류': 45000,
                '트리클로로에틸렌': 45000, 'TCE': 45000,
                '테트라클로로에틸렌': 45000, 'PCE': 45000,
                '1,1,1-트리클로로에탄': 45000,
                '벤젠': 45000,
                '톨루엔': 45000,
                '에틸벤젠': 45000,
                '자일렌': 45000, '크실렌': 45000,
            },
        }
        # 항목별 단가 테이블 (한글명 기준)
        self.price_table = {
            '수소이온농도': 5000,
            '전기전도도': 5000,
            '색도': 25000,
            '총노말헥산추출물질': 70000,
            '노말헥산추출물질(광유류)': 50000,
            '노말헥산추출물질(동식물유지류)': 50000,
            'BOD': 40000,
            'COD': 25000,
            'TOC': 40000,
            'SS': 15000,
            'T-N': 20000,
            'T-P': 20000,
            '암모니아성질소': 35000,
            '질산성질소': 25000,
            '아질산성질소': 25000,
            '인산염인': 25000,
            '염소이온': 25000,
            '알칼리도': 15000,
            '총알칼리도': 15000,
            '경도': 15000,
            '구리': 25000,
            '납': 25000,
            '카드뮴': 25000,
            '셀레늄': 25000,
            '크롬': 25000,
            '아연': 25000,
            '바륨': 25000,
            '철': 25000,
            '망간': 25000,
            '니켈': 25000,
            '안티몬': 25000,
            '비소': 40000,
            '수은': 40000,
            '붕소': 30000,
            '6가크롬': 25000,
            '음이온계면활성제': 25000,
            '시안': 25000,
            '페놀류': 25000,
            '불소': 35000,
            '유기인': 130000,
            'PCB': 195000,
            '1,4-다이옥산': 70000,
            'DEHP': 100000,
            '나프탈렌': 70000,
            '폼알데하이드': 70000,
            '에피클로로하이드린': 100000,
            '트리클로로에틸렌': 70000,
            '테트라클로로에틸렌': 70000,
            '벤젠': 70000,
            '디클로로메탄': 70000,
            '사염화탄소': 70000,
            '1,1-디클로로에틸렌': 70000,
            '1,2-디클로로에탄': 70000,
            '클로로포름': 70000,
            '염화비닐': 70000,
            '아크릴로니트릴': 70000,
            '브로모포름': 70000,
            '톨루엔': 70000,
            '자일렌': 70000,
            '스티렌': 70000,
            '페놀': 100000,
            '펜타클로로페놀': 120000,
            '헥사클로로벤젠': 100000,
            '아크릴아미드': 120000,
            'DEHA': 100000,
            '총대장균군': 40000,
            '총대장균군수': 40000,
            '클로로필-a': 30000,
            '잔류염소': 20000,
            'TDS': 15000,
            '총용존고형물': 15000,
            'PFOA': 130000,
            'PFOS': 130000,
            'PFHxS': 130000,
            '탁도': 15000,
            '생태독성': 400000,
            '퍼클로레이트': 120000,
            '과염소산': 120000,
            # 추가 매핑 (약어/별칭)
            'DOC': 40000,
            'UV254': 25000,
            '자외선흡광도': 25000,
            'CODcr': 25000,
            'CODCr': 25000,
            'CODMn': 25000,
            'NH3-N': 35000,
            'NO3-N': 25000,
            'NO2-N': 25000,
            'PO4-P': 25000,
            'Cl-': 25000,
            'SO42-': 25000,
            '황산이온': 25000,
            'Ca': 25000,
            '칼슘': 25000,
            'Mg': 25000,
            'K': 25000,
            'Na': 25000,
            'Si': 25000,
            '실리카': 25000,
            'Al': 25000,
            'Cu': 25000,
            'Pb': 25000,
            'Cd': 25000,
            'Se': 25000,
            'Cr': 25000,
            'Zn': 25000,
            'Ba': 25000,
            'Fe': 25000,
            'Mn': 25000,
            'Ni': 25000,
            'Sb': 25000,
            'As': 40000,
            'Hg': 40000,
            'F': 35000,
            'CN': 25000,
            'TCE': 70000,
            'PCE': 70000,
            'pH': 5000,
            'urea': 150000,
            'UREA': 150000,
            '수온': 5000,
            '용존산소': 5000,
            'DO': 5000,
            # 무료 항목
            'MLSS': 0,
            'MLVSS': 0,
            # 추가 항목
            '주석': 25000,
            'Sn': 25000,
            '용해성철': 25000,
            '보론': 25000,
            'B': 25000,
            'NaCIO3': 0,  # 염소산나트륨 - 단가 확인 필요
            'NaCIO4': 0,  # 과염소산나트륨 - 단가 확인 필요
        }

        # 항목명 한글 매핑 (ITEMS_DATA 키 -> 정산표용 한글명)
        self.item_korean_names = {
            '니켈과 그 화합물(Ni)': '니켈',
            '총대장균군': '총대장균군수',
            '망간과 그 화합물(Mn)': '망간',
            '바륨화합물(Ba)': '바륨',
            '부유물질(SS)': 'SS',
            '산과 알칼리류(pH)': '수소이온농도',
            '색소(색도)': '색도',
            '세제류(ABS)': '음이온계면활성제',
            '아연과 그 화합물(Zn)': '아연',
            '염소화합물': '염소이온',
            '생물화학적산소요구량(BOD)': 'BOD',
            '화학적산소요구량(COD)': 'COD',
            '총유기탄소(TOC)': 'TOC',
            '노말헥산추출물질(광유류)': '노말헥산추출물질(광유류)',
            '노말헥산추출물질(동식물유지류)': '노말헥산추출물질(동식물유지류)',
            '총인(T-P)': 'T-P',
            '주석과 그 화합물(Sn)': '주석',
            '총질소(T-N)': 'T-N',
            '철과 그 화합물(Fe)': '철',
            '크롬(Cr)': '크롬',
            '불소화합물(F)': '불소',
            '페놀류': '페놀류',
            '황과 그 화합물': '황산이온',
            '생태독성물질(TU)': '생태독성',
            '퍼클로레이트': '퍼클로레이트',
            '톨루엔': '톨루엔',
            '자일렌': '자일렌',
            '과불화옥탄산(PFOA)': 'PFOA',
            '과불화옥탄술폰산(PFOS)': 'PFOS',
            '과불화헥산술폰산(PFHxS)': 'PFHxS',
            '구리와 그 화합물(Cu)': '구리',
            '납과 그 화합물(Pb)': '납',
            '비소와 그 화합물(As)': '비소',
            '수은과 그 화합물(Hg)': '수은',
            '시안화합물(CN)': '시안',
            '유기인 화합물': '유기인',
            '6가크롬 화합물': '6가크롬',
            '카드뮴과 그 화합물(Cd)': '카드뮴',
            '테트라클로로에틸렌': '테트라클로로에틸렌',
            '트리클로로에틸렌': '트리클로로에틸렌',
            '폴리클로리네이티드바이페닐(PCB)': 'PCB',
            '셀레늄과 그 화합물(Se)': '셀레늄',
            '벤젠': '벤젠',
            '사염화탄소': '사염화탄소',
            '디클로로메탄': '디클로로메탄',
            '1,1-디클로로에틸렌': '1,1-디클로로에틸렌',
            '1,2-디클로로에탄': '1,2-디클로로에탄',
            '클로로포름': '클로로포름',
            '1,4-다이옥산': '1,4-다이옥산',
            '디에틸헥실프탈레이트(DEHP)': 'DEHP',
            '염화비닐': '염화비닐',
            '아크릴로니트릴': '아크릴로니트릴',
            '브로모포름': '브로모포름',
            '아크릴아미드': '아크릴아미드',
            '나프탈렌': '나프탈렌',
            '폼알데하이드': '폼알데하이드',
            '에피클로로하이드린': '에피클로로하이드린',
            '페놀': '페놀',
            '펜타클로로페놀': '펜타클로로페놀',
            '스티렌': '스티렌',
            '비스(2-에틸헥실)아디페이트(DEHA)': 'DEHA',
            '안티몬(Sb)': '안티몬',
            '용존유기탄소(DOC)': 'DOC',
            '총노말헥산': '총노말헥산추출물질',
            'UV254': 'UV254',
            '클로로필-a(Chl-a)': '클로로필-a',
            '암모니아성질소(NH3-N)': 'NH3-N',
            '아질산성질소(NO2-N)': 'NO2-N',
            '질산성질소(NO3-N)': 'NO3-N',
            '인산염인(PO4-P)': 'PO4-P',
            '탁도': '탁도',
            '용존산소(DO)': 'DO',
            '황산이온(SO4²⁻)': 'SO42-',
            '칼슘(Ca)': 'Ca',
            '수온': '수온',
            '칼슘EPA(Ca)': 'Ca',
            '총알칼리도': '총알칼리도',
            '전기전도도': '전기전도도',
            '실리카(SiO2)': 'Si',
            '염소이온(Cl⁻)': 'Cl-',
            '헥사클로로벤젠': '헥사클로로벤젠',
        }

    # ── 단가 조회 ──────────────────────────────────────────────
    def get_price(self, item_name: str, client_name: str = '') -> int:
        """항목명으로 단가 조회 (업체별 특별 단가 우선, 없으면 기본 단가)"""
        # 업체별 특별 단가 확인 (부분 매칭: '코스모이엔텍 광혁건설' → '코스모이엔텍')
        if client_name:
            matched_client = None
            for ck in self.client_price_table:
                if client_name == ck or client_name.startswith(ck) or ck in client_name:
                    matched_client = ck
                    break
            if matched_client:
                client_prices = self.client_price_table[matched_client]
                if item_name in client_prices:
                    return client_prices[item_name]
                korean = self.item_korean_names.get(item_name, '')
                if korean and korean in client_prices:
                    return client_prices[korean]
        
        # 기본 단가
        if item_name in self.price_table:
            return self.price_table[item_name]
        # 한글명 변환 후 매칭
        korean = self.item_korean_names.get(item_name, '')
        if korean and korean in self.price_table:
            return self.price_table[korean]
        return 0

    def get_expense_items(self, request_number: str) -> list:
        """정산표에서 해당 의뢰번호의 비목(출장비 등) 조회"""
        try:
            existing = self._read_csv_safe(self.settlement_csv)
            rows_for_req = [r for r in existing if
                            r.get('의뢰번호') == request_number or
                            (not r.get('의뢰번호', '').strip() and self._belongs_to_request(existing, r, request_number))]
            
            expenses = []
            for row in rows_for_req:
                item = row.get('항목명', '').strip()
                if not item:
                    continue
                # 비목 = 단가표에 없고, 수량이 1이거나 비어있는 항목
                if item not in self.price_table and self.get_price(item) == 0:
                    # 분석항목이 아닌 비목으로 판단
                    try:
                        amount = int(row.get('공급가액', 0))
                    except (ValueError, TypeError):
                        amount = 0
                    if amount > 0:
                        expenses.append({'name': item, 'amount': amount})
            return expenses
        except Exception:
            return []

    def get_korean_name(self, item_name: str) -> str:
        """항목명을 정산표용 한글명으로 변환"""
        return self.item_korean_names.get(item_name, item_name)

    # ── 정산표 (메인) ──────────────────────────────────────────
    # 양식: 날짜, 의뢰번호, 업체명, 비고, 시료수, 항목명, 수량, 단가, 공급가액

    def _read_csv_safe(self, filepath):
        """여러 인코딩으로 CSV 읽기 시도"""
        if not os.path.exists(filepath):
            return []
        data = []
        for encoding in ['utf-8-sig', 'utf-8', 'cp949', 'euc-kr']:
            try:
                with open(filepath, 'r', encoding=encoding) as f:
                    reader = csv.DictReader(f)
                    data = [row for row in reader]
                return data
            except UnicodeDecodeError:
                continue
        return []

    def _write_csv(self, filepath, fieldnames, rows):
        """UTF-8 BOM으로 CSV 저장"""
        with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)

    SETTLEMENT_FIELDS = ['날짜', '의뢰번호', '업체명', '비고', '시료수', '항목명', '수량', '단가', '공급가액']

    def update_settlement_csv(self, request_number: str, client_name: str,
                                 selected_items: List[str], sample_count: int,
                                 save_location: str = '', remark: str = '',
                                 item_sample_counts: dict = None,
                                 expense_items: list = None,
                                 folder_date: str = None) -> bool:
            """
            정산표 CSV 업데이트 - 항목별 1줄씩 기록
            기존에 수동 수정된 단가/공급가액/비고는 보존
            """
            try:
                # 백업
                if os.path.exists(self.settlement_csv):
                    shutil.copy2(self.settlement_csv, f'{self.settlement_csv}.backup')

                existing = self._read_csv_safe(self.settlement_csv)

                # 같은 의뢰번호의 기존 행 분리
                old_rows_for_req = [r for r in existing if
                                    r.get('의뢰번호') == request_number or
                                    (not r.get('의뢰번호', '').strip() and self._belongs_to_request(existing, r, request_number))]
                other_rows = [r for r in existing if r not in old_rows_for_req]

                # 기존 행에서 항목명 → {단가, 공급가액, 비고} 매핑 (수동 수정값 보존용)
                old_item_data = {}
                old_header_data = {}  # 첫 행의 비고 등
                for row in old_rows_for_req:
                    item = row.get('항목명', '').strip()
                    if item:
                        old_item_data[item] = {
                            '단가': row.get('단가', ''),
                            '공급가액': row.get('공급가액', ''),
                            '수량': row.get('수량', ''),
                        }
                    # 첫 행 (의뢰번호가 있는 행)의 비고 보존
                    if row.get('의뢰번호', '').strip() == request_number:
                        old_header_data = {
                            '비고': row.get('비고', ''),
                            '날짜': row.get('날짜', ''),
                        }

                # 의뢰번호에서 날짜 추출 (ENE-YYMMDD-XXX 또는 ES-DR-YYYY-XXX 형식)
                request_date = None
                
                # folder_date가 제공되면 우선 사용 (미접수 폴더명에서 추출한 날짜)
                if folder_date:
                    request_date = folder_date
                elif request_number.startswith('ENE-'):
                    # ENE-260330-097 형식
                    match = re.match(r'ENE-(\d{2})(\d{2})(\d{2})-\d{3}', request_number)
                    if match:
                        year = int('20' + match.group(1))
                        month = int(match.group(2))
                        day = int(match.group(3))
                        request_date = f"{year}-{month:02d}-{day:02d}"
                elif request_number.startswith('ES-DR-'):
                    # ES-DR-2026-081 형식
                    match = re.match(r'ES-DR-(\d{4})-\d{3}', request_number)
                    if match:
                        year = int(match.group(1))
                        # ES-DR은 날짜 정보가 없으므로 현재 날짜 사용
                        request_date = datetime.now().strftime('%Y-%m-%d')

                # 날짜가 추출되지 않으면 현재 날짜 사용
                if not request_date:
                    request_date = datetime.now().strftime('%Y-%m-%d')

                # 항목 그룹핑 (중복 방지)
                NO_GROUP = {'노말헥산추출물질(광유류)', '노말헥산추출물질(동식물유지류)',
                            'n-H(광유류)', 'n-H(동식물류)'}
                counted = set()

                new_rows = []
                first_row = True
                for item in selected_items:
                    # 그룹 중복 체크
                    if item in NO_GROUP:
                        group_key = item
                    else:
                        group_key = item.split('(')[0].strip()
                    if group_key in counted:
                        continue
                    counted.add(group_key)

                    korean = self.get_korean_name(item)
                    qty = sample_count
                    if item_sample_counts and item in item_sample_counts:
                        qty = item_sample_counts[item]

                    # 기존 수동 수정값이 있으면 보존
                    if korean in old_item_data:
                        old = old_item_data[korean]
                        # 기존 단가가 자동 계산값과 다르면 수동 수정된 것 → 보존
                        auto_price = self.get_price(item, client_name)
                        try:
                            existing_price = int(old['단가']) if old['단가'] else 0
                        except (ValueError, TypeError):
                            existing_price = 0

                        if existing_price and existing_price != auto_price:
                            unit_price = existing_price
                        else:
                            unit_price = auto_price

                        # 기존 수량 보존 (수동 변경 가능)
                        try:
                            existing_qty = int(old['수량']) if old['수량'] else qty
                        except (ValueError, TypeError):
                            existing_qty = qty
                        if existing_qty != qty and existing_qty > 0:
                            qty = existing_qty

                        # 기존 공급가액이 단가*수량과 다르면 수동 수정 → 보존
                        try:
                            existing_supply = int(old['공급가액']) if old['공급가액'] else 0
                        except (ValueError, TypeError):
                            existing_supply = 0

                        auto_supply = unit_price * qty
                        if existing_supply and existing_supply != auto_supply:
                            supply = existing_supply
                        else:
                            supply = auto_supply
                    else:
                        unit_price = self.get_price(item, client_name)
                        supply = unit_price * qty
                    # 비고: 기존값 보존
                    use_remark = remark
                    if first_row and old_header_data.get('비고', '').strip():
                        use_remark = old_header_data['비고']

                    # 날짜: 기존값 보존 (기존에 날짜가 있으면 그대로 유지)
                    use_date = request_date
                    if first_row and old_header_data.get('날짜', '').strip():
                        use_date = old_header_data['날짜']

                    row = OrderedDict()
                    row['날짜'] = use_date if first_row else ''
                    row['의뢰번호'] = request_number if first_row else ''
                    row['업체명'] = client_name if first_row else ''
                    row['비고'] = use_remark if first_row else ''
                    row['시료수'] = sample_count if first_row else ''
                    row['항목명'] = korean
                    row['수량'] = qty
                    row['단가'] = unit_price if unit_price else ''
                    row['공급가액'] = supply if supply else ''
                    new_rows.append(row)
                    first_row = False

                # 비목 (출장비 등) 추가
                new_item_names = {r['항목명'] for r in new_rows}
                if expense_items:
                    for exp in expense_items:
                        exp_name = exp.get('name', '').strip()
                        exp_amount = int(exp.get('amount', 0))
                        if not exp_name or not exp_amount:
                            continue
                        # 이미 분석항목으로 추가된 경우 스킵
                        if exp_name in new_item_names:
                            continue
                        # 기존 수동 수정값 보존
                        if exp_name in old_item_data:
                            old = old_item_data[exp_name]
                            try:
                                existing_supply = int(old['공급가액']) if old['공급가액'] else 0
                            except (ValueError, TypeError):
                                existing_supply = 0
                            if existing_supply and existing_supply != exp_amount:
                                exp_amount = existing_supply

                        row = OrderedDict()
                        row['날짜'] = ''
                        row['의뢰번호'] = ''
                        row['업체명'] = ''
                        row['비고'] = ''
                        row['시료수'] = ''
                        row['항목명'] = exp_name
                        row['수량'] = 1
                        row['단가'] = exp_amount
                        row['공급가액'] = exp_amount
                        new_rows.append(row)
                        new_item_names.add(exp_name)

                # 기존에 있었지만 새 항목 목록에 없는 수동 추가 항목도 보존
                for old_row in old_rows_for_req:
                    old_item = old_row.get('항목명', '').strip()
                    if old_item and old_item not in new_item_names:
                        row = OrderedDict()
                        row['날짜'] = ''
                        row['의뢰번호'] = ''
                        row['업체명'] = ''
                        row['비고'] = ''
                        row['시료수'] = ''
                        row['항목명'] = old_item
                        row['수량'] = old_row.get('수량', '')
                        row['단가'] = old_row.get('단가', '')
                        row['공급가액'] = old_row.get('공급가액', '')
                        new_rows.append(row)

                # 항목이 없는 경우에도 의뢰 정보는 기록
                if not new_rows:
                    row = OrderedDict()
                    row['날짜'] = request_date
                    row['의뢰번호'] = request_number
                    row['업체명'] = client_name
                    row['비고'] = remark
                    row['시료수'] = sample_count
                    row['항목명'] = ''
                    row['수량'] = ''
                    row['단가'] = ''
                    row['공급가액'] = ''
                    new_rows.append(row)

                # 모든 행을 합치고 날짜순으로 정렬
                all_rows = other_rows + new_rows

                # 날짜순 정렬 (날짜가 없는 행은 이전 의뢰번호의 연속 행이므로 함께 이동)
                sorted_rows = []
                i = 0
                while i < len(all_rows):
                    row = all_rows[i]
                    if row.get('의뢰번호', '').strip():
                        # 의뢰번호가 있는 행 - 이 행과 연속된 항목 행들을 함께 수집
                        group = [row]
                        i += 1
                        while i < len(all_rows) and not all_rows[i].get('의뢰번호', '').strip():
                            group.append(all_rows[i])
                            i += 1
                        sorted_rows.append(group)
                    else:
                        # 의뢰번호가 없는데 앞에 의뢰번호 행이 없는 경우 (오류 상황)
                        sorted_rows.append([row])
                        i += 1

                # 각 그룹의 첫 행(의뢰번호 행)의 날짜로 정렬
                def get_sort_key(group):
                    first_row = group[0]
                    date_str = first_row.get('날짜', '').strip()
                    if date_str:
                        try:
                            return datetime.strptime(date_str, '%Y-%m-%d')
                        except:
                            pass
                    return datetime.min

                sorted_rows.sort(key=get_sort_key)

                # 그룹을 다시 평탄화
                all_rows = []
                for group in sorted_rows:
                    all_rows.extend(group)

                self._write_csv(self.settlement_csv, self.SETTLEMENT_FIELDS, all_rows)
                return True

            except Exception as e:
                print(f"정산표 CSV 업데이트 오류: {e}")
                import traceback
                traceback.print_exc()
                return False



    def _belongs_to_request(self, all_rows, row, request_number):
        """빈 의뢰번호 행이 특정 의뢰번호 그룹에 속하는지 판단"""
        idx = all_rows.index(row)
        # 위로 올라가면서 의뢰번호가 있는 행 찾기
        for i in range(idx - 1, -1, -1):
            req = all_rows[i].get('의뢰번호', '').strip()
            if req:
                return req == request_number
        return False


    # ── 항목 집계 (정산표 데이터 기반) ─────────────────────────
    def get_items_summary(self, year: int = None, month: int = None, quarter: int = None) -> Dict:
        """
        항목별 입고 수량 집계
        quarter: 1~4 (분기)
        """
        try:
            data = self._read_csv_safe(self.settlement_csv)
            if not data:
                return {}

            item_counts = {}
            for row in data:
                item_name = row.get('항목명', '').strip()
                if not item_name:
                    continue

                # 날짜 필터링
                date_str = row.get('날짜', '').strip()
                if not date_str:
                    # 같은 의뢰번호 그룹의 날짜 찾기 (빈 날짜 행)
                    pass  # 빈 날짜는 이전 행의 날짜를 따름
                
                if date_str and year:
                    try:
                        dt = datetime.strptime(date_str, '%Y-%m-%d')
                    except ValueError:
                        continue
                    if dt.year != year:
                        continue
                    if month and dt.month != month:
                        continue
                    if quarter:
                        q = (dt.month - 1) // 3 + 1
                        if q != quarter:
                            continue

                qty = 0
                try:
                    qty = int(row.get('수량', 0))
                except (ValueError, TypeError):
                    pass

                if item_name in item_counts:
                    item_counts[item_name] += qty
                else:
                    item_counts[item_name] = qty

            return item_counts

        except Exception as e:
            print(f"항목 집계 오류: {e}")
            return {}

    def get_settlement_summary(self, year: int = None, month: int = None) -> Dict:
        """정산표 요약 통계"""
        try:
            data = self._read_csv_safe(self.settlement_csv)
            if not data:
                return {'total_requests': 0, 'total_samples': 0, 'total_supply': 0}

            request_numbers = set()
            total_samples = 0
            total_supply = 0

            for row in data:
                req = row.get('의뢰번호', '').strip()
                date_str = row.get('날짜', '').strip()

                if date_str and year and month:
                    if not date_str.startswith(f'{year}-{month:02d}'):
                        continue

                if req:
                    request_numbers.add(req)
                
                samples = row.get('시료수', '')
                if samples:
                    try:
                        total_samples += int(samples)
                    except (ValueError, TypeError):
                        pass

                supply = row.get('공급가액', '')
                if supply:
                    try:
                        total_supply += int(supply)
                    except (ValueError, TypeError):
                        pass

            return {
                'total_requests': len(request_numbers),
                'total_samples': total_samples,
                'total_supply': total_supply
            }

        except Exception as e:
            print(f"정산표 요약 오류: {e}")
            return {'total_requests': 0, 'total_samples': 0, 'total_supply': 0}

    # ── 의뢰번호 체크 ─────────────────────────────────────────
    def check_missing_numbers(self, prefix: str = 'ES-DR') -> Dict:
        """
        의뢰번호 빈 번호 체크
        Returns: {
            'all_numbers': [...],  # 존재하는 번호 목록
            'missing': [...],      # 빠진 번호 목록
            'duplicates': [...],   # 중복 번호 목록
            'empty': int           # 의뢰번호 빈 행 수
        }
        """
        try:
            data = self._read_csv_safe(self.settlement_csv)
            if not data:
                return {'all_numbers': [], 'missing': [], 'duplicates': [], 'empty': 0}

            numbers = []
            empty_count = 0
            for row in data:
                req = row.get('의뢰번호', '').strip()
                if req:
                    numbers.append(req)
                elif row.get('항목명', '').strip():
                    # 항목은 있는데 의뢰번호가 없는 행은 같은 의뢰의 연속 행이므로 무시
                    pass
                elif row.get('업체명', '').strip():
                    # 업체명은 있는데 의뢰번호가 없는 경우
                    empty_count += 1

            # 중복 체크
            from collections import Counter
            counter = Counter(numbers)
            duplicates = [num for num, cnt in counter.items() if cnt > 1]

            # 빈 번호 체크 (같은 prefix 내에서)
            seq_by_prefix = {}
            for num in set(numbers):
                # ENE-YYMMDD-XXX 또는 ES-DR-YYYY-XXX 패턴
                match = re.match(r'(ENE-\d{6})-(\d{3})', num)
                if match:
                    pfx = 'ENE'
                    seq = int(match.group(2))
                else:
                    match = re.match(r'(ES-DR-\d{4})-(\d{3})', num)
                    if match:
                        pfx = match.group(1)
                        seq = int(match.group(2))
                    else:
                        continue
                
                if pfx not in seq_by_prefix:
                    seq_by_prefix[pfx] = []
                seq_by_prefix[pfx].append(seq)

            missing = []
            for pfx, seqs in seq_by_prefix.items():
                if not seqs:
                    continue
                min_seq = min(seqs)
                max_seq = max(seqs)
                all_seqs = set(range(min_seq, max_seq + 1))
                missing_seqs = sorted(all_seqs - set(seqs))
                for s in missing_seqs:
                    missing.append(f"{pfx}-{s:03d}")

            return {
                'all_numbers': sorted(set(numbers)),
                'missing': missing,
                'duplicates': duplicates,
                'empty': empty_count
            }

        except Exception as e:
            print(f"의뢰번호 체크 오류: {e}")
            return {'all_numbers': [], 'missing': [], 'duplicates': [], 'empty': 0}

    def add_unreceived_request(self, request_number: str, folder_date: str = None) -> bool:
        """미접수 의뢰번호를 정산표에 추가"""
        try:
            # 백업
            if os.path.exists(self.settlement_csv):
                shutil.copy2(self.settlement_csv, f'{self.settlement_csv}.backup')

            # 의뢰번호에서 날짜 추출
            request_date = None
            
            # folder_date가 제공되면 우선 사용
            if folder_date:
                request_date = folder_date
            elif request_number.startswith('ENE-'):
                match = re.match(r'ENE-(\d{2})(\d{2})(\d{2})-\d{3}', request_number)
                if match:
                    year = int('20' + match.group(1))
                    month = int(match.group(2))
                    day = int(match.group(3))
                    request_date = f"{year}-{month:02d}-{day:02d}"
            elif request_number.startswith('ES-DR-'):
                match = re.match(r'ES-DR-(\d{4})-\d{3}', request_number)
                if match:
                    year = int(match.group(1))
                    request_date = datetime.now().strftime('%Y-%m-%d')
            
            if not request_date:
                request_date = datetime.now().strftime('%Y-%m-%d')

            # 기존 데이터 읽기
            existing = self._read_csv_safe(self.settlement_csv)
            
            # 미접수 행 추가
            new_row = OrderedDict()
            new_row['날짜'] = request_date
            new_row['의뢰번호'] = request_number
            new_row['업체명'] = '미접수'
            new_row['비고'] = ''
            new_row['시료수'] = ''
            new_row['항목명'] = ''
            new_row['수량'] = ''
            new_row['단가'] = ''
            new_row['공급가액'] = ''
            
            all_rows = existing + [new_row]
            
            # 날짜순 정렬
            sorted_rows = []
            i = 0
            while i < len(all_rows):
                row = all_rows[i]
                if row.get('의뢰번호', '').strip():
                    group = [row]
                    i += 1
                    while i < len(all_rows) and not all_rows[i].get('의뢰번호', '').strip():
                        group.append(all_rows[i])
                        i += 1
                    sorted_rows.append(group)
                else:
                    sorted_rows.append([row])
                    i += 1
            
            def get_sort_key(group):
                first_row = group[0]
                date_str = first_row.get('날짜', '').strip()
                if date_str:
                    try:
                        return datetime.strptime(date_str, '%Y-%m-%d')
                    except:
                        pass
                return datetime.min
            
            sorted_rows.sort(key=get_sort_key)
            
            all_rows = []
            for group in sorted_rows:
                all_rows.extend(group)
            
            self._write_csv(self.settlement_csv, self.SETTLEMENT_FIELDS, all_rows)
            return True

        except Exception as e:
            print(f"미접수 추가 오류: {e}")
            import traceback
            traceback.print_exc()
            return False


    # ── 읽기/유틸 ─────────────────────────────────────────────
    def read_settlement_csv(self, limit=500):
        """정산표 CSV 읽기"""
        data = self._read_csv_safe(self.settlement_csv)
        return data[-limit:] if len(data) > limit else data

    def check_csv_files(self) -> Dict:
        """CSV 파일 상태 확인"""
        return {
            'settlement_exists': os.path.exists(self.settlement_csv),
            'items_summary_exists': os.path.exists(self.settlement_csv),
            'settlement_path': os.path.abspath(self.settlement_csv),
            'items_summary_path': os.path.abspath(self.settlement_csv)
        }

    def export_monthly_report(self, year: int, month: int, output_path: str) -> bool:
        """월간 리포트 생성"""
        try:
            summary = self.get_settlement_summary(year, month)
            items = self.get_items_summary(year, month)

            with open(output_path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                writer.writerow([f'{year}년 {month}월 정산 리포트'])
                writer.writerow([])
                writer.writerow(['총 의뢰 건수', summary['total_requests']])
                writer.writerow(['총 공급가액', f"{summary['total_supply']:,}"])
                writer.writerow([])
                writer.writerow(['분석항목', '누계 수량'])
                for item, count in sorted(items.items(), key=lambda x: x[1], reverse=True):
                    writer.writerow([item, count])

            return True
        except Exception as e:
            print(f"월간 리포트 생성 오류: {e}")
            return False

    # ── 하위 호환 (기존 코드에서 호출하는 메서드) ──────────────
    def update_items_summary_csv(self, request_number: str, client_name: str,
                                selected_items: List[str], sample_count: int,
                                item_sample_counts: dict = None) -> bool:
        """하위 호환 - 정산표에 통합되었으므로 update_settlement_csv로 위임"""
        # 이미 update_settlement_csv에서 항목별로 기록하므로 별도 처리 불필요
        return True

    def read_items_summary_csv(self, limit=100):
        """하위 호환 - 정산표 데이터를 항목정리 형태로 반환"""
        return self.read_settlement_csv(limit)
