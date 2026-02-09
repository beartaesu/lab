# -*- coding: utf-8 -*-
import csv
import os
from datetime import datetime
from typing import List, Dict
import shutil

class CSVManager:
    def __init__(self):
        # CSV 파일 경로 설정
        self.settlement_csv = '정산표.csv'
        self.items_summary_csv = '항목정리.csv'
        
    def update_settlement_csv(self, request_number: str, client_name: str, 
                             selected_items: List[str], sample_count: int,
                             save_location: str) -> bool:
        """
        정산표 CSV 업데이트 (기존 의뢰번호가 있으면 제거 후 추가)
        형식: 날짜, 의뢰번호, 기관명, 시료수, 항목수, 저장위치, 기본항목수
        """
        try:
            # 파일이 없으면 헤더 생성
            file_exists = os.path.exists(self.settlement_csv)
            
            # 백업 생성 (기존 파일이 있는 경우)
            if file_exists:
                backup_path = f'{self.settlement_csv}.backup'
                shutil.copy2(self.settlement_csv, backup_path)
                
                # 기존 데이터 읽기 및 중복 제거
                existing_data = []
                # 여러 인코딩 시도
                for encoding in ['utf-8-sig', 'utf-8', 'cp949', 'euc-kr']:
                    try:
                        with open(self.settlement_csv, 'r', encoding=encoding) as f:
                            reader = csv.DictReader(f)
                            for row in reader:
                                # 같은 의뢰번호가 아닌 것만 유지
                                if row.get('의뢰번호') != request_number:
                                    existing_data.append(row)
                        break  # 성공하면 루프 종료
                    except UnicodeDecodeError:
                        existing_data = []
                        continue
                
                # 파일 다시 쓰기 (중복 제거된 데이터)
                with open(self.settlement_csv, 'w', newline='', encoding='utf-8-sig') as f:
                    if existing_data:
                        fieldnames = existing_data[0].keys()
                        writer = csv.DictWriter(f, fieldnames=fieldnames)
                        writer.writeheader()
                        writer.writerows(existing_data)
            
            # 기본항목 확인
            basic_items = ['pH', 'SS', 'BOD', 'T-N', 'T-P', 'TOC']
            basic_item_count = sum(1 for item in selected_items if item in basic_items)
            
            # CSV에 추가
            with open(self.settlement_csv, 'a', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                
                # 헤더 작성 (파일이 새로 생성된 경우)
                if not file_exists:
                    writer.writerow([
                        '날짜', '의뢰번호', '기관명', '시료수', '전체항목수', 
                        '기본항목수', '저장위치', '생성시간'
                    ])
                
                # 데이터 추가
                today = datetime.now()
                location_name = '미접수' if save_location == 'unreceived' else '측정인'
                
                writer.writerow([
                    today.strftime('%Y-%m-%d'),
                    request_number,
                    client_name,
                    sample_count,
                    len(selected_items),
                    basic_item_count,
                    location_name,
                    today.strftime('%Y-%m-%d %H:%M:%S')
                ])
            
            return True
            
        except Exception as e:
            print(f"정산표 CSV 업데이트 오류: {e}")
            return False
    
    def update_items_summary_csv(self, request_number: str, client_name: str,
                                selected_items: List[str], sample_count: int) -> bool:
        """
        항목정리 CSV 업데이트 (기존 의뢰번호가 있으면 제거 후 추가)
        형식: 의뢰번호, 기관명, 항목명, 시료수, 날짜
        각 항목마다 한 행씩 추가
        """
        try:
            # 파일이 없으면 헤더 생성
            file_exists = os.path.exists(self.items_summary_csv)
            
            # 백업 생성
            if file_exists:
                backup_path = f'{self.items_summary_csv}.backup'
                shutil.copy2(self.items_summary_csv, backup_path)
                
                # 기존 데이터 읽기 및 중복 제거
                existing_data = []
                # 여러 인코딩 시도
                for encoding in ['utf-8-sig', 'utf-8', 'cp949', 'euc-kr']:
                    try:
                        with open(self.items_summary_csv, 'r', encoding=encoding) as f:
                            reader = csv.DictReader(f)
                            for row in reader:
                                # 같은 의뢰번호가 아닌 것만 유지
                                if row.get('의뢰번호') != request_number:
                                    existing_data.append(row)
                        break  # 성공하면 루프 종료
                    except UnicodeDecodeError:
                        existing_data = []
                        continue
                
                # 파일 다시 쓰기 (중복 제거된 데이터)
                with open(self.items_summary_csv, 'w', newline='', encoding='utf-8-sig') as f:
                    if existing_data:
                        fieldnames = existing_data[0].keys()
                        writer = csv.DictWriter(f, fieldnames=fieldnames)
                        writer.writeheader()
                        writer.writerows(existing_data)
            
            # CSV에 추가
            with open(self.items_summary_csv, 'a', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                
                # 헤더 작성 (파일이 새로 생성된 경우)
                if not file_exists:
                    writer.writerow([
                        '날짜', '의뢰번호', '기관명', '분석항목', '시료수', '기본항목여부'
                    ])
                
                # 각 항목마다 행 추가
                today = datetime.now().strftime('%Y-%m-%d')
                basic_items = ['pH', 'SS', 'BOD', 'T-N', 'T-P', 'TOC']
                
                for item in selected_items:
                    is_basic = '기본' if item in basic_items else '추가'
                    writer.writerow([
                        today,
                        request_number,
                        client_name,
                        item,
                        sample_count,
                        is_basic
                    ])
            
            return True
            
        except Exception as e:
            print(f"항목정리 CSV 업데이트 오류: {e}")
            return False
    
    def get_settlement_summary(self, year: int = None, month: int = None) -> Dict:
        """정산표 요약 통계"""
        try:
            if not os.path.exists(self.settlement_csv):
                return {'total_requests': 0, 'total_samples': 0, 'total_items': 0}
            
            total_requests = 0
            total_samples = 0
            total_items = 0
            
            with open(self.settlement_csv, 'r', encoding='utf-8-sig') as f:
                reader = csv.DictReader(f)
                
                for row in reader:
                    # 연월 필터링
                    if year and month:
                        date_str = row.get('날짜', '')
                        if not date_str.startswith(f'{year}-{month:02d}'):
                            continue
                    
                    total_requests += 1
                    total_samples += int(row.get('시료수', 0))
                    total_items += int(row.get('전체항목수', 0))
            
            return {
                'total_requests': total_requests,
                'total_samples': total_samples,
                'total_items': total_items
            }
            
        except Exception as e:
            print(f"정산표 요약 오류: {e}")
            return {'total_requests': 0, 'total_samples': 0, 'total_items': 0}
    
    def get_items_summary(self, year: int = None, month: int = None) -> Dict:
        """항목정리 요약 통계"""
        try:
            if not os.path.exists(self.items_summary_csv):
                return {}
            
            item_counts = {}
            
            with open(self.items_summary_csv, 'r', encoding='utf-8-sig') as f:
                reader = csv.DictReader(f)
                
                for row in reader:
                    # 연월 필터링
                    if year and month:
                        date_str = row.get('날짜', '')
                        if not date_str.startswith(f'{year}-{month:02d}'):
                            continue
                    
                    item_name = row.get('분석항목', '')
                    sample_count = int(row.get('시료수', 0))
                    
                    if item_name:
                        item_counts[item_name] = item_counts.get(item_name, 0) + sample_count
            
            return item_counts
            
        except Exception as e:
            print(f"항목정리 요약 오류: {e}")
            return {}
    
    def export_monthly_report(self, year: int, month: int, output_path: str) -> bool:
        """월간 리포트 생성"""
        try:
            settlement_summary = self.get_settlement_summary(year, month)
            items_summary = self.get_items_summary(year, month)
            
            with open(output_path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                
                # 정산 요약
                writer.writerow([f'{year}년 {month}월 정산 리포트'])
                writer.writerow([])
                writer.writerow(['총 의뢰 건수', settlement_summary['total_requests']])
                writer.writerow(['총 시료 수', settlement_summary['total_samples']])
                writer.writerow(['총 분석항목 수', settlement_summary['total_items']])
                writer.writerow([])
                
                # 항목별 상세
                writer.writerow(['분석항목', '누계 시료수'])
                for item, count in sorted(items_summary.items(), key=lambda x: x[1], reverse=True):
                    writer.writerow([item, count])
            
            return True
            
        except Exception as e:
            print(f"월간 리포트 생성 오류: {e}")
            return False
    
    def check_csv_files(self) -> Dict:
        """CSV 파일 상태 확인"""
        return {
            'settlement_exists': os.path.exists(self.settlement_csv),
            'items_summary_exists': os.path.exists(self.items_summary_csv),
            'settlement_path': os.path.abspath(self.settlement_csv),
            'items_summary_path': os.path.abspath(self.items_summary_csv)
        }
    
    def read_settlement_csv(self, limit=100):
        """정산표 CSV 읽기 (최근 N개)"""
        try:
            if not os.path.exists(self.settlement_csv):
                return []
            
            data = []
            # 여러 인코딩 시도
            for encoding in ['utf-8-sig', 'utf-8', 'cp949', 'euc-kr']:
                try:
                    with open(self.settlement_csv, 'r', encoding=encoding) as f:
                        reader = csv.DictReader(f)
                        for row in reader:
                            data.append(row)
                    break  # 성공하면 루프 종료
                except UnicodeDecodeError:
                    data = []  # 실패하면 초기화하고 다음 인코딩 시도
                    continue
            
            # 최근 데이터부터 반환
            return data[-limit:] if len(data) > limit else data
            
        except Exception as e:
            print(f"정산표 읽기 오류: {e}")
            return []
    
    def read_items_summary_csv(self, limit=100):
        """항목정리 CSV 읽기 (최근 N개)"""
        try:
            if not os.path.exists(self.items_summary_csv):
                return []
            
            data = []
            # 여러 인코딩 시도
            for encoding in ['utf-8-sig', 'utf-8', 'cp949', 'euc-kr']:
                try:
                    with open(self.items_summary_csv, 'r', encoding=encoding) as f:
                        reader = csv.DictReader(f)
                        for row in reader:
                            data.append(row)
                    break  # 성공하면 루프 종료
                except UnicodeDecodeError:
                    data = []  # 실패하면 초기화하고 다음 인코딩 시도
                    continue
            
            # 최근 데이터부터 반환
            return data[-limit:] if len(data) > limit else data
            
        except Exception as e:
            print(f"항목정리 읽기 오류: {e}")
            return []
