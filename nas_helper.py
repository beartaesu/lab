# -*- coding: utf-8 -*-
import os
import re
from datetime import datetime

class NASHelper:
    def __init__(self):
        # 저장 위치 옵션
        self.save_locations = {
            'unreceived': {
                'name': '미접수',
                'path': r"\\admin\환경분석센터\2. 환경분석센터\02_일반의뢰_수질\02_미접수\2026년 일반의뢰",
                'prefix': 'ES-DR'  # 미접수 prefix
            },
            'measurer': {
                'name': '측정인 (시험기록부 및 에코랩 입력해야함)',
                'path': r"\\admin\환경분석센터\2. 환경분석센터\02_일반의뢰_수질\05_측정인 (시험기록부 및 에코랩 입력해야함)\26년도 의뢰",
                'prefix': 'ENE'  # 측정인 prefix
            }
        }
        
        # 의뢰번호 확인용 기본 경로 (측정인 폴더)
        self.default_path = self.save_locations['measurer']['path']
        
    def get_next_request_number(self, location_key='measurer'):
        """
        NAS 서버에서 마지막 의뢰번호를 확인하고 다음 번호를 생성 (날짜 상관없이 +1)
        location_key에 따라 다른 prefix 사용
        - measurer: ENE-YYMMDD-XXX (날짜는 오늘, 번호는 마지막 +1)
        - unreceived: ES-DR-YYYY-XXX
        """
        try:
            if location_key not in self.save_locations:
                location_key = 'measurer'
            
            location_info = self.save_locations[location_key]
            path = location_info['path']
            prefix = location_info['prefix']
            
            if not os.path.exists(path):
                return self._generate_default_number(location_key)
            
            # 폴더 내 모든 파일/폴더 목록 가져오기
            items = os.listdir(path)
            
            # 의뢰번호 패턴 (location에 따라 다름)
            if location_key == 'unreceived':
                # (260206, ES-DR-2026-XXX) 형식
                pattern = r'\(?\d{6},?\s*(ES-DR-\d{4}-\d{3})\)?'
            else:
                # (ENE-260206-XXX) 형식 (앞에 날짜 없음)
                pattern = r'\(?(ENE-\d{6}-\d{3})\)?'
            
            request_numbers = []
            for item in items:
                match = re.search(pattern, item)
                if match:
                    request_numbers.append(match.group(1))
            
            if not request_numbers:
                return self._generate_default_number(location_key)
            
            # 가장 최근 의뢰번호 찾기
            request_numbers.sort(reverse=True)
            last_number = request_numbers[0]
            
            # 의뢰번호 파싱 - 마지막 3자리만 추출
            parts = last_number.split('-')
            if len(parts) < 2:
                return self._generate_default_number(location_key)
            
            seq_part = int(parts[-1])  # XXX
            next_seq = seq_part + 1  # 날짜 상관없이 +1
            
            # 오늘 날짜
            today = datetime.now()
            
            if location_key == 'unreceived':
                # ES-DR-YYYY-XXX 형식
                year_str = str(today.year)
                next_number = f"{prefix}-{year_str}-{next_seq:03d}"
            else:
                # ENE-YYMMDD-XXX 형식 (날짜는 오늘, 번호는 마지막 +1)
                today_str = today.strftime('%y%m%d')
                next_number = f"{prefix}-{today_str}-{next_seq:03d}"
            
            return next_number
            
        except Exception as e:
            print(f"NAS 접근 오류: {e}")
            return self._generate_default_number(location_key)
    
    def _generate_default_number(self, location_key='measurer'):
        """
        NAS 접근 실패 시 기본 의뢰번호 생성
        """
        if location_key not in self.save_locations:
            location_key = 'measurer'
        
        prefix = self.save_locations[location_key]['prefix']
        
        if location_key == 'unreceived':
            # ES-DR-2026-001
            today = datetime.now()
            year_str = str(today.year)
            return f"{prefix}-{year_str}-001"
        else:
            # ENE-001 (날짜 없음)
            return f"{prefix}-001"
    
    def get_last_request_numbers(self, count=10, location_key=None):
        """
        최근 의뢰번호 목록 반환
        location_key가 지정되면 해당 위치만, 없으면 모든 위치
        """
        try:
            all_request_numbers = []
            
            # location_key가 지정되면 해당 위치만, 아니면 모든 위치
            locations_to_check = {location_key: self.save_locations[location_key]} if location_key and location_key in self.save_locations else self.save_locations
            
            for loc_key, location_info in locations_to_check.items():
                path = location_info['path']
                if os.path.exists(path):
                    items = os.listdir(path)
                    
                    # 위치에 따라 다른 패턴 사용
                    if loc_key == 'unreceived':
                        # (260206, ES-DR-2026-XXX) 형식
                        pattern = r'\(?\d{6},?\s*(ES-DR-\d{4}-\d{3})\)?'
                    else:
                        # (ENE-260206-XXX) 형식 (앞에 날짜 없음)
                        pattern = r'\(?(ENE-\d{6}-\d{3})\)?'
                    
                    for item in items:
                        match = re.search(pattern, item)
                        if match:
                            all_request_numbers.append(match.group(1))
            
            all_request_numbers.sort(reverse=True)
            return all_request_numbers[:count]
            
        except Exception as e:
            print(f"NAS 접근 오류: {e}")
            return []
    
    def check_nas_connection(self):
        """
        NAS 연결 상태 확인 (두 폴더 중 하나라도 접근 가능하면 True)
        """
        for location_key, location_info in self.save_locations.items():
            if os.path.exists(location_info['path']):
                return True
        return False
    
    def get_save_path(self, location_key, client_name, client_id):
        """
        선택한 위치의 전체 저장 경로 반환
        폴더명: (YYMMDD, 의뢰번호) 업체명
        """
        if location_key not in self.save_locations:
            location_key = 'measurer'  # 기본값
        
        base_path = self.save_locations[location_key]['path']
        
        # 오늘 날짜 (YYMMDD 형식)
        today_str = datetime.now().strftime('%y%m%d')
        
        # 폴더명: (YYMMDD, 의뢰번호) 업체명
        folder_name = f"({today_str}, {client_id}) {client_name}"
        
        return os.path.join(base_path, folder_name)
    
    def get_save_path_with_date(self, location_key, client_name, client_id, date_str):
        """
        선택한 위치의 전체 저장 경로 반환 (날짜 지정)
        측정인: (ENE-YYMMDD-XXX) 업체명
        미접수: (YYMMDD, ES-DR-YYYY-XXX) 업체명
        """
        if location_key not in self.save_locations:
            location_key = 'measurer'  # 기본값
        
        base_path = self.save_locations[location_key]['path']
        
        # 폴더명 생성
        if location_key == 'measurer':
            # 측정인: 의뢰번호에 이미 날짜가 있으므로 날짜 중복 제거
            folder_name = f"({client_id}) {client_name}"
        else:
            # 미접수: (YYMMDD, 의뢰번호) 형식
            folder_name = f"({date_str}, {client_id}) {client_name}"
        
        return os.path.join(base_path, folder_name)
    
    def get_location_options(self):
        """
        저장 위치 옵션 반환 (웹 UI용)
        """
        return [
            {'key': key, 'name': info['name'], 'connected': os.path.exists(info['path'])}
            for key, info in self.save_locations.items()
        ]
