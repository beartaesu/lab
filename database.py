# -*- coding: utf-8 -*-
import sqlite3
import os
from datetime import datetime, date
from typing import Dict, List, Tuple

class AnalysisDatabase:
    def __init__(self, db_path='analysis_data.db'):
        self.db_path = db_path
        self.init_database()
        
        # 기본항목 정의
        self.basic_items = ['pH', 'SS', 'BOD', 'T-N', 'T-P', 'TOC']
        
    def init_database(self):
        """데이터베이스 초기화"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        # 의뢰 기본 정보 테이블
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                request_number TEXT UNIQUE NOT NULL,
                client_name TEXT NOT NULL,
                sample_count INTEGER NOT NULL,
                save_location TEXT NOT NULL,
                created_date DATE NOT NULL,
                created_time DATETIME NOT NULL
            )
        ''')
        
        # 분석항목 상세 테이블
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS analysis_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                request_id INTEGER NOT NULL,
                item_name TEXT NOT NULL,
                is_basic_item BOOLEAN NOT NULL DEFAULT 0,
                FOREIGN KEY (request_id) REFERENCES requests (id)
            )
        ''')
        
        # 기본항목 누계 통계 테이블 (월별)
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS monthly_stats (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                item_name TEXT NOT NULL,
                total_count INTEGER NOT NULL DEFAULT 0,
                UNIQUE(year, month, item_name)
            )
        ''')
        
        # 업체 프리셋 테이블 (업체명상세 기준으로 저장)
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS client_presets (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_name TEXT UNIQUE NOT NULL,  -- 실제로는 업체명상세 저장
                default_sample_count INTEGER DEFAULT 5,
                default_save_location TEXT DEFAULT 'measurer',
                last_used_date DATETIME,
                use_count INTEGER DEFAULT 0,
                created_date DATETIME NOT NULL
            )
        ''')
        
        # 업체별 기본 분석항목 테이블
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS client_default_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER NOT NULL,
                item_name TEXT NOT NULL,
                FOREIGN KEY (client_id) REFERENCES client_presets (id),
                UNIQUE(client_id, item_name)
            )
        ''')
        
        conn.commit()
        conn.close()
    
    def save_request_data(self, request_number: str, client_name: str, 
                         selected_items: List[str], sample_count: int, 
                         save_location: str) -> bool:
        """의뢰 데이터 저장 (기존 의뢰번호가 있으면 삭제 후 재저장)"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            now = datetime.now()
            today = now.date()
            
            # 기존 의뢰번호가 있는지 확인
            cursor.execute('SELECT id FROM requests WHERE request_number = ?', (request_number,))
            existing_request = cursor.fetchone()
            
            if existing_request:
                old_request_id = existing_request[0]
                # 기존 통계에서 차감 (기존 데이터 조회)
                self._remove_old_stats(cursor, old_request_id)
                # 기존 분석항목 삭제
                cursor.execute('DELETE FROM analysis_items WHERE request_id = ?', (old_request_id,))
                # 기존 의뢰 삭제
                cursor.execute('DELETE FROM requests WHERE id = ?', (old_request_id,))
            
            # 의뢰 기본 정보 저장
            cursor.execute('''
                INSERT INTO requests 
                (request_number, client_name, sample_count, save_location, created_date, created_time)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (request_number, client_name, sample_count, save_location, today, now))
            
            request_id = cursor.lastrowid
            
            # 분석항목 저장
            for item in selected_items:
                is_basic = item in self.basic_items
                cursor.execute('''
                    INSERT INTO analysis_items (request_id, item_name, is_basic_item)
                    VALUES (?, ?, ?)
                ''', (request_id, item, is_basic))
            
            # 기본항목 월별 통계 업데이트
            self._update_monthly_stats(cursor, selected_items, sample_count, today)
            
            # 업체 프리셋 자동 저장/업데이트
            self._update_client_preset(cursor, client_name, selected_items, sample_count, save_location, now)
            
            conn.commit()
            conn.close()
            return True
            
        except Exception as e:
            print(f"데이터 저장 오류: {e}")
            return False
    
    def _remove_old_stats(self, cursor, request_id: int):
        """기존 의뢰의 통계 데이터 차감"""
        # 기존 의뢰 정보 조회
        cursor.execute('''
            SELECT sample_count, created_date
            FROM requests
            WHERE id = ?
        ''', (request_id,))
        
        result = cursor.fetchone()
        if not result:
            return
        
        old_sample_count, created_date_str = result
        created_date = datetime.strptime(created_date_str, '%Y-%m-%d').date()
        year = created_date.year
        month = created_date.month
        
        # 기존 분석항목 조회
        cursor.execute('''
            SELECT item_name
            FROM analysis_items
            WHERE request_id = ? AND is_basic_item = 1
        ''', (request_id,))
        
        old_items = [row[0] for row in cursor.fetchall()]
        
        # 통계에서 차감
        for item in old_items:
            cursor.execute('''
                UPDATE monthly_stats 
                SET total_count = total_count - ?
                WHERE year = ? AND month = ? AND item_name = ?
            ''', (old_sample_count, year, month, item))
            
            # 0 이하가 되면 0으로 설정
            cursor.execute('''
                UPDATE monthly_stats 
                SET total_count = 0
                WHERE year = ? AND month = ? AND item_name = ? AND total_count < 0
            ''', (year, month, item))
    
    def _update_monthly_stats(self, cursor, selected_items: List[str], 
                            sample_count: int, request_date: date):
        """월별 기본항목 통계 업데이트"""
        year = request_date.year
        month = request_date.month
        
        for item in selected_items:
            if item in self.basic_items:
                # 해당 월의 기본항목 누계 증가 (시료 개수만큼)
                cursor.execute('''
                    INSERT OR IGNORE INTO monthly_stats (year, month, item_name, total_count)
                    VALUES (?, ?, ?, 0)
                ''', (year, month, item))
                
                cursor.execute('''
                    UPDATE monthly_stats 
                    SET total_count = total_count + ?
                    WHERE year = ? AND month = ? AND item_name = ?
                ''', (sample_count, year, month, item))
    
    def get_monthly_stats(self, year: int = None, month: int = None) -> Dict:
        """월별 기본항목 통계 조회"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        if year is None:
            year = datetime.now().year
        if month is None:
            month = datetime.now().month
        
        cursor.execute('''
            SELECT item_name, total_count 
            FROM monthly_stats 
            WHERE year = ? AND month = ?
            ORDER BY item_name
        ''', (year, month))
        
        results = cursor.fetchall()
        conn.close()
        
        # 기본항목 모두 포함 (0개인 것도)
        stats = {item: 0 for item in self.basic_items}
        for item_name, count in results:
            if item_name in self.basic_items:
                stats[item_name] = count
        
        return {
            'year': year,
            'month': month,
            'item_stats': stats,
            'total': sum(stats.values())
        }
    
    def get_yearly_stats(self, year: int = None) -> Dict:
        """연간 기본항목 통계 조회"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        if year is None:
            year = datetime.now().year
        
        cursor.execute('''
            SELECT item_name, SUM(total_count) as yearly_total
            FROM monthly_stats 
            WHERE year = ?
            GROUP BY item_name
            ORDER BY item_name
        ''', (year,))
        
        results = cursor.fetchall()
        conn.close()
        
        # 기본항목 모두 포함
        stats = {item: 0 for item in self.basic_items}
        for item_name, count in results:
            if item_name in self.basic_items:
                stats[item_name] = count
        
        return {
            'year': year,
            'item_stats': stats,
            'total': sum(stats.values())
        }
    
    def get_recent_requests(self, limit: int = 10) -> List[Dict]:
        """최근 의뢰 목록 조회"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT r.request_number, r.client_name, r.sample_count, 
                   r.save_location, r.created_date,
                   COUNT(ai.id) as item_count,
                   COUNT(CASE WHEN ai.is_basic_item = 1 THEN 1 END) as basic_item_count
            FROM requests r
            LEFT JOIN analysis_items ai ON r.id = ai.request_id
            GROUP BY r.id
            ORDER BY r.created_time DESC
            LIMIT ?
        ''', (limit,))
        
        results = cursor.fetchall()
        conn.close()
        
        requests = []
        for row in results:
            requests.append({
                'request_number': row[0],
                'client_name': row[1],
                'sample_count': row[2],
                'save_location': row[3],
                'created_date': row[4],
                'item_count': row[5],
                'basic_item_count': row[6]
            })
        
        return requests
    
    def get_all_time_stats(self) -> Dict:
        """전체 기간 통계"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT item_name, SUM(total_count) as total
            FROM monthly_stats 
            GROUP BY item_name
            ORDER BY item_name
        ''', )
        
        results = cursor.fetchall()
        conn.close()
        
        stats = {item: 0 for item in self.basic_items}
        for item_name, count in results:
            if item_name in self.basic_items:
                stats[item_name] = count
        
        return {
            'item_stats': stats,
            'total': sum(stats.values())
        }
    
    def get_monthly_trend(self, months: int = 12) -> List[Dict]:
        """최근 N개월 트렌드 데이터"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT year, month, item_name, total_count
            FROM monthly_stats 
            ORDER BY year DESC, month DESC
            LIMIT ?
        ''', (months * len(self.basic_items),))
        
        results = cursor.fetchall()
        conn.close()
        
        # 월별로 그룹화
        monthly_data = {}
        for year, month, item_name, count in results:
            key = f"{year}-{month:02d}"
            if key not in monthly_data:
                monthly_data[key] = {item: 0 for item in self.basic_items}
            if item_name in self.basic_items:
                monthly_data[key][item_name] = count
        
        # 리스트로 변환 (최신순)
        trend_data = []
        for key in sorted(monthly_data.keys(), reverse=True)[:months]:
            year, month = key.split('-')
            trend_data.append({
                'year': int(year),
                'month': int(month),
                'item_stats': monthly_data[key],
                'total': sum(monthly_data[key].values())
            })
        
        return trend_data

    
    def _update_client_preset(self, cursor, client_name: str, selected_items: List[str],
                              sample_count: int, save_location: str, last_used: datetime):
        """업체 프리셋 자동 저장/업데이트"""
        # 업체 정보 저장 또는 업데이트
        cursor.execute('''
            INSERT INTO client_presets (client_name, default_sample_count, default_save_location, 
                                       last_used_date, use_count, created_date)
            VALUES (?, ?, ?, ?, 1, ?)
            ON CONFLICT(client_name) DO UPDATE SET
                default_sample_count = ?,
                default_save_location = ?,
                last_used_date = ?,
                use_count = use_count + 1
        ''', (client_name, sample_count, save_location, last_used, last_used,
              sample_count, save_location, last_used))
        
        # 업체 ID 가져오기
        cursor.execute('SELECT id FROM client_presets WHERE client_name = ?', (client_name,))
        client_id = cursor.fetchone()[0]
        
        # 기존 분석항목 삭제
        cursor.execute('DELETE FROM client_default_items WHERE client_id = ?', (client_id,))
        
        # 새로운 분석항목 저장
        for item in selected_items:
            cursor.execute('''
                INSERT INTO client_default_items (client_id, item_name)
                VALUES (?, ?)
            ''', (client_id, item))
    
    def get_client_preset(self, client_name: str) -> Dict:
        """업체 프리셋 조회"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT id, default_sample_count, default_save_location, use_count
            FROM client_presets
            WHERE client_name = ?
        ''', (client_name,))
        
        result = cursor.fetchone()
        
        if not result:
            conn.close()
            return None
        
        client_id, sample_count, save_location, use_count = result
        
        # 분석항목 조회
        cursor.execute('''
            SELECT item_name
            FROM client_default_items
            WHERE client_id = ?
            ORDER BY item_name
        ''', (client_id,))
        
        items = [row[0] for row in cursor.fetchall()]
        
        conn.close()
        
        return {
            'client_name': client_name,
            'sample_count': sample_count,
            'save_location': save_location,
            'items': items,
            'use_count': use_count
        }
    
    def get_all_client_presets(self, limit: int = 50) -> List[Dict]:
        """모든 업체 프리셋 조회 (최근 사용순)"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT cp.id, cp.client_name, cp.default_sample_count, 
                   cp.default_save_location, cp.use_count, cp.last_used_date,
                   COUNT(cdi.id) as item_count
            FROM client_presets cp
            LEFT JOIN client_default_items cdi ON cp.id = cdi.client_id
            GROUP BY cp.id
            ORDER BY cp.last_used_date DESC
            LIMIT ?
        ''', (limit,))
        
        results = cursor.fetchall()
        conn.close()
        
        presets = []
        for row in results:
            presets.append({
                'id': row[0],
                'client_name': row[1],
                'sample_count': row[2],
                'save_location': row[3],
                'use_count': row[4],
                'last_used_date': row[5],
                'item_count': row[6]
            })
        
        return presets
    
    def search_clients(self, query: str) -> List[str]:
        """업체명 검색 (자동완성용)"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            SELECT client_name
            FROM client_presets
            WHERE client_name LIKE ?
            ORDER BY use_count DESC, last_used_date DESC
            LIMIT 10
        ''', (f'%{query}%',))
        
        results = [row[0] for row in cursor.fetchall()]
        conn.close()
        
        return results
    
    def delete_client_preset(self, client_name: str) -> bool:
        """업체 프리셋 삭제"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            cursor.execute('SELECT id FROM client_presets WHERE client_name = ?', (client_name,))
            result = cursor.fetchone()
            
            if result:
                client_id = result[0]
                cursor.execute('DELETE FROM client_default_items WHERE client_id = ?', (client_id,))
                cursor.execute('DELETE FROM client_presets WHERE id = ?', (client_id,))
                conn.commit()
            
            conn.close()
            return True
        except Exception as e:
            print(f"프리셋 삭제 오류: {e}")
            return False
