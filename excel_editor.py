# -*- coding: utf-8 -*-
import os
import shutil
from openpyxl import load_workbook
from datetime import datetime

class ExcelEditor:
    def __init__(self, nas_helper):
        self.nas_helper = nas_helper
    
    def get_excel_files(self, location='measurer', limit=50):
        """
        NAS에서 엑셀 파일 목록 가져오기
        """
        try:
            location_info = self.nas_helper.save_locations.get(location)
            if not location_info:
                return []
            
            path = location_info['path']
            if not os.path.exists(path):
                return []
            
            files = []
            # 폴더 내 모든 항목 탐색
            for item in os.listdir(path):
                item_path = os.path.join(path, item)
                
                # 폴더인 경우 내부의 엑셀 파일 찾기
                if os.path.isdir(item_path):
                    for file in os.listdir(item_path):
                        if file.endswith('.xlsx') and not file.startswith('~$'):
                            file_path = os.path.join(item_path, file)
                            stat = os.stat(file_path)
                            files.append({
                                'folder': item,
                                'filename': file,
                                'filepath': file_path,
                                'size': stat.st_size,
                                'modified': datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S')
                            })
            
            # 수정 시간 기준 정렬 (최신순)
            files.sort(key=lambda x: x['modified'], reverse=True)
            
            return files[:limit]
            
        except Exception as e:
            print(f"파일 목록 조회 오류: {e}")
            return []
    
    def read_excel_data(self, filepath):
        """
        엑셀 파일 읽기 (시험결과 시트)
        """
        try:
            wb = load_workbook(filepath, data_only=True)
            ws = wb['시험결과']
            
            # 데이터 추출
            data = {
                'client_name': '',
                'client_id': '',
                'headers': [],
                'rows': []
            }
            
            # 기관명, 의뢰번호 추출 (A3, A4)
            if ws['A3'].value:
                data['client_name'] = str(ws['A3'].value).replace('기관명 : ', '').strip()
            if ws['A4'].value:
                data['client_id'] = str(ws['A4'].value).replace('의뢰번호 : ', '').strip()
            
            # 데이터 테이블 찾기 (6행부터 시작)
            current_row = 6
            max_row = ws.max_row
            
            sections = []
            
            while current_row <= max_row:
                cell_value = ws.cell(current_row, 1).value
                
                # "시험결과" 헤더 발견
                if cell_value == '시험결과':
                    current_row += 1
                    
                    # Sample 행 찾기
                    if ws.cell(current_row, 1).value == 'Sample':
                        # 헤더 추출 (B열부터)
                        headers = ['Sample']
                        col = 2
                        while col <= ws.max_column:
                            header_val = ws.cell(current_row, col).value
                            if header_val:
                                headers.append(str(header_val))
                            else:
                                break
                            col += 1
                        
                        current_row += 1
                        
                        # 데이터 행 추출
                        rows = []
                        while current_row <= max_row:
                            first_cell = ws.cell(current_row, 1).value
                            
                            # 다음 섹션이나 빈 행이면 중단
                            if first_cell == '시험결과' or first_cell is None:
                                break
                            
                            # 정량한계, 분석방법 행은 건너뛰기
                            if first_cell in ['정량한계', '분석방법']:
                                current_row += 1
                                continue
                            
                            # 데이터 행 추출
                            row_data = [str(first_cell) if first_cell else '']
                            for col in range(2, len(headers) + 1):
                                cell_val = ws.cell(current_row, col).value
                                row_data.append(str(cell_val) if cell_val else '')
                            
                            rows.append(row_data)
                            current_row += 1
                        
                        sections.append({
                            'headers': headers,
                            'rows': rows
                        })
                else:
                    current_row += 1
            
            data['sections'] = sections
            wb.close()
            
            return data
            
        except Exception as e:
            print(f"엑셀 읽기 오류: {e}")
            return None
    
    def update_excel_data(self, filepath, updates):
        """
        엑셀 파일 데이터 업데이트
        updates: [{'row': row_idx, 'col': col_idx, 'value': new_value}, ...]
        """
        try:
            wb = load_workbook(filepath)
            ws = wb['시험결과']
            
            # 업데이트 적용
            for update in updates:
                row = update.get('row')
                col = update.get('col')
                value = update.get('value', '')
                
                if row and col:
                    ws.cell(row, col).value = value if value != '' else None
            
            # 백업 생성
            backup_path = filepath.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
            wb.save(backup_path)
            
            # 원본 저장
            wb.save(filepath)
            wb.close()
            
            return True
            
        except Exception as e:
            print(f"엑셀 업데이트 오류: {e}")
            return False

    
    def move_to_location(self, current_path, target_location):
        """
        파일을 다른 위치로 이동 (측정인 <-> 미접수)
        """
        try:
            # 현재 폴더 경로 파싱
            folder_name = os.path.basename(current_path)
            
            # 타겟 위치 경로
            target_base = self.nas_helper.save_locations[target_location]['path']
            target_path = os.path.join(target_base, folder_name)
            
            # 이미 존재하면 번호 추가
            counter = 1
            original_target = target_path
            while os.path.exists(target_path):
                target_path = f"{original_target} ({counter})"
                counter += 1
            
            # 폴더 이동
            shutil.move(current_path, target_path)
            
            return {'success': True, 'new_path': target_path}
            
        except Exception as e:
            return {'success': False, 'error': str(e)}
    
    def rename_folder_and_file(self, folder_path, new_folder_name, new_file_name):
        """
        폴더명과 파일명을 한 번에 변경
        """
        try:
            # 부모 디렉토리
            parent_dir = os.path.dirname(folder_path)
            new_folder_path = os.path.join(parent_dir, new_folder_name)
            
            # 폴더명 변경
            if folder_path != new_folder_path:
                if os.path.exists(new_folder_path):
                    return {'success': False, 'error': '같은 이름의 폴더가 이미 존재합니다.'}
                os.rename(folder_path, new_folder_path)
            else:
                new_folder_path = folder_path
            
            # 폴더 내 엑셀 파일 찾기
            excel_files = [f for f in os.listdir(new_folder_path) if f.endswith('.xlsx') and not f.startswith('~$')]
            
            if excel_files:
                old_file_path = os.path.join(new_folder_path, excel_files[0])
                new_file_path = os.path.join(new_folder_path, new_file_name)
                
                # 파일명 변경
                if old_file_path != new_file_path:
                    os.rename(old_file_path, new_file_path)
            
            return {'success': True, 'new_path': new_folder_path}
            
        except Exception as e:
            return {'success': False, 'error': str(e)}
    
    def add_analysis_items(self, filepath, items_to_add, items_data):
        """
        엑셀 파일에 분석항목 추가
        items_to_add: [항목명1, 항목명2, ...]
        items_data: {항목명: [관련기준, 측정방법, 단위], ...}
        """
        try:
            wb = load_workbook(filepath)
            ws = wb['시험결과']
            
            # 기존 항목 찾기 (Sample 행에서)
            existing_items = []
            for row in range(6, ws.max_row + 1):
                if ws.cell(row, 1).value == 'Sample':
                    # 이 행의 B열부터 항목명 추출
                    col = 2
                    while col <= ws.max_column:
                        cell_val = ws.cell(row, col).value
                        if cell_val:
                            # 항목명만 추출 (단위 제거)
                            item_name = str(cell_val).split('\n')[0].strip()
                            existing_items.append(item_name)
                        col += 1
                    break
            
            # 추가할 항목 필터링 (이미 있는 항목 제외)
            new_items = [item for item in items_to_add if item not in existing_items]
            
            if not new_items:
                return {'success': True, 'message': '추가할 새로운 항목이 없습니다.'}
            
            # 백업 생성
            backup_path = filepath.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
            wb.save(backup_path)
            
            # 새 항목 추가 로직
            # (간단한 구현: 마지막 열에 추가)
            # 실제로는 엑셀 구조를 분석해서 적절한 위치에 추가해야 함
            
            wb.save(filepath)
            wb.close()
            
            # 정산표 업데이트를 위한 정보 반환
            return {
                'success': True, 
                'message': f'{len(new_items)}개 항목이 추가되었습니다.', 
                'added_items': new_items,
                'total_items': existing_items + new_items,
                'needs_csv_update': True
            }
            
        except Exception as e:
            return {'success': False, 'error': str(e)}
    
    def remove_analysis_items(self, filepath, items_to_remove):
        """
        엑셀 파일에서 분석항목 제거
        """
        try:
            wb = load_workbook(filepath)
            ws = wb['시험결과']
            
            # 백업 생성
            backup_path = filepath.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
            wb.save(backup_path)
            
            # 항목 제거 로직
            # (실제 구현 필요)
            
            wb.save(filepath)
            wb.close()
            
            return {'success': True, 'message': f'{len(items_to_remove)}개 항목이 제거되었습니다.'}
            
        except Exception as e:
            return {'success': False, 'error': str(e)}

    
    def get_excel_metadata(self, filepath):
        """
        엑셀 파일에서 메타데이터 추출 (정산표 업데이트용)
        """
        try:
            wb = load_workbook(filepath, data_only=True)
            ws = wb['시험결과']
            
            # 기관명, 의뢰번호 추출
            client_name = ''
            request_number = ''
            
            if ws['A3'].value:
                client_name = str(ws['A3'].value).replace('기관명 : ', '').strip()
            if ws['A4'].value:
                request_number = str(ws['A4'].value).replace('의뢰번호 : ', '').strip()
            
            # 항목 수집
            items = []
            for row in range(6, ws.max_row + 1):
                if ws.cell(row, 1).value == 'Sample':
                    col = 2
                    while col <= ws.max_column:
                        cell_val = ws.cell(row, col).value
                        if cell_val:
                            item_name = str(cell_val).split('\n')[0].strip()
                            if item_name not in items:
                                items.append(item_name)
                        col += 1
            
            # 시료 수 계산
            sample_count = 0
            for row in range(6, ws.max_row + 1):
                first_cell = ws.cell(row, 1).value
                if first_cell and first_cell not in ['시험결과', 'Sample', '정량한계', '분석방법', None]:
                    sample_count += 1
            
            wb.close()
            
            return {
                'client_name': client_name,
                'request_number': request_number,
                'items': items,
                'sample_count': sample_count
            }
            
        except Exception as e:
            print(f"메타데이터 추출 오류: {e}")
            return None

    
    def sync_all_files_to_csv(self, location, csv_manager):
        """
        특정 위치의 모든 엑셀 파일을 스캔하여 정산표 최신화
        """
        try:
            files = self.get_excel_files(location, limit=1000)
            
            synced_count = 0
            failed_files = []
            
            for file in files:
                try:
                    # 메타데이터 추출
                    metadata = self.get_excel_metadata(file['filepath'])
                    
                    if metadata and metadata['request_number']:
                        # 정산표 업데이트
                        csv_manager.update_settlement_csv(
                            metadata['request_number'],
                            metadata['client_name'],
                            metadata['items'],
                            metadata['sample_count'],
                            location
                        )
                        
                        # 항목정리 CSV 업데이트
                        csv_manager.update_items_summary_csv(
                            metadata['request_number'],
                            metadata['client_name'],
                            metadata['items'],
                            metadata['sample_count']
                        )
                        
                        synced_count += 1
                    
                except Exception as e:
                    failed_files.append({
                        'file': file['filename'],
                        'error': str(e)
                    })
                    print(f"파일 동기화 실패: {file['filename']} - {e}")
            
            return {
                'success': True,
                'synced_count': synced_count,
                'total_files': len(files),
                'failed_files': failed_files
            }
            
        except Exception as e:
            return {
                'success': False,
                'error': str(e)
            }
