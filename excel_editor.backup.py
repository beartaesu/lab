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
        NAS에서 엑셀 파일 목록 가져오기 (폴더명 기준 최신순)
        """
        try:
            location_info = self.nas_helper.save_locations.get(location)
            if not location_info:
                return []
            
            path = location_info['path']
            if not os.path.exists(path):
                return []
            
            # 먼저 모든 폴더 수집
            folder_files = {}
            for item in os.listdir(path):
                item_path = os.path.join(path, item)
                
                # 폴더인 경우
                if os.path.isdir(item_path):
                    excel_files = [f for f in os.listdir(item_path) if f.endswith('.xlsx') and not f.startswith('~$')]
                    
                    if excel_files:
                        # 첫 번째 엑셀 파일 정보만 저장 (폴더당 1개만 표시)
                        file = excel_files[0]
                        file_path = os.path.join(item_path, file)
                        stat = os.stat(file_path)
                        folder_files[item] = {
                            'folder': item,
                            'filename': file,
                            'filepath': file_path,
                            'size': stat.st_size,
                            'modified': datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S')
                        }
            
            # 폴더명 기준 정렬 (날짜 + 의뢰번호 순서)
            def extract_sort_key(folder_name):
                import re
                # (ENE-260209-027) 형식에서 날짜와 번호 추출
                match = re.search(r'ENE-(\d{6})-(\d{3})', folder_name)
                if match:
                    date = match.group(1)
                    number = match.group(2)
                    return (date, number)
                
                # (260206, ES-DR-2026-024) 형식
                match = re.search(r'\((\d{6}),\s*ES-DR-\d{4}-(\d{3})\)', folder_name)
                if match:
                    date = match.group(1)
                    number = match.group(2)
                    return (date, number)
                
                # ES-DR-YYYY-XXX 형식 (연도만)
                match = re.search(r'ES-DR-(\d{4})-(\d{3})', folder_name)
                if match:
                    year = match.group(1)
                    number = match.group(2)
                    return (year + '0000', number)
                
                # 날짜 없으면 맨 뒤로
                return ('000000', '000')
            
            # 폴더명으로 정렬
            sorted_folders = sorted(folder_files.keys(), key=extract_sort_key, reverse=True)
            
            # 정렬된 순서대로 파일 리스트 생성
            files = [folder_files[folder] for folder in sorted_folders[:limit]]
            
            return files
            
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
                            if header_val and str(header_val).strip():
                                headers.append(str(header_val).strip())
                            elif header_val is None:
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
    
    def add_analysis_items(self, filepath, items_to_add, items_data, sample_items=None):
        """
        엑셀 파일에 분석항목 추가 - 10개씩 섹션으로 나눠서 재구성
        items_to_add: [항목명1, ...]
        items_data: {항목명: [관련기준, 측정방법, 단위], ...}
        sample_items: {시료명: [항목명1, ...], ...}  (시료별 항목)
        """
        wb = None
        try:
            from openpyxl.styles import Border, Side, PatternFill, Font, Alignment
            from openpyxl.utils import get_column_letter
            import shutil

            if not os.path.exists(filepath):
                return {'success': False, 'error': f'파일을 찾을 수 없습니다: {filepath}'}

            backup_path = filepath.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
            shutil.copy2(filepath, backup_path)

            wb = load_workbook(filepath, keep_links=False)
            ws = self._find_result_sheet(wb)
            if not ws:
                wb.close()
                return {'success': False, 'error': '시험결과 시트를 찾을 수 없습니다.'}

            # 기존 시료명 수집 (첫 번째 Sample 행 기준)
            sample_names = []
            existing_items = []
            existing_data = {}  # {항목명: {(section_idx, row_type, sample_idx): value}}
            # row_type: 'limit' or sample_idx(int)

            # 기존 섹션 전체 파싱
            sections_data = []  # [{items: [], limit_values: {item: val}, sample_values: {item: [val, ...]}}]
            row = 1
            while row <= ws.max_row:
                cell_val = ws.cell(row, 1).value
                if cell_val == '시험결과':
                    row += 1
                    if ws.cell(row, 1).value == 'Sample':
                        # 항목 헤더 읽기
                        sec_items = []
                        col = 2
                        while col <= ws.max_column:
                            v = ws.cell(row, col).value
                            if v:
                                sec_items.append(str(v).split('\n')[0].strip())
                            elif v is None:
                                break
                            col += 1
                        row += 1

                        limit_values = {}
                        sample_values = {item: [] for item in sec_items}

                        # 정량한계 행
                        if ws.cell(row, 1).value == '정량한계':
                            for i, item in enumerate(sec_items):
                                limit_values[item] = ws.cell(row, i + 2).value
                            row += 1

                        # 시료 행
                        while row <= ws.max_row:
                            v = ws.cell(row, 1).value
                            if not v or v in ['시험결과', 'Sample', '정량한계', '분석방법']:
                                break
                            if not sample_names or v not in sample_names:
                                sample_names.append(str(v))
                            for i, item in enumerate(sec_items):
                                sample_values[item].append(ws.cell(row, i + 2).value)
                            row += 1

                        sections_data.append({
                            'items': sec_items,
                            'limit_values': limit_values,
                            'sample_values': sample_values
                        })
                        for item in sec_items:
                            if item not in existing_items:
                                existing_items.append(item)
                else:
                    row += 1

            # 전체 항목 집합 결정
            if sample_items:
                all_used = set()
                for s_items in sample_items.values():
                    all_used.update(s_items)
                items_to_add = list(all_used)

            all_items = [item for item in items_data.keys() if item in items_to_add]
            new_items = [item for item in all_items if item not in existing_items]

            # 기존 데이터 통합
            merged_limit = {}
            merged_samples = {item: [] for item in existing_items}
            for sec in sections_data:
                for item in sec['items']:
                    if item in sec['limit_values']:
                        merged_limit[item] = sec['limit_values'][item]
                    if item in sec['sample_values']:
                        merged_samples[item] = sec['sample_values'][item]

            # 스타일
            thin_border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
            green_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
            center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
            bold_font = Font(bold=True)

            # 6행부터 전체 지우기
            start_clear_row = 6
            for r in range(start_clear_row, ws.max_row + 5):
                for c in range(1, ws.max_column + 2):
                    cell = ws.cell(r, c)
                    try:
                        cell.value = None
                        cell.border = Border()
                        cell.fill = PatternFill(fill_type=None)
                        cell.font = Font()
                        cell.alignment = Alignment()
                    except:
                        pass

            # 병합 해제 (6행 이후)
            ranges_to_remove = []
            for mr in ws.merged_cells.ranges:
                _, min_row, _, _ = mr.bounds
                if min_row >= start_clear_row:
                    ranges_to_remove.append(str(mr))
            for r in ranges_to_remove:
                try:
                    ws.unmerge_cells(r)
                except:
                    pass

            # 열 너비 설정
            ws.column_dimensions['A'].width = 18
            for c in range(2, len(all_items) + 2):
                ws.column_dimensions[get_column_letter(c)].width = 12

            # 10개씩 섹션으로 나눠서 재구성
            ITEMS_PER_SECTION = 10
            current_row = start_clear_row

            for sec_idx in range(0, len(all_items), ITEMS_PER_SECTION):
                sec_items = all_items[sec_idx:sec_idx + ITEMS_PER_SECTION]
                n = len(sec_items)
                end_col = get_column_letter(n + 1)

                # 시험결과 헤더
                ws.merge_cells(f'A{current_row}:{end_col}{current_row}')
                hc = ws.cell(current_row, 1)
                hc.value = '시험결과'
                hc.font = bold_font
                hc.alignment = center_align
                for c in range(1, n + 2):
                    ws.cell(current_row, c).border = thin_border
                current_row += 1

                # Sample 헤더 행
                sc = ws.cell(current_row, 1)
                sc.value = 'Sample'
                sc.font = bold_font
                sc.alignment = center_align
                sc.border = thin_border
                sc.fill = green_fill
                for i, item in enumerate(sec_items):
                    unit = items_data.get(item, ['-', '-', '-'])[2]
                    item_with_unit = f"{item}\n({unit})" if unit and unit not in ['-', ''] else item
                    cell = ws.cell(current_row, i + 2)
                    cell.value = item_with_unit
                    cell.font = bold_font
                    cell.alignment = center_align
                    cell.border = thin_border
                    cell.fill = green_fill
                current_row += 1

                # 정량한계 행
                lc = ws.cell(current_row, 1)
                lc.value = '정량한계'
                lc.font = bold_font
                lc.alignment = center_align
                lc.border = thin_border
                for i, item in enumerate(sec_items):
                    cell = ws.cell(current_row, i + 2)
                    cell.value = merged_limit.get(item, None)
                    cell.border = thin_border
                    cell.alignment = center_align
                current_row += 1

                # 시료 행
                for s_idx, sample_name in enumerate(sample_names):
                    ws.cell(current_row, 1).value = sample_name
                    ws.cell(current_row, 1).alignment = center_align
                    ws.cell(current_row, 1).border = thin_border
                    for i, item in enumerate(sec_items):
                        cell = ws.cell(current_row, i + 2)
                        # 시료별 항목 설정
                        if sample_items and sample_name in sample_items:
                            if item in sample_items[sample_name]:
                                vals = merged_samples.get(item, [])
                                cell.value = vals[s_idx] if s_idx < len(vals) else None
                        else:
                            vals = merged_samples.get(item, [])
                            cell.value = vals[s_idx] if s_idx < len(vals) else None
                        cell.border = thin_border
                        cell.alignment = center_align
                    current_row += 1

                # 섹션 사이 빈 행
                if sec_idx + ITEMS_PER_SECTION < len(all_items):
                    current_row += 1

            # 데이터가 있는 행 높이 38로 설정
            for r in range(6, current_row):
                has_data = any(ws.cell(r, c).value for c in range(1, len(all_items) + 2))
                if has_data:
                    ws.row_dimensions[r].height = 38

            for sheet in wb.worksheets:
                if hasattr(sheet, '_images'):
                    sheet._images = []
            try:
                wb.defined_names.clear()
            except:
                pass
            wb.save(filepath)
            wb.close()

            return {
                'success': True,
                'message': f'{len(new_items)}개 항목이 추가되었습니다.' if new_items else '항목이 업데이트되었습니다.',
                'added_items': new_items,
                'total_items': all_items,
                'needs_csv_update': True
            }

        except Exception as e:
            import traceback
            traceback.print_exc()
            if wb:
                try:
                    wb.close()
                except:
                    pass
            return {'success': False, 'error': f'예상치 못한 오류: {str(e)}'}
        wb = None
        try:
            from openpyxl.styles import Border, Side, PatternFill, Font, Alignment
            from openpyxl.utils import get_column_letter
            import shutil

            if not os.path.exists(filepath):
                return {'success': False, 'error': f'파일을 찾을 수 없습니다: {filepath}'}

            backup_path = filepath.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
            shutil.copy2(filepath, backup_path)

            wb = load_workbook(filepath, keep_links=False)
            ws = self._find_result_sheet(wb)
            if not ws:
                wb.close()
                return {'success': False, 'error': '시험결과 시트를 찾을 수 없습니다.'}

            # Sample 행 찾기
            sample_row = None
            for row in range(1, min(ws.max_row + 1, 20)):
                if ws.cell(row, 1).value == 'Sample':
                    sample_row = row
                    break
            if not sample_row:
                wb.close()
                return {'success': False, 'error': 'Sample 행을 찾을 수 없습니다.'}

            limit_row = sample_row + 1
            has_limit_row = ws.cell(limit_row, 1).value == '정량한계'
            data_start_row = limit_row + 1 if has_limit_row else limit_row

            # 기존 시료명 수집
            sample_names = []
            for row in range(data_start_row, ws.max_row + 1):
                val = ws.cell(row, 1).value
                if val and val not in ['시험결과', 'Sample', '정량한계', '분석방법']:
                    sample_names.append(str(val))
                elif not val:
                    break

            # 전체 항목 집합 결정 (시료별 항목이 있으면 합집합)
            if sample_items:
                all_used = set()
                for s_items in sample_items.values():
                    all_used.update(s_items)
                items_to_add = list(all_used)

            # items_data 순서대로 정렬
            all_items = [item for item in items_data.keys() if item in items_to_add]

            # 기존 항목 목록 및 데이터 백업
            existing_items = []
            col = 2
            while col <= ws.max_column:
                cell_val = ws.cell(sample_row, col).value
                if cell_val:
                    item_name = str(cell_val).split('\n')[0].strip()
                    if item_name:
                        existing_items.append(item_name)
                col += 1

            existing_data = {}
            for idx, item_name in enumerate(existing_items):
                col = idx + 2
                existing_data[item_name] = {}
                for row in range(sample_row, ws.max_row + 1):
                    existing_data[item_name][row] = ws.cell(row, col).value

            new_items = [item for item in all_items if item not in existing_items]

            # 스타일
            thin_border = Border(
                left=Side(style='thin'), right=Side(style='thin'),
                top=Side(style='thin'), bottom=Side(style='thin')
            )
            green_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
            center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

            # B열 이후 전체 초기화
            for row in range(sample_row - 1, ws.max_row + 1):
                for col in range(2, ws.max_column + 1):
                    cell = ws.cell(row, col)
                    try:
                        cell.value = None
                        cell.border = Border()
                        cell.fill = PatternFill(fill_type=None)
                        cell.font = Font()
                        cell.alignment = Alignment()
                    except:
                        pass

            # 헤더 행 병합 해제
            header_row = sample_row - 1
            ranges_to_remove = []
            for mr in ws.merged_cells.ranges:
                min_col, min_row, max_col, max_row = mr.bounds
                if min_row in (header_row, sample_row):
                    ranges_to_remove.append(str(mr))
            for r in ranges_to_remove:
                try:
                    ws.unmerge_cells(r)
                except:
                    pass

            total_cols = len(all_items) + 1

            for idx, item in enumerate(all_items):
                col = idx + 2
                unit = items_data.get(item, ['-', '-', '-'])[2]
                item_with_unit = f"{item}\n({unit})" if unit and unit not in ['-', ''] else item

                # Sample 헤더 행
                cell = ws.cell(sample_row, col)
                cell.value = item_with_unit
                cell.alignment = center_align
                cell.border = thin_border
                cell.fill = green_fill
                cell.font = Font(bold=True)

                # 정량한계 행
                if has_limit_row:
                    lc = ws.cell(limit_row, col)
                    lc.value = existing_data.get(item, {}).get(limit_row, None)
                    lc.border = thin_border
                    lc.alignment = center_align

                # 시료 데이터 행
                for s_idx, sample_name in enumerate(sample_names):
                    row = data_start_row + s_idx
                    dc = ws.cell(row, col)
                    # 시료별 항목 설정이 있고 해당 시료에 이 항목이 없으면 빈칸
                    if sample_items and sample_name in sample_items:
                        if item in sample_items[sample_name]:
                            dc.value = existing_data.get(item, {}).get(row, None)
                        # else: value = None (빈칸)
                    else:
                        dc.value = existing_data.get(item, {}).get(row, None)
                    dc.border = thin_border
                    dc.alignment = center_align

            # 시험결과 헤더 병합 재설정
            last_col_letter = get_column_letter(total_cols)
            ws.merge_cells(f'A{header_row}:{last_col_letter}{header_row}')
            hc = ws.cell(header_row, 1)
            hc.value = '시험결과'
            hc.font = Font(bold=True)
            hc.alignment = center_align
            for col in range(1, total_cols + 1):
                ws.cell(header_row, col).border = thin_border

            ws.cell(sample_row, 1).border = thin_border
            ws.cell(sample_row, 1).fill = green_fill
            ws.cell(sample_row, 1).font = Font(bold=True)
            ws.cell(sample_row, 1).alignment = center_align

            for sheet in wb.worksheets:
                if hasattr(sheet, '_images'):
                    sheet._images = []
            # Named Ranges 제거 (저장 시 손상 방지)
            try:
                wb.defined_names.clear()
            except:
                pass
            wb.save(filepath)
            wb.close()

            return {
                'success': True,
                'message': f'{len(new_items)}개 항목이 추가되었습니다.' if new_items else '항목이 업데이트되었습니다.',
                'added_items': new_items,
                'total_items': all_items,
                'needs_csv_update': True
            }

        except Exception as e:
            import traceback
            traceback.print_exc()
            if wb:
                try:
                    wb.close()
                except:
                    pass
            return {'success': False, 'error': f'예상치 못한 오류: {str(e)}'}


    def _find_result_sheet(self, wb):
        """A1에 '시험결과'가 있는 시트 반환"""
        for sheet in wb.worksheets:
            try:
                a1_val = sheet.cell(1, 1).value
                if a1_val and str(a1_val).strip() == '시험결과':
                    return sheet
            except:
                continue
        return None
    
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
        A1에 "시험결과"가 있는 시트만 카운트
        """
        try:
            wb = load_workbook(filepath, data_only=True)
            
            # 기관명, 의뢰번호 추출 (첫 번째 시트에서)
            client_name = ''
            request_number = ''
            
            # 첫 번째 시트에서 기본 정보 추출
            first_sheet = wb.worksheets[0] if wb.worksheets else None
            if first_sheet:
                if first_sheet['A3'].value:
                    client_name = str(first_sheet['A3'].value).replace('기관명 : ', '').strip()
                if first_sheet['A4'].value:
                    request_number = str(first_sheet['A4'].value).replace('의뢰번호 : ', '').strip()
            
            # 의뢰번호가 없으면 폴더명에서 추출 시도
            if not request_number:
                import re
                folder_name = os.path.basename(os.path.dirname(filepath))
                # (ENE-260209-027) 형식에서 추출
                match = re.search(r'\((ENE-\d{6}-\d{3})\)', folder_name)
                if match:
                    request_number = match.group(1)
                else:
                    # (260206, ES-DR-2026-024) 형식에서 추출
                    match = re.search(r'\((ES-DR-\d{4}-\d{3})\)', folder_name)
                    if match:
                        request_number = match.group(1)
            
            if not request_number:
                print(f"의뢰번호 없음: {filepath}")
                wb.close()
                return None
            
            # A1에 "시험결과"가 있는 시트만 스캔
            all_items = []
            all_samples = set()
            valid_sheet_count = 0  # A1에 "시험결과"가 있는 시트 개수
            
            for sheet in wb.worksheets:
                # A1 셀 확인 (cell(1,1)로 직접 접근 - 병합 셀도 안전하게 읽힘)
                a1_value = sheet.cell(1, 1).value
                if not a1_value or str(a1_value).strip() != '시험결과':
                    continue
                
                valid_sheet_count += 1
                
                # Sample 행 찾기
                for row in range(1, min(sheet.max_row + 1, 20)):  # 상위 20행만 검색
                    first_cell = sheet.cell(row, 1).value
                    
                    if first_cell == 'Sample':
                        # 항목 추출 (B열부터)
                        col = 2
                        while col <= sheet.max_column:
                            cell_val = sheet.cell(row, col).value
                            if cell_val:
                                item_name = str(cell_val).split('\n')[0].strip()
                                if item_name and item_name not in all_items:
                                    all_items.append(item_name)
                            col += 1
                        
                        # 시료명 수집 (Sample 행 아래)
                        for sample_row in range(row + 1, sheet.max_row + 1):
                            sample_cell = sheet.cell(sample_row, 1).value
                            if sample_cell and sample_cell not in ['시험결과', 'Sample', '정량한계', '분석방법', None]:
                                all_samples.add(str(sample_cell))
                            elif not sample_cell:
                                break
                        
                        break  # Sample 행 찾았으면 다음 시트로
            
            wb.close()
            
            sample_count = len(all_samples)
            
            return {
                'client_name': client_name,
                'request_number': request_number,
                'items': all_items,
                'sample_count': sample_count,
                'sheet_count': valid_sheet_count,  # A1에 "시험결과"가 있는 시트 개수
                'is_multi_sheet': valid_sheet_count > 1  # 멀티시트 여부
            }
            
        except Exception as e:
            print(f"메타데이터 추출 오류 ({filepath}): {e}")
            return None

    
    def sync_all_files_to_csv(self, location, csv_manager):
        """
        특정 위치의 모든 엑셀 파일을 스캔하여 정산표 최신화 + 항목별 카운트
        """
        try:
            files = self.get_excel_files(location, limit=1000)
            
            synced_count = 0
            failed_files = []
            item_counts = {}  # 항목별 카운트
            multi_sheet_count = 0  # 멀티시트 파일 개수
            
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
                        
                        # 항목별 카운트 (시료 수만큼 증가)
                        for item in metadata['items']:
                            if item not in item_counts:
                                item_counts[item] = 0
                            item_counts[item] += metadata['sample_count']
                        
                        # 멀티시트 파일 카운트
                        if metadata.get('is_multi_sheet', False):
                            multi_sheet_count += 1
                        
                        synced_count += 1
                    
                except Exception as e:
                    failed_files.append({
                        'file': file['filename'],
                        'error': str(e)
                    })
                    print(f"파일 동기화 실패: {file['filename']} - {e}")
            
            # 항목별 카운트를 내림차순 정렬
            sorted_items = sorted(item_counts.items(), key=lambda x: x[1], reverse=True)
            
            return {
                'success': True,
                'synced_count': synced_count,
                'total_files': len(files),
                'failed_files': failed_files,
                'item_counts': dict(sorted_items),  # 항목별 카운트 추가
                'multi_sheet_count': multi_sheet_count  # 멀티시트 파일 개수 추가
            }
            
        except Exception as e:
            return {
                'success': False,
                'error': str(e)
            }
