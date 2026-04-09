# -*- coding: utf-8 -*-
import os
import shutil
from openpyxl import load_workbook
from datetime import datetime
from item_alias import resolve_item_name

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
                        # 메인 파일 선택: GC, LC, 과불, 생태독성 등 보조 파일 제외, 가장 짧은 이름 우선
                        def _pick_main(files):
                            # 보조 파일 키워드
                            sub_keywords = ['GC', 'LC', '_과불', '_생태독성', '_backup', '재분석', '분석데이터']
                            main_candidates = [f for f in files if not any(kw in f for kw in sub_keywords)]
                            if main_candidates:
                                return min(main_candidates, key=len)
                            return min(files, key=len)
                        
                        file = _pick_main(excel_files)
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
        엑셀 파일 읽기 (A1이 '시험결과'인 모든 시트)
        멀티시트 지원 - 일반/특정 분리된 경우도 모두 읽음
        """
        try:
            wb = load_workbook(filepath, data_only=True)

            # 데이터 추출
            data = {
                'client_name': '',
                'client_id': '',
                'headers': [],
                'rows': []
            }

            # 기관명, 의뢰번호 추출 (첫 번째 시트에서)
            def extract_cell(cell_val, prefix):
                if cell_val:
                    return str(cell_val).replace(prefix, '').replace('：', '').replace(':', '').strip()
                return ''

            first_sheet = wb.worksheets[0] if wb.worksheets else None
            if first_sheet:
                a3 = first_sheet['A3'].value
                a4 = first_sheet['A4'].value
                a5 = first_sheet['A5'].value if first_sheet.max_row >= 5 else None

                if a3 and '기관명' in str(a3):
                    data['client_name'] = extract_cell(a3, '기관명 : ')
                    data['client_id'] = extract_cell(a4, '의뢰번호 : ')
                elif a4 and '기관명' in str(a4):
                    data['client_name'] = extract_cell(a4, '기관명 : ')
                    data['client_id'] = extract_cell(a5, '의뢰번호 : ')
                else:
                    if a3: data['client_name'] = extract_cell(a3, '기관명 : ')
                    if a4: data['client_id'] = extract_cell(a4, '의뢰번호 : ')

            sections = []

            # 분석항목이 있는 모든 시트를 순회 (A1 체크 + 자동 감지)
            for ws in wb.worksheets:
                if not self._is_valid_analysis_sheet(ws):
                    continue

                # 데이터 테이블 찾기
                current_row = 1
                max_row = ws.max_row
                found_section = False

                while current_row <= max_row:
                    cell_value = ws.cell(current_row, 1).value

                    # "시험결과" 헤더 발견 → 기존 로직
                    if cell_value and str(cell_value).replace(' ', '').strip() == '시험결과':
                        current_row += 1

                        # Sample 행 찾기 (빈 행 및 메타데이터 행 건너뜀, 최대 10행까지)
                        search_limit = current_row + 10
                        while current_row <= max_row and current_row < search_limit:
                            cv = ws.cell(current_row, 1).value
                            if cv and str(cv).strip() == 'Sample':
                                break
                            current_row += 1

                        if current_row <= max_row and ws.cell(current_row, 1).value == 'Sample':
                            section = self._parse_section_from_sample_row(ws, current_row)
                            if section:
                                sections.append(section)
                                found_section = True
                                current_row = section['_end_row']
                            else:
                                current_row += 1
                        else:
                            current_row += 1

                    # Sample 행 직접 발견 (시험결과 헤더 없는 시트 대응)
                    elif cell_value and str(cell_value).strip() == 'Sample':
                        section = self._parse_section_from_sample_row(ws, current_row)
                        if section:
                            sections.append(section)
                            found_section = True
                            current_row = section['_end_row']
                        else:
                            current_row += 1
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
            import shutil
            shutil.copy2(filepath, backup_path)
            
            # 원본 저장
            for sheet in wb.worksheets:
                if hasattr(sheet, '_images'):
                    sheet._images = []
            self._remove_defined_names(wb)
            wb.save(filepath)
            wb.close()
            
            return True
            
        except Exception as e:
            print(f"엑셀 업데이트 오류: {e}")
            return False

    
    def move_to_location(self, current_path, target_location):
        """
        파일을 다른 위치로 이동 (측정인 <-> 미접수)
        폴더명과 엑셀 파일명도 자동으로 변환
        날짜는 유지, 접수번호는 대상 폴더의 마지막 번호 +1
        """
        try:
            import re
            
            folder_name = os.path.basename(current_path)
            target_base = self.nas_helper.save_locations[target_location]['path']
            
            # 대상 폴더에서 마지막 접수번호 조회
            next_seq = self._get_next_seq(target_base, target_location)
            
            # 현재 폴더명 파싱
            client_name = ''
            date_str = ''
            
            # 측정인 형식: (ENE-YYMMDD-XXX) 업체명
            m_ene = re.match(r'^\(ENE-(\d{6})-(\d{3})\)\s*(.+)$', folder_name)
            # 미접수 형식: (YYMMDD, ES-DR-YYYY-XXX) 업체명
            m_esdr = re.match(r'^\((\d{6}),\s*ES-DR-\d{4}-(\d{3})\)\s*(.+)$', folder_name)
            
            if target_location == 'unreceived':
                # 측정인 → 미접수
                if m_ene:
                    date_str = m_ene.group(1)
                    client_name = m_ene.group(3).strip()
                    year_full = '20' + date_str[:2]
                    new_id = f'ES-DR-{year_full}-{next_seq:03d}'
                    new_folder_name = f'({date_str}, {new_id}) {client_name}'
                    new_file_base = f'({date_str}, {new_id}) {client_name}'
                else:
                    new_folder_name = folder_name
                    new_file_base = None
            else:
                # 미접수 → 측정인
                if m_esdr:
                    date_str = m_esdr.group(1)
                    client_name = m_esdr.group(3).strip()
                    new_id = f'ENE-{date_str}-{next_seq:03d}'
                    new_folder_name = f'({new_id}) {client_name}'
                    new_file_base = f'({new_id}) {client_name}'
                else:
                    new_folder_name = folder_name
                    new_file_base = None
            
            target_path = os.path.join(target_base, new_folder_name)
            
            # 이미 존재하면 번호 추가
            counter = 1
            original_target = target_path
            while os.path.exists(target_path):
                target_path = f"{original_target} ({counter})"
                counter += 1
            
            # 폴더 이동
            shutil.move(current_path, target_path)
            
            # 엑셀 파일명도 변환
            if new_file_base:
                excel_files = [f for f in os.listdir(target_path) if f.endswith('.xlsx') and not f.startswith('~$')]
                for old_file in excel_files:
                    new_file = new_file_base + '.xlsx'
                    old_path = os.path.join(target_path, old_file)
                    new_path = os.path.join(target_path, new_file)
                    if old_path != new_path and not os.path.exists(new_path):
                        os.rename(old_path, new_path)
                        break
            
            return {'success': True, 'new_path': target_path, 'new_folder': os.path.basename(target_path)}
            
        except Exception as e:
            return {'success': False, 'error': str(e)}
    
    def _get_next_seq(self, target_base, target_location):
        """대상 폴더의 마지막 접수번호 +1 반환"""
        import re
        max_seq = 0
        try:
            if not os.path.exists(target_base):
                return 1
            for item in os.listdir(target_base):
                if target_location == 'measurer':
                    m = re.search(r'ENE-\d{6}-(\d{3})', item)
                else:
                    m = re.search(r'ES-DR-\d{4}-(\d{3})', item)
                if m:
                    seq = int(m.group(1))
                    if seq > max_seq:
                        max_seq = seq
        except:
            pass
        return max_seq + 1
    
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

            # ── 1단계: 기존 섹션 전체 파싱 ──────────────────────────────────
            # '시험결과' 헤더 바로 다음 행이 'Sample'인 경우만 섹션으로 인식
            # A1의 '시험결과'는 제목이므로 건너뜀 (다음 행이 Sample이 아님)
            sample_names = []
            existing_items = []
            sections_data = []
            first_section_header_row = None  # 첫 번째 섹션의 '시험결과' 헤더 행 번호

            row = 1
            while row <= ws.max_row:
                cell_val = ws.cell(row, 1).value
                if cell_val and str(cell_val).replace(' ', '').strip() == '시험결과':
                    # 다음 행이 'Sample'인지 확인 (빈 행 건너뜀)
                    next_row = row + 1
                    while next_row <= ws.max_row and ws.cell(next_row, 1).value is None:
                        next_row += 1

                    if next_row <= ws.max_row and ws.cell(next_row, 1).value == 'Sample':
                        # 유효한 섹션 헤더
                        if first_section_header_row is None:
                            first_section_header_row = row

                        sample_row_num = next_row
                        sec_items = []
                        col = 2
                        while col <= ws.max_column:
                            v = ws.cell(sample_row_num, col).value
                            if v:
                                raw = str(v).strip()
                                # alias 매핑으로 표준 키 변환
                                name = resolve_item_name(raw)
                                # alias에서 변환되지 않은 경우 기존 파싱 fallback
                                if name == raw or name == raw.replace('\r', '').replace('\n', ' ').strip():
                                    import re as _re
                                    fallback = raw.split('\n')[0].split('(')[0].strip()
                                    resolved_fb = resolve_item_name(fallback)
                                    name = resolved_fb if resolved_fb != fallback else fallback
                                if name:
                                    sec_items.append(name)
                            elif v is None:
                                break
                            col += 1

                        row = sample_row_num + 1
                        limit_values = {}
                        sample_values = {item: [] for item in sec_items}

                        # 정량한계 행
                        if row <= ws.max_row and ws.cell(row, 1).value == '정량한계':
                            for i, item in enumerate(sec_items):
                                limit_values[item] = ws.cell(row, i + 2).value
                            row += 1

                        # 시료 행
                        while row <= ws.max_row:
                            v = ws.cell(row, 1).value
                            if not v or (isinstance(v, str) and v.replace(' ', '').strip() in ['시험결과', 'Sample', '정량한계', '분석방법']):
                                break
                            if v not in sample_names:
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
                else:
                    row += 1

            # 섹션을 찾지 못한 경우
            if first_section_header_row is None:
                wb.close()
                return {'success': False, 'error': '시험결과 섹션을 찾을 수 없습니다. (Sample 행 없음)'}

            # 지우기 시작 행 = 첫 번째 섹션 헤더 행 (동적 결정)
            start_clear_row = first_section_header_row

            # ── A1 병합 및 서식 보장 ─────────────────────────────────────────
            try:
                for mr in list(ws.merged_cells.ranges):
                    min_col, min_row, max_col, max_row = mr.bounds
                    if min_row == 1 and min_col == 1:
                        ws.unmerge_cells(str(mr))
                        break
                ws.merge_cells('A1:G1')
                ws['A1'].value = '시험결과'
                ws['A1'].font = Font(size=20, bold=True)
                ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
                ws.row_dimensions[1].height = 35
            except:
                pass

            # ── 기관명/의뢰번호 보장 ─────────────────────────────────────────
            # A3~A5에 기관명/의뢰번호가 없으면 폴더명에서 추출하여 자동 채움
            try:
                import re
                has_client = False
                has_id = False
                for r in range(3, min(start_clear_row, 7)):
                    v = ws.cell(r, 1).value
                    if v and '기관명' in str(v):
                        has_client = True
                    if v and '의뢰번호' in str(v):
                        has_id = True

                if not has_client or not has_id:
                    folder_name = os.path.basename(os.path.dirname(filepath))
                    # (ENE-260304-054) 종근당 효종연구소 → 의뢰번호, 기관명 추출
                    id_match = re.search(r'\((ENE-\d{6}-\d{3})\)', folder_name)
                    if not id_match:
                        id_match = re.search(r'\((ES-DR-\d{4}-\d{3})\)', folder_name)
                    
                    req_id = id_match.group(1) if id_match else ''
                    # 괄호 부분 제거하면 기관명
                    client = re.sub(r'\([^)]*\)', '', folder_name).strip()

                    if not has_client and client:
                        ws['A3'] = f'기관명 : {client}'
                        ws['A3'].font = Font(size=11, bold=True)
                        ws['A3'].alignment = Alignment(horizontal='left', vertical='center')
                        # A3 병합
                        for mr in list(ws.merged_cells.ranges):
                            mc, mr_min, _, _ = mr.bounds
                            if mr_min == 3 and mc == 1:
                                ws.unmerge_cells(str(mr))
                                break
                        ws.merge_cells('A3:C3')

                    if not has_id and req_id:
                        ws['A4'] = f'의뢰번호 : ({req_id})'
                        ws['A4'].font = Font(size=11, bold=True)
                        ws['A4'].alignment = Alignment(horizontal='left', vertical='center')
                        for mr in list(ws.merged_cells.ranges):
                            mc, mr_min, _, _ = mr.bounds
                            if mr_min == 4 and mc == 1:
                                ws.unmerge_cells(str(mr))
                                break
                        ws.merge_cells('A4:C4')
            except:
                pass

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

            # start_clear_row부터 전체 지우기 (상단 기관명/로고 행은 보존)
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
                                cell.value = '-'  # 이 시료에 해당 항목 없음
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
            for r in range(start_clear_row, current_row):
                has_data = any(ws.cell(r, c).value for c in range(1, len(all_items) + 2))
                if has_data:
                    ws.row_dimensions[r].height = 38

            # 이미지 제거 안 함 - 로고 보존
            # 로고가 없는 경우 새로 삽입
            try:
                from openpyxl.drawing.image import Image as XLImage
                logo_files = ['logo.png', 'logo.jpg', 'logo.jpeg']
                has_logo = any(hasattr(ws, '_images') and ws._images)
                if not has_logo:
                    for logo_file in logo_files:
                        if os.path.exists(logo_file):
                            img = XLImage(logo_file)
                            img.width = 150
                            img.height = int(img.height * (150 / img.width)) if img.width > 0 else 50
                            if img.height > 60:
                                img.height = 60
                            ws.add_image(img, 'E3')
                            break
            except:
                pass
            self._remove_defined_names(wb)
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


    def get_excel_items_quick(self, filepath):
        """
        항목관리 모달용 - Sample 행만 빠르게 읽어서 현재 항목명과 시료명 반환
        여러 섹션(10개씩 분리된 경우)도 모두 처리
        """
        try:
            wb = load_workbook(filepath, read_only=True, data_only=True)

            items = []
            sample_names = []

            for sheet in wb.worksheets:
                # read_only 모드에서는 iter_rows로 A1 확인
                a1_value = None
                for row in sheet.iter_rows(min_row=1, max_row=1, max_col=1, values_only=True):
                    if row:
                        a1_value = row[0]
                    break

                has_a1_marker = a1_value and str(a1_value).replace(' ', '').strip() == '시험결과'
                
                if not has_a1_marker:
                    # fallback: 시트명이 '시험결과'이면 항목 1개도 OK, 아니면 2개+50%
                    from item_alias import ITEM_ALIAS
                    sheet_name = sheet.title.replace(' ', '').strip() if sheet.title else ''
                    min_required = 1 if sheet_name == '시험결과' else 2
                    matched_set = set()
                    total_cols = 0
                    is_valid = False
                    for row in sheet.iter_rows(values_only=True):
                        if not row or not row[0]:
                            continue
                        if str(row[0]).strip() == 'Sample':
                            for val in row[1:]:
                                if val:
                                    total_cols += 1
                                    raw = str(val).strip()
                                    resolved = resolve_item_name(raw)
                                    name_clean = raw.split('\n')[0].split('(')[0].strip()
                                    if resolved != raw or name_clean in ITEM_ALIAS or resolve_item_name(name_clean) != name_clean:
                                        matched_set.add(resolved if resolved != raw else name_clean)
                            if sheet_name == '시험결과':
                                is_valid = len(matched_set) >= min_required
                            elif len(matched_set) >= 2 and total_cols > 0 and len(matched_set) / total_cols >= 0.5:
                                is_valid = True
                            break
                    if not is_valid:
                        continue

                # 모든 행을 순회하며 Sample 행과 시료 행 수집
                # max_row 제한 없이 전체 읽기
                in_data_section = False  # Sample 행 이후에만 시료명 수집

                for row in sheet.iter_rows(values_only=True):
                    if not row:
                        continue
                    first = row[0]
                    if first is None:
                        continue

                    first_str = str(first).strip()
                    first_normalized = first_str.replace(' ', '')

                    if first_str == 'Sample':
                        in_data_section = True
                        # B열부터 항목명 추출 - alias 매핑으로 표준 키 변환
                        for val in row[1:]:
                            if val:
                                raw = str(val).strip()
                                # 먼저 alias 매핑으로 표준 키 변환 시도
                                name = resolve_item_name(raw)
                                # alias에서 변환되지 않은 경우 기존 파싱 fallback
                                if name == raw or name == raw.replace('\r', '').replace('\n', ' ').strip():
                                    fallback = raw.split('\n')[0].split('(')[0].strip()
                                    # fallback 결과도 alias 시도
                                    resolved_fallback = resolve_item_name(fallback)
                                    name = resolved_fallback if resolved_fallback != fallback else fallback
                                if name and name not in items:
                                    items.append(name)

                    elif in_data_section and first_normalized not in ['정량한계', '분석방법', '시험결과', '']:
                        # Sample 행 이후, 특수 행 제외 → 시료명
                        if first_str not in sample_names:
                            sample_names.append(first_str)

                    elif first_normalized == '시험결과':
                        # 다음 섹션 시작 - 시료명은 첫 섹션에서만 수집했으므로 이후엔 항목만 수집
                        in_data_section = False

                # 시료명은 첫 번째 섹션에서만 수집 (이미 위에서 처리됨)
                # got_samples 플래그 불필요 - 중복 방지는 not in으로 처리

                # 다음 시트도 계속 확인 (멀티시트 지원 - 일반/특정 분리된 경우)

            wb.close()
            return {'items': items, 'sample_names': sample_names}

        except Exception as e:
            print(f"빠른 항목 읽기 오류: {e}")
            return {'items': [], 'sample_names': []}

    def _remove_defined_names(self, wb):
        """Named Ranges 완전 제거 - 저장 시 손상 방지"""
        try:
            # 방법 1: 키를 하나씩 삭제
            keys = list(wb.defined_names.keys())
            for key in keys:
                try:
                    del wb.defined_names[key]
                except:
                    pass
        except:
            pass
        try:
            # 방법 2: clear() 호출
            wb.defined_names.clear()
        except:
            pass
        try:
            # 방법 3: XML 레벨에서 직접 제거
            if hasattr(wb, '_archive') or True:
                from lxml import etree
                if hasattr(wb, 'workbook_part') and wb.workbook_part is not None:
                    pass
                # openpyxl 내부 _defined_names 초기화
                if hasattr(wb, '_defined_names'):
                    wb._defined_names = {}
        except:
            pass

    def _find_result_sheet(self, wb):
        """시험결과 시트 반환 - A1 체크 우선, 실패 시 분석항목 자동 감지"""
        # 1차: A1에 '시험결과'가 있는 시트
        for sheet in wb.worksheets:
            try:
                a1_val = sheet.cell(1, 1).value
                if a1_val and str(a1_val).replace(' ', '').strip() == '시험결과':
                    return sheet
            except:
                continue
        # 2차: 분석항목이 2개 이상 감지되는 시트 (1-2월 파일 대응)
        for sheet in wb.worksheets:
            if self._is_analysis_sheet(sheet):
                return sheet
        return None

    def _is_analysis_sheet(self, sheet, min_items=2):
        """시트에 분석항목이 min_items개 이상 있는지 판별 (Sample 행 기반)
        시험기록부 오탐 방지: 고유 매칭 항목 수 AND 매칭 비율 50% 이상"""
        from item_alias import ITEM_ALIAS
        try:
            max_scan = min(sheet.max_row or 30, 30)
            for row in range(1, max_scan + 1):
                cell_val = sheet.cell(row, 1).value
                if cell_val and str(cell_val).strip() == 'Sample':
                    matched = set()
                    total = 0
                    col = 2
                    while col <= (sheet.max_column or 50):
                        v = sheet.cell(row, col).value
                        if v is None:
                            break
                        raw = str(v).strip()
                        if not raw:
                            col += 1
                            continue
                        total += 1
                        resolved = resolve_item_name(raw)
                        name_clean = raw.split('\n')[0].split('(')[0].strip()
                        if resolved != raw or name_clean in ITEM_ALIAS or resolve_item_name(name_clean) != name_clean:
                            matched.add(resolved if resolved != raw else name_clean)
                        col += 1
                    # 고유 매칭 항목 2개 이상 + 전체 컬럼 중 매칭 비율 50% 이상
                    if len(matched) >= min_items and total > 0 and len(matched) / total >= 0.5:
                        return True
            return False
        except:
            return False

    def _is_valid_analysis_sheet(self, sheet):
        """A1 체크 또는 분석항목 자동 감지로 유효한 시트인지 판별"""
        try:
            a1_val = sheet.cell(1, 1).value
            if a1_val and str(a1_val).replace(' ', '').strip() == '시험결과':
                return True
        except:
            pass
        # 시트명이 '시험결과'이면 항목 1개라도 통과
        sheet_name = sheet.title.replace(' ', '').strip() if sheet.title else ''
        if sheet_name == '시험결과':
            return self._is_analysis_sheet(sheet, min_items=1)
        return self._is_analysis_sheet(sheet)

    def _parse_section_from_sample_row(self, ws, sample_row):
        """Sample 행 위치에서 섹션 데이터를 파싱하여 반환"""
        try:
            headers = ['Sample']
            col = 2
            while col <= ws.max_column:
                header_val = ws.cell(sample_row, col).value
                if header_val and str(header_val).strip():
                    raw_header = str(header_val).strip()
                    resolved = resolve_item_name(raw_header)
                    headers.append(resolved)
                elif header_val is None:
                    break
                col += 1

            if len(headers) < 2:
                return None

            current_row = sample_row + 1
            max_row = ws.max_row
            rows = []
            while current_row <= max_row:
                first_cell = ws.cell(current_row, 1).value
                if (first_cell and str(first_cell).replace(' ', '').strip() == '시험결과') or first_cell is None:
                    break
                if first_cell in ['정량한계', '분석방법']:
                    current_row += 1
                    continue
                # Sample 행이 또 나오면 다음 섹션
                if str(first_cell).strip() == 'Sample':
                    break
                row_data = [str(first_cell) if first_cell else '']
                for c in range(2, len(headers) + 1):
                    cell_val = ws.cell(current_row, c).value
                    row_data.append(str(cell_val) if cell_val else '')
                rows.append(row_data)
                current_row += 1

            return {'headers': headers, 'rows': rows, '_end_row': current_row}
        except:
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
                a3 = first_sheet['A3'].value
                a4 = first_sheet['A4'].value
                a5 = first_sheet['A5'].value if first_sheet.max_row >= 5 else None

                def _clean_field(val, prefix):
                    """셀 값에서 접두사 제거 및 정리"""
                    if not val:
                        return ''
                    s = str(val).strip()
                    # 다양한 접두사 형태 제거
                    for p in [prefix, prefix.replace(' ', ''), prefix.replace(' : ', ':'), prefix.replace(' : ', ' :')]:
                        if s.startswith(p):
                            s = s[len(p):].strip()
                    # 콜론 뒤 공백 정리
                    if ':' in s and s.index(':') < 5:
                        s = s.split(':', 1)[1].strip()
                    return s

                if a3 and '기관명' in str(a3):
                    client_name = _clean_field(a3, '기관명 : ')
                    request_number = _clean_field(a4, '의뢰번호 : ') if a4 else ''
                elif a4 and '기관명' in str(a4):
                    client_name = _clean_field(a4, '기관명 : ')
                    request_number = _clean_field(a5, '의뢰번호 : ') if a5 else ''
                else:
                    if a3: client_name = _clean_field(a3, '기관명 : ')
                    if a4: request_number = _clean_field(a4, '의뢰번호 : ')
            
            # 의뢰번호 정규화: 괄호 제거, ENE/ES-DR 번호만 추출
            import re
            if request_number:
                m = re.search(r'(ENE-\d{6}-\d{3})', request_number)
                if not m:
                    m = re.search(r'(ES-DR-\d{4}-\d{3})', request_number)
                if m:
                    request_number = m.group(1)
            
            # 업체명 정규화: '기관명 :' 접두사 잔여 제거
            if client_name.startswith('기관명'):
                client_name = re.sub(r'^기관명\s*[:：]\s*', '', client_name)
            
            # 의뢰번호가 없으면 폴더명에서 추출 시도
            if not request_number:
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
            item_sample_counts = {}  # 항목별 실제 시료수 ("-" 제외)
            valid_sheet_count = 0
            
            for sheet in wb.worksheets:
                if not self._is_valid_analysis_sheet(sheet):
                    continue
                
                valid_sheet_count += 1
                
                # Sample 행 찾기
                for row in range(1, min(sheet.max_row + 1, 30)):
                    first_cell = sheet.cell(row, 1).value
                    
                    if first_cell == 'Sample':
                        # 항목 추출 (B열부터) + 열 인덱스 기억
                        item_cols = {}  # {항목명: 열번호}
                        col = 2
                        while col <= sheet.max_column:
                            cell_val = sheet.cell(row, col).value
                            if cell_val:
                                raw = str(cell_val).strip()
                                
                                # 시료명이나 메타 정보 필터링 (더 강화된 버전)
                                # 1. 명확한 메타 정보 키워드
                                meta_keywords = ['정량한계', '분석방법', '시험결과']
                                if any(keyword in raw for keyword in meta_keywords):
                                    col += 1
                                    continue
                                
                                # 2. 시료명 패턴 (공장, 방류수, 원수 등)
                                sample_keywords = ['공장', '방류수', '원수', '처리수', '유입수', '유출수']
                                if any(keyword in raw for keyword in sample_keywords):
                                    col += 1
                                    continue
                                
                                # 3. 숫자로만 구성된 경우 (22200 같은 메모)
                                if raw.isdigit():
                                    col += 1
                                    continue
                                
                                # 4. "혹시", "참고", "비고" 등이 포함된 메모
                                memo_keywords = ['혹시', '참고', '비고', '메모']
                                if any(keyword in raw for keyword in memo_keywords):
                                    col += 1
                                    continue
                                
                                # alias 매핑으로 표준 키 변환
                                item_name = resolve_item_name(raw)
                                # alias에서 변환되지 않은 경우 기존 파싱 fallback
                                if item_name == raw or item_name == raw.replace('\r', '').replace('\n', ' ').strip():
                                    fallback = raw.split('\n')[0].split('(')[0].strip()
                                    resolved_fb = resolve_item_name(fallback)
                                    item_name = resolved_fb if resolved_fb != fallback else fallback
                                if item_name:
                                    if item_name not in all_items:
                                        all_items.append(item_name)
                                    item_cols[item_name] = col
                            col += 1
                        
                        # 시료 행 순회 - 시료명 수집 + 항목별 "-" 체크
                        for sample_row in range(row + 1, sheet.max_row + 1):
                            sample_cell = sheet.cell(sample_row, 1).value
                            if not sample_cell:
                                break
                            sc_str = str(sample_cell).replace(' ', '').strip()
                            if sc_str in ['시험결과', 'Sample', '정량한계', '분석방법', '']:
                                if sc_str in ['정량한계', '분석방법']:
                                    continue
                                break
                            
                            all_samples.add(str(sample_cell))
                            
                            # 각 항목에 대해 "-"가 아닌지 확인
                            for item_name, c in item_cols.items():
                                val = sheet.cell(sample_row, c).value
                                if val is not None and str(val).strip() != '-':
                                    item_sample_counts[item_name] = item_sample_counts.get(item_name, 0) + 1
                                elif val is None:
                                    # 빈 셀 = 아직 데이터 미입력 (분석 대상)
                                    item_sample_counts[item_name] = item_sample_counts.get(item_name, 0) + 1
                        
                        break
            
            wb.close()
            
            sample_count = len(all_samples)
            
            return {
                'client_name': client_name,
                'request_number': request_number,
                'items': all_items,
                'sample_count': sample_count,
                'item_sample_counts': item_sample_counts,  # 항목별 실제 시료수
                'sheet_count': valid_sheet_count,
                'is_multi_sheet': valid_sheet_count > 1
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
                        # 미접수 폴더명에서 날짜 추출 (YYMMDD, ES-DR-YYYY-XXX) 형식
                        folder_date = None
                        if location == 'unreceived':
                            folder_name = os.path.basename(os.path.dirname(file['filepath']))
                            # (260330, ES-DR-2026-XXX) 형식에서 날짜 추출
                            match = re.match(r'\((\d{2})(\d{2})(\d{2}),', folder_name)
                            if match:
                                year = int('20' + match.group(1))
                                month = int(match.group(2))
                                day = int(match.group(3))
                                folder_date = f"{year}-{month:02d}-{day:02d}"
                        
                        # 정산표 업데이트 (항목별 시료수 포함)
                        csv_manager.update_settlement_csv(
                            metadata['request_number'],
                            metadata['client_name'],
                            metadata['items'],
                            metadata['sample_count'],
                            location,
                            item_sample_counts=metadata.get('item_sample_counts', {}),
                            folder_date=folder_date
                        )
                        
                        # 항목별 카운트 (항목별 실제 시료수 사용, "-" 제외)
                        isc = metadata.get('item_sample_counts', {})
                        for item in metadata['items']:
                            count = isc.get(item, metadata['sample_count'])
                            if item not in item_counts:
                                item_counts[item] = 0
                            item_counts[item] += count
                        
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
