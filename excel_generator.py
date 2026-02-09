# -*- coding: utf-8 -*-
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import os

try:
    from openpyxl.drawing.image import Image
    IMAGE_SUPPORT = True
except ImportError:
    IMAGE_SUPPORT = False

class ExcelGenerator:
    def __init__(self):
        self.wb = Workbook()
        self.ws = self.wb.active
        self.items_data = {}  # 분석항목 데이터를 저장할 딕셔너리
        
    def create_excel(self, client_name, client_id, selected_items, sample_count, output_path, items_detail, sample_names=None):
        """
        엑셀 파일 생성 (하나의 파일에 여러 시트)
        - 시트1: 시험결과
        - 시트2: 분석항목 상세정보
        """
        # items_detail을 self.items_data에 할당
        self.items_data = items_detail
        
        # 시료명이 없으면 기본 이름 생성
        if sample_names is None:
            sample_names = [f'시료 {i+1}' for i in range(sample_count)]
        
        # 시트1: 시험결과
        self.ws.title = "시험결과"
        
        # 열 너비 설정 (모든 열 12로 통일)
        self.ws.column_dimensions['A'].width = 12
        for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z']:
            self.ws.column_dimensions[col].width = 12
        
        # 헤더 생성
        self._create_header(client_name, client_id)
        
        # 분석항목 테이블 생성 (시료명 전달)
        self._create_analysis_table(selected_items, sample_count, sample_names)
        
        # 시트2: 분석항목 상세정보
        self._create_detail_sheet(selected_items, items_detail)
        
        # 파일 저장
        self.wb.save(output_path)
        
    def _create_header(self, client_name, client_id):
        """헤더 부분 생성"""
        # A1: 시험결과
        self.ws['A1'] = '시험결과'
        self.ws.merge_cells('A1:L1')
        self.ws['A1'].font = Font(size=16, bold=True)
        self.ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        self.ws.row_dimensions[1].height = 30
        
        # A3: 기관명 및 의뢰번호
        self.ws['A3'] = f'기관명 : {client_name}'
        self.ws.merge_cells('A3:E3')
        self.ws['A3'].font = Font(size=11)
        
        self.ws['A4'] = f'의뢰번호 : {client_id}'
        self.ws.merge_cells('A4:E4')
        self.ws['A4'].font = Font(size=11)
        
        # 로고 이미지 추가 (D3 위치)
        # logo.png, logo.jpg, eurofins_logo.png 등의 파일명 지원
        logo_files = ['logo.png', 'logo.jpg', 'logo.jpeg', 'eurofins_logo.png', 'company_logo.png']
        
        if IMAGE_SUPPORT:
            for logo_file in logo_files:
                if os.path.exists(logo_file):
                    try:
                        img = Image(logo_file)
                        # 이미지 크기 조정 (가로 150px, 세로 비율 유지)
                        img.width = 150
                        img.height = int(img.height * (150 / img.width)) if img.width > 0 else 50
                        # 최대 높이 제한
                        if img.height > 60:
                            img.height = 60
                        self.ws.add_image(img, 'D3')
                        break
                    except Exception as e:
                        print(f"로고 이미지 로드 실패: {e}")
                        pass
        
    def _create_analysis_table(self, selected_items, sample_count, sample_names):
        """분석항목 테이블 생성 - 선택된 항목 개수에 따라 동적으로 열 생성"""
        # 테두리 스타일
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 기본항목과 커스텀항목 분리
        basic_items = []
        custom_items = []
        
        for item in selected_items:
            if item in self.items_data:
                basic_items.append(item)
            else:
                custom_items.append(item)
        
        # 기본항목 처리
        if basic_items:
            current_row = 6
            
            # 한 섹션에 표시할 최대 항목 수 (10개 또는 실제 항목 수 중 작은 값)
            items_per_section = min(10, len(basic_items))
            sections = (len(basic_items) + items_per_section - 1) // items_per_section
            
            for section_idx in range(sections):
                # 섹션의 시작/끝 항목 인덱스
                start_idx = section_idx * items_per_section
                end_idx = min(start_idx + items_per_section, len(basic_items))
                section_items = basic_items[start_idx:end_idx]
                section_item_count = len(section_items)
                
                # 테이블 헤더
                self.ws[f'A{current_row}'] = '시험결과'
                end_col_letter = get_column_letter(1 + section_item_count)
                self.ws.merge_cells(f'A{current_row}:{end_col_letter}{current_row}')
                self.ws[f'A{current_row}'].font = Font(bold=True)
                self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                
                # 헤더 테두리 적용
                for col in range(1, 2 + section_item_count):
                    self.ws.cell(current_row, col).border = thin_border
                
                current_row += 1
                
                # 항목 헤더 행 (A열에 Sample, B열부터 항목명 + 단위) - 연한 초록색 배경
                # A열: Sample
                self.ws[f'A{current_row}'] = 'Sample'
                self.ws[f'A{current_row}'].font = Font(bold=True)
                self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                self.ws[f'A{current_row}'].border = thin_border
                self.ws[f'A{current_row}'].fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
                
                # B열부터 항목명 + 단위 (연한 초록색 배경)
                for item_idx, item in enumerate(section_items):
                    col_idx = 2 + item_idx  # B열부터
                    col_letter = get_column_letter(col_idx)
                    
                    # 항목명 + 단위
                    unit = self.items_data[item][2] if item in self.items_data else "-"
                    item_with_unit = f"{item}\n({unit})" if unit and unit != "-" else item
                    
                    self.ws[f'{col_letter}{current_row}'] = item_with_unit
                    self.ws[f'{col_letter}{current_row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    self.ws[f'{col_letter}{current_row}'].border = thin_border
                    self.ws[f'{col_letter}{current_row}'].fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
                
                current_row += 1
                
                # 정량한계 행 추가 (시료 행 위에, 배경색 없음)
                self.ws[f'A{current_row}'] = '정량한계'
                self.ws[f'A{current_row}'].font = Font(bold=True)
                self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                self.ws[f'A{current_row}'].border = thin_border
                
                # B열부터 항목 개수만큼만 셀 생성 (배경색 없음)
                for col_idx in range(2, 2 + section_item_count):
                    col_letter = get_column_letter(col_idx)
                    cell = self.ws[f'{col_letter}{current_row}']
                    cell.border = thin_border
                
                current_row += 1
                
                # 시료 행들 생성
                for sample_idx in range(sample_count):
                    sample_name = sample_names[sample_idx] if sample_idx < len(sample_names) else f'시료 {sample_idx + 1}'
                    
                    # A열: 시료명
                    self.ws[f'A{current_row}'] = sample_name
                    self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                    self.ws[f'A{current_row}'].border = thin_border
                    
                    # B열부터 항목 개수만큼만 셀 생성
                    for col_idx in range(2, 2 + section_item_count):
                        col_letter = get_column_letter(col_idx)
                        self.ws[f'{col_letter}{current_row}'].border = thin_border
                    
                    current_row += 1
                
                # 섹션 사이 빈 행 (마지막 섹션 제외)
                if section_idx < sections - 1:
                    current_row += 1
        
        # 추가항목 섹션
        if custom_items:
            # 빈 행 추가
            if basic_items:
                current_row += 1
            else:
                current_row = 6
            
            custom_item_count = len(custom_items)
            
            # 테이블 헤더
            self.ws[f'A{current_row}'] = '시험결과'
            end_col_letter = get_column_letter(1 + custom_item_count)
            self.ws.merge_cells(f'A{current_row}:{end_col_letter}{current_row}')
            self.ws[f'A{current_row}'].font = Font(bold=True)
            self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
            
            # 헤더 테두리 적용
            for col in range(1, 2 + custom_item_count):
                self.ws.cell(current_row, col).border = thin_border
            
            current_row += 1
            
            # 추가항목 헤더 행 (A열에 Sample, B열부터 항목명) - 연한 초록색 배경
            # A열: Sample
            self.ws[f'A{current_row}'] = 'Sample'
            self.ws[f'A{current_row}'].font = Font(bold=True)
            self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
            self.ws[f'A{current_row}'].border = thin_border
            self.ws[f'A{current_row}'].fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
            
            # B열부터 항목명 (연한 초록색 배경)
            for item_idx, item in enumerate(custom_items):
                col_idx = 2 + item_idx  # B열부터
                col_letter = get_column_letter(col_idx)
                
                self.ws[f'{col_letter}{current_row}'] = item
                self.ws[f'{col_letter}{current_row}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                self.ws[f'{col_letter}{current_row}'].border = thin_border
                self.ws[f'{col_letter}{current_row}'].fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
            
            current_row += 1
            
            # 정량한계 행 (배경색 없음)
            self.ws[f'A{current_row}'] = '정량한계'
            self.ws[f'A{current_row}'].font = Font(bold=True)
            self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
            self.ws[f'A{current_row}'].border = thin_border
            
            for item_idx in range(custom_item_count):
                col_idx = 2 + item_idx
                col_letter = get_column_letter(col_idx)
                cell = self.ws[f'{col_letter}{current_row}']
                cell.border = thin_border
            
            current_row += 1
            
            # 분석방법 행 (배경색 없음)
            self.ws[f'A{current_row}'] = '분석방법'
            self.ws[f'A{current_row}'].font = Font(bold=True)
            self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
            self.ws[f'A{current_row}'].border = thin_border
            
            for item_idx in range(custom_item_count):
                col_idx = 2 + item_idx
                col_letter = get_column_letter(col_idx)
                cell = self.ws[f'{col_letter}{current_row}']
                cell.border = thin_border
            
            current_row += 1
            
            # 시료 행들 생성
            for sample_idx in range(sample_count):
                sample_name = sample_names[sample_idx] if sample_idx < len(sample_names) else f'시료 {sample_idx + 1}'
                
                # A열: 시료명
                self.ws[f'A{current_row}'] = sample_name
                self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                self.ws[f'A{current_row}'].border = thin_border
                
                # 추가항목 열들
                for item_idx in range(custom_item_count):
                    col_idx = 2 + item_idx
                    col_letter = get_column_letter(col_idx)
                    self.ws[f'{col_letter}{current_row}'].border = thin_border
                
                current_row += 1
        
    def _create_sample_rows(self, sample_count, total_items, sample_names):
        """시료명 입력 행 생성"""
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        sections = (total_items + 9) // 10  # 10개씩 나눈 섹션 수
        
        for section in range(sections):
            # 첫 섹션은 8행부터, 이후는 헤더 포함해서 계산
            if section == 0:
                start_row = 8
            else:
                start_row = 8 + section * (sample_count + 2)  # 헤더 1행 + 빈 행 1행
            
            # 각 섹션의 시료 행 생성
            for i in range(sample_count):
                row_num = start_row + i
                
                # A열: 시료명 입력 (사용자가 입력한 시료명 사용)
                sample_name = sample_names[i] if i < len(sample_names) else f'시료 {i+1}'
                self.ws[f'A{row_num}'] = sample_name
                self.ws[f'A{row_num}'].alignment = Alignment(horizontal='center', vertical='center')
                self.ws[f'A{row_num}'].border = thin_border
                
                # B~L열: 데이터 입력 셀
                for col in range(2, 13):
                    cell = self.ws.cell(row_num, col)
                    cell.border = thin_border
                    cell.alignment = Alignment(horizontal='center', vertical='center')
    
    def _create_detail_sheet(self, selected_items, items_detail):
        """시트2: 분석항목 상세정보 생성"""
        # 새 시트 생성
        ws2 = self.wb.create_sheet(title="Sheet2")
        
        # 열 너비 설정
        ws2.column_dimensions['A'].width = 20
        ws2.column_dimensions['B'].width = 15
        ws2.column_dimensions['C'].width = 15
        ws2.column_dimensions['D'].width = 35
        ws2.column_dimensions['E'].width = 15
        
        # 테두리 스타일
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 헤더 생성 (A2:E2)
        headers = ['항목', '관련기준', '측정분석값', '측정분석방법 / 기기명', '단위']
        header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        
        for col_idx, header in enumerate(headers, start=1):
            cell = ws2.cell(2, col_idx, header)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = thin_border
            cell.fill = header_fill
        
        # 선택된 항목들의 상세 정보 입력
        current_row = 3
        for item in selected_items:
            if item in items_detail:
                detail = items_detail[item]
                
                # A열: 항목명
                cell_a = ws2.cell(current_row, 1, item)
                cell_a.alignment = Alignment(horizontal='center', vertical='center')
                cell_a.border = thin_border
                
                # B열: 관련기준
                cell_b = ws2.cell(current_row, 2, detail[0])
                cell_b.alignment = Alignment(horizontal='center', vertical='center')
                cell_b.border = thin_border
                
                # C열: 측정분석값 (공백)
                cell_c = ws2.cell(current_row, 3, "")
                cell_c.alignment = Alignment(horizontal='center', vertical='center')
                cell_c.border = thin_border
                cell_c.fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
                
                # D열: 측정분석방법 / 기기명
                cell_d = ws2.cell(current_row, 4, detail[1])
                cell_d.alignment = Alignment(horizontal='center', vertical='center')
                cell_d.border = thin_border
                
                # E열: 단위
                cell_e = ws2.cell(current_row, 5, detail[2])
                cell_e.alignment = Alignment(horizontal='center', vertical='center')
                cell_e.border = thin_border
                
                current_row += 1
    
    def _create_summary_sheet(self, client_name, client_id, selected_items, sample_count, sample_names):
        """시트3: 의뢰 정보 요약"""
        from datetime import datetime
        
        ws3 = self.wb.create_sheet(title="의뢰정보")
        
        # 열 너비 설정
        ws3.column_dimensions['A'].width = 20
        ws3.column_dimensions['B'].width = 40
        
        # 스타일
        header_font = Font(bold=True, size=12)
        title_fill = PatternFill(start_color='E3F2FD', end_color='E3F2FD', fill_type='solid')
        
        # 제목
        ws3['A1'] = '의뢰 정보 요약'
        ws3['A1'].font = Font(bold=True, size=14)
        ws3.merge_cells('A1:B1')
        
        # 기본 정보
        row = 3
        info_data = [
            ('의뢰번호', client_id),
            ('기관명', client_name),
            ('시료 개수', f'{sample_count}개'),
            ('분석항목 수', f'{len(selected_items)}개'),
            ('생성일시', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
        ]
        
        for label, value in info_data:
            ws3[f'A{row}'] = label
            ws3[f'A{row}'].font = header_font
            ws3[f'A{row}'].fill = title_fill
            ws3[f'B{row}'] = value
            row += 1
        
        # 시료명 목록
        row += 1
        ws3[f'A{row}'] = '시료명 목록'
        ws3[f'A{row}'].font = header_font
        ws3[f'A{row}'].fill = title_fill
        ws3.merge_cells(f'A{row}:B{row}')
        row += 1
        
        for i, sample_name in enumerate(sample_names, 1):
            ws3[f'A{row}'] = f'{i}.'
            ws3[f'B{row}'] = sample_name
            row += 1
        
        # 분석항목 목록
        row += 1
        ws3[f'A{row}'] = '분석항목 목록'
        ws3[f'A{row}'].font = header_font
        ws3[f'A{row}'].fill = title_fill
        ws3.merge_cells(f'A{row}:B{row}')
        row += 1
        
        for i, item in enumerate(selected_items, 1):
            ws3[f'A{row}'] = f'{i}.'
            ws3[f'B{row}'] = item
            row += 1

    def create_excel_matrix(self, client_name, client_id, sample_items, output_path, items_detail):
        """
        시료별 분석항목 매트릭스 기반 엑셀 생성
        sample_items: {시료명: [항목1, 항목2, ...]}
        """
        # items_detail을 self.items_data에 할당
        self.items_data = items_detail
        
        # 시트1: 시험결과
        self.ws.title = "시험결과"
        
        # 열 너비 설정
        self.ws.column_dimensions['A'].width = 15
        for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L']:
            self.ws.column_dimensions[col].width = 10
        
        # 헤더 생성
        self._create_header(client_name, client_id)
        
        # 시료명 리스트
        sample_names = list(sample_items.keys())
        
        # 분석항목 테이블 생성 (시료별 항목 매트릭스)
        self._create_analysis_table_matrix(sample_items, sample_names)
        
        # 시트2: 분석항목 상세정보 (모든 항목)
        all_items = set()
        for items in sample_items.values():
            all_items.update(items)
        self._create_detail_sheet(list(all_items), items_detail)
        
        # 파일 저장
        self.wb.save(output_path)
    
    def _create_analysis_table_matrix(self, sample_items, sample_names):
        """시료별 항목 매트릭스 기반 분석항목 테이블 생성 - 행: 시료, 열: 항목(10개씩)"""
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 테이블 헤더 (A6:L6)
        self.ws['A6'] = '시험결과'
        self.ws.merge_cells('A6:L6')
        self.ws['A6'].font = Font(bold=True)
        self.ws['A6'].alignment = Alignment(horizontal='center', vertical='center')
        
        # 헤더 테두리 적용
        for col in range(1, 13):
            self.ws.cell(6, col).border = thin_border
        
        # 각 시료별로 행 생성
        current_row = 7
        section_num = 1
        
        for sample_idx, sample_name in enumerate(sample_names):
            items = sample_items.get(sample_name, [])
            
            if not items:
                continue
            
            # 항목을 10개씩 나누어 처리
            for section_start in range(0, len(items), 10):
                section_items = items[section_start:section_start + 10]
                
                # 새 섹션 시작 시 헤더 추가 (첫 시료의 첫 섹션 제외)
                if sample_idx == 0 and section_start == 0:
                    # 첫 섹션 헤더
                    self.ws[f'A{current_row}'] = 'Sample'
                    self.ws[f'A{current_row}'].font = Font(bold=True)
                    self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                    self.ws[f'A{current_row}'].fill = PatternFill(start_color='B4C7E7', end_color='B4C7E7', fill_type='solid')
                    self.ws[f'A{current_row}'].border = thin_border
                    
                    self.ws[f'B{current_row}'] = f'분석항목({section_num})'
                    self.ws.merge_cells(f'B{current_row}:L{current_row}')
                    for col in range(2, 13):
                        cell = self.ws.cell(current_row, col)
                        cell.font = Font(bold=True)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                        cell.fill = PatternFill(start_color='B4C7E7', end_color='B4C7E7', fill_type='solid')
                        cell.border = thin_border
                    
                    current_row += 1
                elif section_start > 0:
                    # 같은 시료의 다음 섹션이면 빈 행 추가 후 헤더
                    current_row += 1
                    section_num += 1
                    
                    self.ws[f'A{current_row}'] = 'Sample'
                    self.ws[f'A{current_row}'].font = Font(bold=True)
                    self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                    self.ws[f'A{current_row}'].fill = PatternFill(start_color='B4C7E7', end_color='B4C7E7', fill_type='solid')
                    self.ws[f'A{current_row}'].border = thin_border
                    
                    self.ws[f'B{current_row}'] = f'분석항목({section_num})'
                    self.ws.merge_cells(f'B{current_row}:L{current_row}')
                    for col in range(2, 13):
                        cell = self.ws.cell(current_row, col)
                        cell.font = Font(bold=True)
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                        cell.fill = PatternFill(start_color='B4C7E7', end_color='B4C7E7', fill_type='solid')
                        cell.border = thin_border
                    
                    current_row += 1
                
                # 시료명 (A열)
                self.ws.cell(row=current_row, column=1, value=sample_name)
                self.ws.cell(row=current_row, column=1).font = Font(bold=True, size=11)
                self.ws.cell(row=current_row, column=1).alignment = Alignment(horizontal='center', vertical='center')
                self.ws.cell(row=current_row, column=1).fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
                self.ws.cell(row=current_row, column=1).border = thin_border
                
                # 분석항목 배치 (B~K열, 최대 10개)
                for idx, item in enumerate(section_items):
                    col_idx = 2 + idx  # B열부터
                    self.ws.cell(row=current_row, column=col_idx, value=item)
                    self.ws.cell(row=current_row, column=col_idx).font = Font(size=10)
                    self.ws.cell(row=current_row, column=col_idx).alignment = Alignment(horizontal='center', vertical='center')
                    self.ws.cell(row=current_row, column=col_idx).border = thin_border
                
                # 빈 셀에도 테두리 적용
                for col_idx in range(2 + len(section_items), 12):
                    self.ws.cell(row=current_row, column=col_idx).border = thin_border
                
                current_row += 1
            
            # 다음 시료로 넘어갈 때 섹션 번호 증가 (새 섹션 시작)
            if sample_idx < len(sample_names) - 1:
                # 다음 시료가 있으면 빈 행 추가 후 새 섹션 헤더
                current_row += 1
                section_num += 1
                
                self.ws[f'A{current_row}'] = 'Sample'
                self.ws[f'A{current_row}'].font = Font(bold=True)
                self.ws[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
                self.ws[f'A{current_row}'].fill = PatternFill(start_color='B4C7E7', end_color='B4C7E7', fill_type='solid')
                self.ws[f'A{current_row}'].border = thin_border
                
                self.ws[f'B{current_row}'] = f'분석항목({section_num})'
                self.ws.merge_cells(f'B{current_row}:L{current_row}')
                for col in range(2, 13):
                    cell = self.ws.cell(current_row, col)
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.fill = PatternFill(start_color='B4C7E7', end_color='B4C7E7', fill_type='solid')
                    cell.border = thin_border
                
                current_row += 1
    
    def _create_summary_sheet_matrix(self, client_name, client_id, sample_items):
        """의뢰 정보 요약 시트 생성 (매트릭스 버전)"""
        from datetime import datetime
        
        # 새 시트 생성
        ws_summary = self.wb.create_sheet(title="의뢰정보")
        
        # 열 너비 설정
        ws_summary.column_dimensions['A'].width = 20
        ws_summary.column_dimensions['B'].width = 50
        
        # 제목
        ws_summary['A1'] = "의뢰 정보 요약"
        ws_summary['A1'].font = Font(bold=True, size=14)
        ws_summary.merge_cells('A1:B1')
        
        # 기본 정보
        row = 3
        ws_summary.cell(row=row, column=1, value="기관명")
        ws_summary.cell(row=row, column=2, value=client_name)
        ws_summary.cell(row=row, column=1).font = Font(bold=True)
        
        row += 1
        ws_summary.cell(row=row, column=1, value="의뢰번호")
        ws_summary.cell(row=row, column=2, value=client_id)
        ws_summary.cell(row=row, column=1).font = Font(bold=True)
        
        row += 1
        ws_summary.cell(row=row, column=1, value="시료 수")
        ws_summary.cell(row=row, column=2, value=len(sample_items))
        ws_summary.cell(row=row, column=1).font = Font(bold=True)
        
        row += 1
        ws_summary.cell(row=row, column=1, value="생성 일시")
        ws_summary.cell(row=row, column=2, value=datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        ws_summary.cell(row=row, column=1).font = Font(bold=True)
        
        # 시료별 분석항목
        row += 2
        ws_summary.cell(row=row, column=1, value="시료별 분석항목")
        ws_summary.cell(row=row, column=1).font = Font(bold=True, size=12)
        ws_summary.merge_cells(f'A{row}:B{row}')
        
        row += 1
        for sample_name, items in sample_items.items():
            ws_summary.cell(row=row, column=1, value=sample_name)
            ws_summary.cell(row=row, column=2, value=', '.join(items))
            ws_summary.cell(row=row, column=1).font = Font(bold=True)
            ws_summary.cell(row=row, column=1).fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
            row += 1
