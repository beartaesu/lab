# -*- coding: utf-8 -*-
from flask import Flask, render_template, request, send_file, jsonify
from excel_generator import ExcelGenerator
from nas_helper import NASHelper
from database import AnalysisDatabase
from csv_manager import CSVManager
from excel_editor import ExcelEditor
import os
from datetime import datetime
import tempfile

app = Flask(__name__)
nas_helper = NASHelper()
db = AnalysisDatabase()
csv_manager = CSVManager()
excel_editor = ExcelEditor(nas_helper)

# 분석항목 데이터
ITEMS_DATA = {
    # ══ 일반수질오염물질 ══════════════════════════════════════════
    "니켈과 그 화합물(Ni)": ["-", "ES 04403.3b / ICP-OES", "mg/L"],
    "총대장균군": ["-", "ES 04701.3g / 인큐베이터", "총대장균군수/mL"],
    "망간과 그 화합물(Mn)": ["-", "ES 04404.3b / ICP-OES", "mg/L"],
    "바륨화합물(Ba)": ["-", "ES 04405.2b / ICP-OES", "mg/L"],
    "부유물질(SS)": ["-", "ES 04303.1c / 전자식지시저울", "mg/L"],
    "산과 알칼리류(pH)": ["-", "ES 04306.1d / pH미터", "-"],
    "색소(색도)": ["-", "ES 04304.1d / UV", "도"],
    "세제류(ABS)": ["-", "ES 04359.2c / CFA", "mg/L"],
    "아연과 그 화합물(Zn)": ["-", "ES 04409.3b / ICP-OES", "mg/L"],
    "염소화합물": ["-", "ES 04356.1c / Ion Chromatography", "mg/L"],
    "생물화학적산소요구량(BOD)": ["-", "ES 04305.1c / DO미터", "mg/L"],
    "화학적산소요구량(COD)": ["-", "ES 04315.1b / 수욕조", "mg/L"],
    "총유기탄소(TOC)": ["-", "ES 04311.1d / TOC-L", "mg/L"],
    "노말헥산추출물질(광유류)": ["-", "ES 04302.1b / 전자식지시저울", "mg/L"],
    "노말헥산추출물질(동식물유지류)": ["-", "ES 04302.1b / 전자식지시저울", "mg/L"],
    "총인(T-P)": ["-", "ES 04362.2b / CFA", "mg/L"],
    "주석과 그 화합물(Sn)": ["-", "ES 04414.3a / ICP-OES", "mg/L"],
    "총질소(T-N)": ["-", "ES 04363.4c / CFA", "mg/L"],
    "철과 그 화합물(Fe)": ["-", "ES 04412.3a / ICP-OES", "mg/L"],
    "크롬(Cr)": ["-", "ES 04414.3a / ICP-OES", "mg/L"],
    "불소화합물(F)": ["-", "ES 04350.1b / Ion Chromatography", "mg/L"],
    "페놀류": ["-", "ES 04365.2b / CFA", "mg/L"],
    "황과 그 화합물": ["-", "ES 04366.1b / Ion Chromatography", "mg/L"],
    "생태독성물질(TU)": ["-", "ES 04704.1b / 인큐베이터", "TU"],
    "퍼클로레이트": ["-", "ES 04364.1c / LC-MS/MS", "mg/L"],
    "톨루엔": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "자일렌": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "과불화옥탄산(PFOA)": ["-", "ES 04506.1 / LC-MS/MS", "μg/L"],
    "과불화옥탄술폰산(PFOS)": ["-", "ES 04506.1 / LC-MS/MS", "μg/L"],
    "과불화헥산술폰산(PFHxS)": ["-", "ES 04506.1 / LC-MS/MS", "μg/L"],
    # ══ 특정수질유해물질 32종 ═════════════════════════════════════
    "구리와 그 화합물(Cu)": ["-", "ES 04401.3b / ICP-OES", "mg/L"],
    "납과 그 화합물(Pb)": ["-", "ES 04402.3b / ICP-OES", "mg/L"],
    "비소와 그 화합물(As)": ["-", "ES 04406.1d / AA", "mg/L"],
    "수은과 그 화합물(Hg)": ["-", "ES 04408.1b/ 수은분석기", "mg/L"],
    "시안화합물(CN)": ["-", "ES 04353.3d / CFA", "mg/L"],
    "유기인 화합물": ["-", "ES 04503.1c / GC-NPD", "mg/L"],
    "6가크롬 화합물": ["-", "ES 04415.3c / ICP-OES", "mg/L"],
    "카드뮴과 그 화합물(Cd)": ["-", "ES 04413.3b / ICP-OES", "mg/L"],
    "테트라클로로에틸렌": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "트리클로로에틸렌": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "폴리클로리네이티드바이페닐(PCB)": ["-", "ES 04504.1b / GC-ECD", "mg/L"],
    "셀레늄과 그 화합물(Se)": ["-", "ES 04407.1c / AA", "mg/L"],
    "벤젠": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "사염화탄소": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "디클로로메탄": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "1,1-디클로로에틸렌": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "1,2-디클로로에탄": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "클로로포름": ["-", "ES 04603.2b / HS-GC/MS", "mg/L"],
    "1,4-다이옥산": ["-", "ES 04601.4b / GC-MS", "mg/L"],
    "디에틸헥실프탈레이트(DEHP)": ["-", "ES 04501.1b / GC-MS", "mg/L"],
    "염화비닐": ["-", "ES 04602.1b / HS-GC/MS", "mg/L"],
    "아크릴로니트릴": ["-", "ES 04602.1b / HS-GC/MS", "mg/L"],
    "브로모포름": ["-", "ES 04602.1b / HS-GC/MS", "mg/L"],
    "아크릴아미드": ["-", "ES 04609.1a / GC-MS", "mg/L"],
    "나프탈렌": ["-", "ES 04607.1 / HS-GC/MS", "mg/L"],
    "폼알데하이드": ["-", "ES 04605.3 / HS-GC/MS", "mg/L"],
    "에피클로로하이드린": ["-", "ES 04608.1 / GC-MS", "mg/L"],
    "페놀": ["-", "ES 04611.1 / GC-MS", "mg/L"],
    "펜타클로로페놀": ["-", "ES 04612.1 / GC-MS", "mg/L"],
    "스티렌": ["-", "ES 04610.1 / HS-GC/MS", "mg/L"],
    "비스(2-에틸헥실)아디페이트(DEHA)": ["-", "ES 04505.1 / GC-MS", "mg/L"],
    "안티몬(Sb)": ["-", "ES 04410.1b / ICP-OES", "mg/L"],
    # ══ 기타 항목 (법령 외) ══════════════════════════════════════
    "용존유기탄소(DOC)": ["-", "ES 04311.1c / TOC-L", "mg/L"],
    "총노말헥산": ["-", "ES 04302.1b / 전자식지시저울", "mg/L"],
    "UV254": ["-", "UV / 흡광광도계", "-"],
    "클로로필-a(Chl-a)": ["-", "ES 04312.1a / UV", "mg/L"],
    "암모니아성질소(NH3-N)": ["-", "ES 04355.1 / UV", "mg/L"],
    "아질산성질소(NO2-N)": ["-", "ES 04350.1b / UV", "mg/L"],
    "질산성질소(NO3-N)": ["-", "ES 04350.1b / UV", "mg/L"],
    "인산염인(PO4-P)": ["-", "ES 04350.1b / UV", "mg/L"],
    "탁도": ["-", "ES 04313.1c / 탁도계", "NTU"],
    "용존산소(DO)": ["-", "ES 04308.2c / DO미터", "mg/L"],
    "황산이온(SO4²⁻)": ["-", "ES 04366.1b / Ion Chromatography", "mg/L"],
    "칼슘(Ca)": ["-", "ES 04400.3c / ICP", "mg/L"],
    "수온": ["-", "ES 04307.1b / 수질다항목측정기", "℃"],
    "칼슘EPA(Ca)": ["-", "EPA Method 200.7 / ICP-OES", "mg/L"],
    "총알칼리도": ["-", "KS I ISO9963-1 / -", "mg/L"],
    "전기전도도": ["-", "ES 04310.1d / 전기전도도 측정기", "uS/cm"],
    "실리카(SiO2)": ["-", "Standard Method 4500-SiO2 / UV", "mg/L"],
    "염소이온(Cl⁻)": ["-", "ES 04350.1b / Ion Chromatography", "mg/L"],
    "헥사클로로벤젠": ["-", "ES 04606.1 / GC-MS", "mg/L"],
    # ══ 추가 항목 ═══════════════════════════════════════════════
    "증발잔류물": ["-", "ES 04303.1c / 전자식지시저울", "mg/L"],
    "총 경도(mg/L as CaCO3)": ["-", "ES 05301.1e", "mg/L as CaCO3"],
    "총용존고형물(TDS)": ["-", "ES 04303.1c / 전자식지시저울", "mg/L"],
    "알루미늄(Al)": ["-", "ES 04150.1c.7.3 / ICP-OES", "mg/L"],
    "마그네슘(Mg)": ["-", "ES 04150.1c.7.3 / ICP-OES", "mg/L"],
    "칼륨(K)": ["-", "ES 04150.1c.7.3 / ICP-OES", "mg/L"],
    "나트륨(Na)": ["-", "ES 04150.1c.7.3 / ICP-OES", "mg/L"],
}

@app.route('/')
def index():
    """메인 페이지"""
    # 기본 저장 위치 (측정인)
    default_location = 'measurer'
    
    # NAS에서 다음 의뢰번호 가져오기 (기본: 측정인)
    next_request_number = nas_helper.get_next_request_number(default_location)
    nas_connected = nas_helper.check_nas_connection()
    recent_numbers = nas_helper.get_last_request_numbers(5, default_location)  # 측정인 폴더만
    location_options = nas_helper.get_location_options()
    
    # 기본항목 정의
    basic_items = ['산과 알칼리류(pH)', '부유물질(SS)', '생물화학적산소요구량(BOD)', '총질소(T-N)', '총인(T-P)', '총유기탄소(TOC)']
    
    # 올해 통계 (이번 달 대신)
    yearly_stats = db.get_yearly_stats()
    
    # URL 파라미터로 업체명이 전달된 경우
    preset_client = request.args.get('client', '')
    
    return render_template(
        'index.html', 
        items=list(ITEMS_DATA.keys()),
        next_request_number=next_request_number,
        nas_connected=nas_connected,
        recent_numbers=recent_numbers,
        location_options=location_options,
        basic_items=basic_items,
        yearly_stats=yearly_stats,
        preset_client=preset_client
    )

@app.route('/api/next-number')
def get_next_number():
    """다음 의뢰번호 API (저장 위치에 따라 다른 번호)"""
    location = request.args.get('location', 'measurer')
    date_str = request.args.get('date', '')  # YYYY-MM-DD 형식
    
    next_number = nas_helper.get_next_request_number(location)
    
    # 날짜가 지정되면 의뢰번호의 날짜 부분을 변경
    if date_str and next_number:
        try:
            from datetime import datetime
            date_obj = datetime.strptime(date_str, '%Y-%m-%d')
            
            if location == 'measurer':
                # ENE-YYMMDD-XXX 형식
                parts = next_number.split('-')
                if len(parts) == 3:
                    new_date = date_obj.strftime('%y%m%d')
                    next_number = f"{parts[0]}-{new_date}-{parts[2]}"
            elif location == 'unreceived':
                # ES-DR-YYYY-XXX 형식
                parts = next_number.split('-')
                if len(parts) == 4:
                    new_year = str(date_obj.year)
                    next_number = f"{parts[0]}-{parts[1]}-{new_year}-{parts[3]}"
        except:
            pass  # 날짜 파싱 실패 시 원래 번호 사용
    
    nas_connected = nas_helper.check_nas_connection()
    recent_numbers = nas_helper.get_last_request_numbers(5, location)  # 해당 위치의 최근 번호만
    
    return jsonify({
        'next_number': next_number,
        'nas_connected': nas_connected,
        'recent_numbers': recent_numbers
    })

@app.route('/api/stats')
def get_stats():
    """통계 데이터 API"""
    stats_type = request.args.get('type', 'monthly')
    year = request.args.get('year', type=int)
    month = request.args.get('month', type=int)
    
    if stats_type == 'monthly':
        stats = db.get_monthly_stats(year, month)
    elif stats_type == 'yearly':
        stats = db.get_yearly_stats(year)
    elif stats_type == 'all_time':
        stats = db.get_all_time_stats()
    elif stats_type == 'trend':
        months = request.args.get('months', 12, type=int)
        stats = db.get_monthly_trend(months)
    else:
        stats = db.get_monthly_stats()
    
    return jsonify(stats)

@app.route('/api/recent-requests')
def get_recent_requests():
    """최근 의뢰 목록 API"""
    limit = request.args.get('limit', 10, type=int)
    requests = db.get_recent_requests(limit)
    return jsonify(requests)

@app.route('/api/client-preset/<client_name>')
def get_client_preset(client_name):
    """업체 프리셋 조회 API"""
    preset = db.get_client_preset(client_name)
    if preset:
        return jsonify(preset)
    else:
        return jsonify({'error': '프리셋을 찾을 수 없습니다.'}), 404

@app.route('/api/client-search')
def search_clients():
    """업체명 검색 API (자동완성)"""
    query = request.args.get('q', '')
    if len(query) < 1:
        return jsonify([])
    
    results = db.search_clients(query)
    return jsonify(results)

@app.route('/api/client-presets')
def get_all_presets():
    """모든 업체 프리셋 목록 API"""
    limit = request.args.get('limit', 50, type=int)
    presets = db.get_all_client_presets(limit)
    return jsonify(presets)

@app.route('/api/client-preset/<client_name>', methods=['DELETE'])
def delete_preset(client_name):
    """업체 프리셋 삭제 API"""
    success = db.delete_client_preset(client_name)
    if success:
        return jsonify({'message': '프리셋이 삭제되었습니다.'})
    else:
        return jsonify({'error': '삭제 실패'}), 500

@app.route('/presets')
def presets_page():
    """업체 프리셋 관리 페이지"""
    presets = db.get_all_client_presets()
    return render_template('presets.html', presets=presets)

@app.route('/api/csv-status')
def csv_status():
    """CSV 파일 상태 확인 API"""
    status = csv_manager.check_csv_files()
    return jsonify(status)

@app.route('/api/csv-summary')
def csv_summary():
    """CSV 요약 통계 API"""
    year = request.args.get('year', datetime.now().year, type=int)
    month = request.args.get('month', datetime.now().month, type=int)
    
    settlement = csv_manager.get_settlement_summary(year, month)
    items = csv_manager.get_items_summary(year, month)
    
    return jsonify({
        'settlement': settlement,
        'items': items,
        'year': year,
        'month': month
    })

@app.route('/api/export-monthly-report')
def export_monthly_report():
    """월간 리포트 다운로드"""
    year = request.args.get('year', datetime.now().year, type=int)
    month = request.args.get('month', datetime.now().month, type=int)
    
    temp_dir = tempfile.gettempdir()
    filename = f'월간리포트_{year}년{month}월.csv'
    filepath = os.path.join(temp_dir, filename)
    
    success = csv_manager.export_monthly_report(year, month, filepath)
    
    if success:
        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='text/csv'
        )
    else:
        return jsonify({'error': '리포트 생성 실패'}), 500

@app.route('/csv-viewer')
def csv_viewer():
    """CSV 파일 뷰어 페이지"""
    csv_status = csv_manager.check_csv_files()
    
    # 정산표 데이터 읽기
    settlement_data = []
    if csv_status['settlement_exists']:
        settlement_data = csv_manager.read_settlement_csv()
    
    # 항목정리 데이터 읽기
    items_data = []
    if csv_status['items_summary_exists']:
        items_data = csv_manager.read_items_summary_csv()
    
    return render_template(
        'csv_viewer.html',
        csv_status=csv_status,
        settlement_data=settlement_data,
        items_data=items_data
    )

@app.route('/stats')
def stats_page():
    """통계 페이지"""
    monthly_stats = db.get_monthly_stats()
    yearly_stats = db.get_yearly_stats()
    all_time_stats = db.get_all_time_stats()
    recent_requests = db.get_recent_requests(20)
    trend_data = db.get_monthly_trend(6)
    
    return render_template(
        'stats.html',
        monthly_stats=monthly_stats,
        yearly_stats=yearly_stats,
        all_time_stats=all_time_stats,
        recent_requests=recent_requests,
        trend_data=trend_data
    )

@app.route('/item-selection')
def item_selection():
    """2단계: 시료별 분석항목 선택 페이지"""
    # URL 파라미터로 데이터 받기
    request_date = request.args.get('request_date', '')
    client_name = request.args.get('client_name', '')
    client_name_detail = request.args.get('client_name_detail', '')
    client_id = request.args.get('client_id', '')
    sample_names_str = request.args.get('sample_names', '')
    save_location = request.args.get('save_location', 'measurer')
    save_to_nas = request.args.get('save_to_nas', 'true') == 'true'
    
    # 시료명 파싱
    sample_names = []
    if sample_names_str:
        sample_names = sample_names_str.split('|||')  # 구분자로 파싱
    
    # 기본항목 정의
    basic_items = ['산과 알칼리류(pH)', '부유물질(SS)', '생물화학적산소요구량(BOD)', '총질소(T-N)', '총인(T-P)', '총유기탄소(TOC)']
    
    # 일반/특정 항목 그룹 정의
    all_items = list(ITEMS_DATA.keys())
    # 특정수질유해물질 32종 시작점
    specific_start = all_items.index('구리와 그 화합물(Cu)')
    # 기타 항목 시작점
    etc_start_key = '용존유기탄소(DOC)'
    etc_start = all_items.index(etc_start_key) if etc_start_key in all_items else len(all_items)
    
    general_items = all_items[:specific_start]
    specific_items = all_items[specific_start:etc_start]
    
    return render_template(
        'item_selection.html',
        items=all_items,
        basic_items=basic_items,
        general_items=general_items,
        specific_items=specific_items,
        request_date=request_date,
        client_name=client_name,
        client_name_detail=client_name_detail,
        client_id=client_id,
        sample_names=sample_names,
        save_location=save_location,
        save_to_nas=save_to_nas
    )

@app.route('/generate-simple', methods=['POST'])
def generate_simple_excel():
    """간단한 엑셀 생성 (항목 없이 기본 정보만)"""
    try:
        data = request.get_json()
        
        request_date = data.get('request_date', '').strip()
        client_name = data.get('client_name', '').strip()
        client_name_detail = data.get('client_name_detail', '').strip()
        client_id = data.get('client_id', '').strip()
        sample_names = data.get('sample_names', [])
        save_location = data.get('save_location', 'measurer')
        
        # 유효성 검사
        if not client_name:
            return jsonify({'error': '업체명을 입력해주세요.'}), 400
        if not client_name_detail:
            return jsonify({'error': '업체명상세를 입력해주세요.'}), 400
        if not client_id:
            return jsonify({'error': '의뢰번호를 입력해주세요.'}), 400
        if not sample_names or len(sample_names) == 0:
            return jsonify({'error': '최소 1개 이상의 시료명을 입력해주세요.'}), 400
        
        # 날짜 처리 (YYMMDD 형식)
        if request_date:
            try:
                date_obj = datetime.strptime(request_date, '%Y-%m-%d')
                date_str = date_obj.strftime('%y%m%d')
            except:
                date_str = datetime.now().strftime('%y%m%d')
        else:
            date_str = datetime.now().strftime('%y%m%d')
        
        # 파일명/폴더명 생성 (업체명상세 사용)
        if save_location == 'measurer':
            base_filename = f'({client_id}) {client_name_detail}'
        else:
            base_filename = f'({date_str}, {client_id}) {client_name_detail}'
        
        filename = f'{base_filename}.xlsx'
        
        # NAS 경로 설정
        if nas_helper.check_nas_connection():
            nas_folder_path = nas_helper.get_save_path_with_date(save_location, client_name_detail, client_id, date_str)
            
            try:
                if not os.path.exists(nas_folder_path):
                    os.makedirs(nas_folder_path)
                    
                    # 하위 폴더 생성 (data, 시료사진, COC)
                    subfolders = ['data', '시료사진', 'COC']
                    for subfolder in subfolders:
                        subfolder_path = os.path.join(nas_folder_path, subfolder)
                        os.makedirs(subfolder_path, exist_ok=True)
                
                # 파일명 중복 확인
                filepath = os.path.join(nas_folder_path, filename)
                counter = 1
                while os.path.exists(filepath):
                    filename = f'{base_filename} ({counter}).xlsx'
                    filepath = os.path.join(nas_folder_path, filename)
                    counter += 1
                
            except Exception as e:
                print(f"NAS 저장 실패: {e}")
                return jsonify({'error': f'NAS 저장 실패: {str(e)}'}), 500
        else:
            return jsonify({'error': 'NAS 연결 실패'}), 500
        
        # 빈 엑셀 생성 (항목 없이)
        generator = ExcelGenerator()
        generator.create_empty_excel(client_name_detail, client_id, sample_names, filepath)
        
        # 복사된 항목이 있으면 자동 추가
        copied_items = data.get('copied_items', [])
        if copied_items:
            # 모든 시료에 동일 항목 적용
            sample_items = {name: copied_items for name in sample_names}
            result = excel_editor.add_analysis_items(filepath, copied_items, ITEMS_DATA, sample_items=sample_items)
            if result.get('success'):
                # 정산표에 항목 포함하여 업데이트
                db.save_request_data(client_id, client_name, copied_items, len(sample_names), save_location)
                csv_manager.update_settlement_csv(client_id, client_name, copied_items, len(sample_names), save_location)
                csv_manager.update_items_summary_csv(client_id, client_name, copied_items, len(sample_names), save_location)
            else:
                # 항목 추가 실패해도 빈 엑셀은 생성됨
                db.save_request_data(client_id, client_name, [], len(sample_names), save_location)
                csv_manager.update_settlement_csv(client_id, client_name, [], len(sample_names), save_location)
        else:
            # 데이터베이스에 저장 (항목 없이)
            db.save_request_data(client_id, client_name, [], len(sample_names), save_location)
            # 정산표 업데이트 (항목 없이)
            csv_manager.update_settlement_csv(client_id, client_name, [], len(sample_names), save_location)
        
        return jsonify({
            'success': True,
            'message': '폴더와 엑셀 파일이 생성되었습니다.',
            'filepath': filepath,
            'folder': os.path.basename(nas_folder_path),
            'filename': filename
        })
        
    except Exception as e:
        return jsonify({'error': f'생성 중 오류가 발생했습니다: {str(e)}'}), 500

@app.route('/generate-matrix', methods=['POST'])
def generate_matrix():
    """시료별 분석항목 매트릭스 기반 엑셀 생성"""
    try:
        data = request.get_json()
        
        request_date = data.get('request_date', '').strip()
        client_name = data.get('client_name', '').strip()
        client_name_detail = data.get('client_name_detail', '').strip()
        client_id = data.get('client_id', '').strip()
        sample_items = data.get('sample_items', {})  # {시료명: [항목들]}
        save_location = data.get('save_location', 'measurer')
        save_to_nas = data.get('save_to_nas', False)
        
        # 유효성 검사
        if not client_name:
            return jsonify({'error': '업체명을 입력해주세요.'}), 400
        if not client_name_detail:
            return jsonify({'error': '업체명상세를 입력해주세요.'}), 400
        if not client_id:
            return jsonify({'error': '의뢰번호를 입력해주세요.'}), 400
        if not sample_items:
            return jsonify({'error': '최소 1개 이상의 시료와 분석항목을 선택해주세요.'}), 400
        
        # 시료명 리스트
        sample_names = list(sample_items.keys())
        sample_count = len(sample_names)
        
        # 모든 항목 수집 (순서 유지하면서 중복 제거)
        all_items_ordered = []
        seen = set()
        for sample_name in sample_names:
            for item in sample_items[sample_name]:
                if item not in seen:
                    all_items_ordered.append(item)
                    seen.add(item)
        
        # ITEMS_DATA의 순서대로 정렬 (체크된 항목만)
        all_items = []
        for item in ITEMS_DATA.keys():
            if item in seen:
                all_items.append(item)
        
        # ITEMS_DATA에 없는 커스텀 항목 추가 (입력 순서대로)
        for item in all_items_ordered:
            if item not in ITEMS_DATA:
                all_items.append(item)
        
        # 디버깅: 항목 개수 출력
        print(f"=== 디버깅 정보 ===")
        print(f"시료 개수: {sample_count}")
        print(f"전체 항목 개수: {len(all_items)}")
        print(f"항목 목록: {all_items}")
        for sample_name, items in sample_items.items():
            print(f"  {sample_name}: {len(items)}개 - {items}")
        print(f"===================")
        
        # 선택된 항목의 상세 정보 수집
        selected_items_detail = {}
        for item in all_items:
            if item in ITEMS_DATA:
                selected_items_detail[item] = ITEMS_DATA[item]
            else:
                # 커스텀 항목
                selected_items_detail[item] = ["-", "-", "-"]
        
        # 날짜 처리 (YYMMDD 형식)
        if request_date:
            try:
                date_obj = datetime.strptime(request_date, '%Y-%m-%d')
                date_str = date_obj.strftime('%y%m%d')
            except:
                date_str = datetime.now().strftime('%y%m%d')
        else:
            date_str = datetime.now().strftime('%y%m%d')
        
        # 파일명/폴더명 생성 (업체명상세 사용)
        if save_location == 'measurer':
            # 측정인: (ENE-XXX) 업체명상세
            base_filename = f'({client_id}) {client_name_detail}'
        else:
            # 미접수: (YYMMDD, ES-DR-YYYY-XXX) 업체명상세
            base_filename = f'({date_str}, {client_id}) {client_name_detail}'
        
        filename = f'{base_filename}.xlsx'
        
        # NAS에 저장할지 결정
        if save_to_nas and nas_helper.check_nas_connection():
            nas_folder_path = nas_helper.get_save_path_with_date(save_location, client_name_detail, client_id, date_str)
            
            try:
                if not os.path.exists(nas_folder_path):
                    os.makedirs(nas_folder_path)
                    
                    # 하위 폴더 생성 (data, 시료사진, COC)
                    subfolders = ['data', '시료사진', 'COC']
                    for subfolder in subfolders:
                        subfolder_path = os.path.join(nas_folder_path, subfolder)
                        os.makedirs(subfolder_path, exist_ok=True)
                
                # 파일명 중복 확인
                filepath = os.path.join(nas_folder_path, filename)
                counter = 1
                while os.path.exists(filepath):
                    filename = f'{base_filename} ({counter}).xlsx'
                    filepath = os.path.join(nas_folder_path, filename)
                    counter += 1
                
            except Exception as e:
                print(f"NAS 저장 실패: {e}")
                temp_dir = tempfile.gettempdir()
                filepath = os.path.join(temp_dir, filename)
        else:
            temp_dir = tempfile.gettempdir()
            filepath = os.path.join(temp_dir, filename)
        
        # 엑셀 생성 - 기존 create_excel 메서드 사용 (엑셀 헤더에는 업체명상세 표시)
        generator = ExcelGenerator()
        generator.create_excel(
            client_name_detail, client_id, all_items, sample_count, 
            filepath, selected_items_detail, sample_names
        )
        
        # 데이터베이스에 저장 (정산표용으로 업체명 사용)
        db.save_request_data(client_id, client_name, all_items, sample_count, save_location)
        
        # CSV 파일 업데이트
        csv_manager.update_settlement_csv(client_id, client_name, all_items, sample_count, save_location)
        csv_manager.update_items_summary_csv(client_id, client_name, all_items, sample_count)
        
        # 파일 전송
        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return jsonify({'error': f'엑셀 생성 중 오류가 발생했습니다: {str(e)}'}), 500

@app.route('/generate', methods=['POST'])
def generate_excel():
    """엑셀 파일 생성"""
    try:
        # 폼 데이터 받기
        client_name = request.form.get('client_name', '').strip()
        client_id = request.form.get('client_id', '').strip()
        sample_count = int(request.form.get('sample_count', 5))
        sample_names = request.form.get('sample_names', '').strip()  # 시료명 (줄바꿈으로 구분)
        selected_items = request.form.getlist('items[]')
        save_location = request.form.get('save_location', 'measurer')
        save_to_nas = request.form.get('save_to_nas', 'false') == 'true'
        
        # 유효성 검사
        if not client_name:
            return jsonify({'error': '기관명을 입력해주세요.'}), 400
        if not client_id:
            return jsonify({'error': '의뢰번호를 입력해주세요.'}), 400
        if not selected_items:
            return jsonify({'error': '최소 1개 이상의 분석항목을 선택해주세요.'}), 400
        
        # 시료명 파싱 (쉼표와 줄바꿈으로만 구분, 공백은 시료명의 일부로 인정)
        sample_names_list = []
        if sample_names:
            # 쉼표로 먼저 분리
            if ',' in sample_names:
                sample_names_list = [name.strip() for name in sample_names.split(',') if name.strip()]
            else:
                # 쉼표가 없으면 줄바꿈으로 분리
                sample_names_list = [name.strip() for name in sample_names.split('\n') if name.strip()]
        
        # 시료명이 없으면 기본 이름 생성
        if not sample_names_list:
            sample_names_list = [f'시료 {i+1}' for i in range(sample_count)]
        else:
            # 시료명 개수와 시료 개수 맞추기
            if len(sample_names_list) < sample_count:
                for i in range(len(sample_names_list), sample_count):
                    sample_names_list.append(f'시료 {i+1}')
            elif len(sample_names_list) > sample_count:
                sample_names_list = sample_names_list[:sample_count]
        
        # 선택된 항목의 상세 정보 수집
        selected_items_detail = {}
        for item in selected_items:
            if item in ITEMS_DATA:
                selected_items_detail[item] = ITEMS_DATA[item]
        
        # 오늘 날짜 (YYMMDD 형식)
        today_str = datetime.now().strftime('%y%m%d')
        
        # 기본 파일명: (YYMMDD, 의뢰번호) 업체명.xlsx
        base_filename = f'({today_str}, {client_id}) {client_name}'
        filename = f'{base_filename}.xlsx'
        
        # NAS에 저장할지 결정
        if save_to_nas and nas_helper.check_nas_connection():
            # NAS 경로에 폴더 생성 및 저장
            nas_folder_path = nas_helper.get_save_path(save_location, client_name, client_id)
            
            try:
                # 폴더가 없으면 생성
                if not os.path.exists(nas_folder_path):
                    os.makedirs(nas_folder_path)
                    
                    # 하위 폴더 생성 (data, 시료사진, COC)
                    subfolders = ['data', '시료사진', 'COC']
                    for subfolder in subfolders:
                        subfolder_path = os.path.join(nas_folder_path, subfolder)
                        os.makedirs(subfolder_path, exist_ok=True)
                
                # 파일명 중복 확인 및 번호 추가
                filepath = os.path.join(nas_folder_path, filename)
                counter = 1
                while os.path.exists(filepath):
                    filename = f'{base_filename} ({counter}).xlsx'
                    filepath = os.path.join(nas_folder_path, filename)
                    counter += 1
                
            except Exception as e:
                # NAS 저장 실패 시 임시 폴더 사용
                print(f"NAS 저장 실패: {e}")
                temp_dir = tempfile.gettempdir()
                filepath = os.path.join(temp_dir, filename)
        else:
            # 임시 폴더에 저장
            temp_dir = tempfile.gettempdir()
            filepath = os.path.join(temp_dir, filename)
        
        # 엑셀 생성 (시료명 리스트 전달)
        generator = ExcelGenerator()
        generator.create_excel(client_name, client_id, selected_items, sample_count, filepath, selected_items_detail, sample_names_list)
        
        # 데이터베이스에 저장
        db.save_request_data(client_id, client_name, selected_items, sample_count, save_location)
        
        # CSV 파일 업데이트
        csv_manager.update_settlement_csv(client_id, client_name, selected_items, sample_count, save_location)
        csv_manager.update_items_summary_csv(client_id, client_name, selected_items, sample_count)
        
        # 파일 전송
        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return jsonify({'error': f'엑셀 생성 중 오류가 발생했습니다: {str(e)}'}), 500

@app.route('/excel-viewer')
def excel_viewer_page():
    """엑셀 파일 조회/수정 페이지"""
    return render_template('excel_viewer.html')

@app.route('/api/excel-files')
def get_excel_files():
    """NAS에서 엑셀 파일 목록 가져오기"""
    location = request.args.get('location', 'measurer')
    search = request.args.get('search', '')
    
    files = excel_editor.get_excel_files(location)
    
    # 검색 필터 적용
    if search:
        search_lower = search.lower()
        files = [f for f in files if search_lower in f['folder'].lower() or search_lower in f['filename'].lower()]
    
    return jsonify(files)

@app.route('/api/excel-data', methods=['POST'])
def get_excel_data():
    """엑셀 파일 데이터 읽기"""
    try:
        data = request.get_json()
        filepath = data.get('filepath')
        
        if not filepath or not os.path.exists(filepath):
            return jsonify({'error': '파일을 찾을 수 없습니다.'}), 404
        
        excel_data = excel_editor.read_excel_data(filepath)
        
        if excel_data is None:
            return jsonify({'error': '파일을 읽을 수 없습니다.'}), 500
        
        return jsonify(excel_data)
        
    except Exception as e:
        return jsonify({'error': f'오류: {str(e)}'}), 500

@app.route('/api/excel-update', methods=['POST'])
def update_excel_data():
    """엑셀 파일 데이터 업데이트 + 정산표 자동 업데이트"""
    try:
        data = request.get_json()
        filepath = data.get('filepath')
        updates = data.get('updates', [])
        
        if not filepath or not os.path.exists(filepath):
            return jsonify({'success': False, 'error': '파일을 찾을 수 없습니다.'}), 404
        
        # 엑셀 파일 읽기
        from openpyxl import load_workbook
        wb = load_workbook(filepath)
        ws = wb['시험결과']
        
        # 업데이트 적용 (실제 행/열 위치 계산 필요)
        # 간단한 구현: 섹션과 행/열 정보로 실제 셀 위치 찾기
        for update in updates:
            section_idx = update.get('section', 0)
            row_idx = update.get('row', 0)
            col_idx = update.get('col', 0)
            value = update.get('value', '')
            
            # 실제 엑셀 행 계산 (6행부터 시작, 섹션별로 헤더 포함)
            # 이 부분은 실제 엑셀 구조에 맞게 조정 필요
            # 임시로 간단한 로직 사용
            actual_row = 9 + (section_idx * 20) + row_idx  # 대략적인 계산
            actual_col = col_idx + 1
            
            ws.cell(actual_row, actual_col).value = value if value != '' else None
        
        # 백업 생성
        backup_path = filepath.replace('.xlsx', f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
        wb.save(backup_path)
        
        # 원본 저장
        wb.save(filepath)
        wb.close()
        
        # 정산표 업데이트
        metadata = excel_editor.get_excel_metadata(filepath)
        if metadata:
            # 저장 위치 판단
            request_number = metadata['request_number']
            if request_number.startswith('ENE-'):
                save_location = 'measurer'
            elif request_number.startswith('ES-DR-'):
                save_location = 'unreceived'
            else:
                save_location = 'measurer'
            
            # 정산표 업데이트
            csv_manager.update_settlement_csv(
                metadata['request_number'],
                metadata['client_name'],
                metadata['items'],
                metadata['sample_count'],
                save_location
            )
            
            # 항목정리 CSV 업데이트
            csv_manager.update_items_summary_csv(
                metadata['request_number'],
                metadata['client_name'],
                metadata['items'],
                metadata['sample_count']
            )
        
        return jsonify({'success': True, 'message': '저장되었습니다. (정산표도 업데이트됨)'})
        
    except Exception as e:
        return jsonify({'success': False, 'error': f'저장 실패: {str(e)}'}), 500

@app.route('/api/excel-move', methods=['POST'])
def move_excel():
    """엑셀 파일 위치 이동 (측정인 <-> 미접수)"""
    try:
        data = request.get_json()
        folder_path = data.get('folder_path')
        target_location = data.get('target_location')
        
        result = excel_editor.move_to_location(folder_path, target_location)
        return jsonify(result)
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/excel-rename', methods=['POST'])
def rename_excel():
    """폴더명 + 파일명 변경"""
    try:
        data = request.get_json()
        folder_path = data.get('folder_path')
        new_folder_name = data.get('new_folder_name')
        new_file_name = data.get('new_file_name')
        
        result = excel_editor.rename_folder_and_file(folder_path, new_folder_name, new_file_name)
        return jsonify(result)
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/analysis-items')
def get_analysis_items():
    """분석항목 목록 반환 (그룹 정보 포함)"""
    all_items = list(ITEMS_DATA.keys())
    specific_start = all_items.index('구리와 그 화합물(Cu)')
    etc_start_key = '용존유기탄소(DOC)'
    etc_start = all_items.index(etc_start_key) if etc_start_key in all_items else len(all_items)
    
    return jsonify({
        'items': all_items,
        'general': all_items[:specific_start],
        'specific': all_items[specific_start:etc_start]
    })

@app.route('/api/excel-items-quick', methods=['POST'])
def get_excel_items_quick():
    """항목관리 모달용 - 현재 항목명과 시료명만 빠르게 반환"""
    try:
        data = request.get_json()
        filepath = data.get('filepath')
        if not filepath or not os.path.exists(filepath):
            return jsonify({'items': [], 'sample_names': []})
        result = excel_editor.get_excel_items_quick(filepath)
        return jsonify(result)
    except Exception as e:
        return jsonify({'items': [], 'sample_names': [], 'error': str(e)})

@app.route('/api/expense-items', methods=['POST'])
def get_expense_items():
    """해당 의뢰번호의 기존 비목(출장비 등) 조회"""
    try:
        data = request.get_json()
        filepath = data.get('filepath')
        if not filepath or not os.path.exists(filepath):
            return jsonify({'expenses': []})
        
        metadata = excel_editor.get_excel_metadata(filepath)
        if not metadata or not metadata['request_number']:
            return jsonify({'expenses': []})
        
        expenses = csv_manager.get_expense_items(metadata['request_number'])
        return jsonify({'expenses': expenses})
    except Exception as e:
        return jsonify({'expenses': [], 'error': str(e)})

@app.route('/api/sync-csv', methods=['POST'])
def sync_csv():
    """기존 엑셀 파일들을 스캔하여 정산표 최신화"""
    try:
        data = request.get_json()
        location = data.get('location', 'measurer')
        
        result = excel_editor.sync_all_files_to_csv(location, csv_manager)
        return jsonify(result)
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/sync-all-csv', methods=['POST'])
def sync_all_csv():
    """모든 위치의 엑셀 파일들을 스캔하여 정산표 최신화"""
    try:
        results = {
            'measurer': excel_editor.sync_all_files_to_csv('measurer', csv_manager),
            'unreceived': excel_editor.sync_all_files_to_csv('unreceived', csv_manager)
        }
        
        total_synced = results['measurer']['synced_count'] + results['unreceived']['synced_count']
        total_files = results['measurer']['total_files'] + results['unreceived']['total_files']
        
        return jsonify({
            'success': True,
            'total_synced': total_synced,
            'total_files': total_files,
            'details': results
        })
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/add-unreceived', methods=['POST'])
def add_unreceived():
    """미접수 의뢰번호를 정산표에 추가"""
    try:
        data = request.get_json()
        request_number = data.get('request_number', '').strip()
        
        if not request_number:
            return jsonify({'success': False, 'error': '의뢰번호를 입력해주세요'}), 400
        
        success = csv_manager.add_unreceived_request(request_number)
        
        if success:
            return jsonify({'success': True, 'message': f'{request_number} 미접수로 추가되었습니다'})
        else:
            return jsonify({'success': False, 'error': '추가 중 오류가 발생했습니다'}), 500
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/add-missing-numbers', methods=['POST'])
def add_missing_numbers():
    """빠진 의뢰번호들을 모두 미접수로 추가"""
    try:
        missing_info = csv_manager.check_missing_numbers()
        missing_numbers = missing_info.get('missing', [])
        
        if not missing_numbers:
            return jsonify({'success': True, 'message': '빠진 번호가 없습니다', 'added_count': 0})
        
        added_count = 0
        for num in missing_numbers:
            if csv_manager.add_unreceived_request(num):
                added_count += 1
        
        return jsonify({
            'success': True,
            'message': f'{added_count}개의 미접수 번호가 추가되었습니다',
            'added_count': added_count,
            'added_numbers': missing_numbers[:added_count]
        })
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/excel-items', methods=['POST'])
def update_excel_items():
    """엑셀 파일의 분석항목 변경 + 정산표 자동 업데이트"""
    try:
        data = request.get_json()
        filepath = data.get('filepath')
        items = data.get('items', [])
        
        # 파일 경로 검증
        if not filepath:
            return jsonify({'success': False, 'error': '파일 경로가 제공되지 않았습니다.'}), 400
        
        if not os.path.exists(filepath):
            return jsonify({'success': False, 'error': f'파일을 찾을 수 없습니다: {filepath}'}), 404
        
        if not filepath.endswith('.xlsx'):
            return jsonify({'success': False, 'error': '엑셀 파일(.xlsx)만 지원됩니다.'}), 400
        
        # 파일이 열려있는지 확인 (Windows)
        try:
            # 파일을 쓰기 모드로 열어보기 (이미 열려있으면 실패)
            with open(filepath, 'r+b') as f:
                pass
        except PermissionError:
            return jsonify({'success': False, 'error': '파일이 다른 프로그램에서 열려있습니다. 파일을 닫고 다시 시도해주세요.'}), 400
        except Exception as e:
            return jsonify({'success': False, 'error': f'파일 접근 오류: {str(e)}'}), 500
        
        # 엑셀 항목 업데이트
        sample_items = data.get('sample_items', None)  # 시료별 항목 {시료명: [항목명, ...]}
        custom_items = data.get('custom_items', {})  # 커스텀 항목 {항목명: 단위}
        expense_items = data.get('expense_items', [])  # 비목 [{name, amount}, ...]
        
        # 커스텀 항목을 ITEMS_DATA에 임시 추가
        items_data = dict(ITEMS_DATA)
        for cname, cunit in custom_items.items():
            if cname not in items_data:
                items_data[cname] = ['-', '-', cunit if cunit != '-' else '-']
        
        result = excel_editor.add_analysis_items(filepath, items, items_data, sample_items=sample_items)
        
        if result.get('success') and result.get('needs_csv_update'):
            # 엑셀에서 메타데이터 추출
            metadata = excel_editor.get_excel_metadata(filepath)
            
            if metadata:
                # 저장 위치 판단 (의뢰번호로)
                request_number = metadata['request_number']
                if request_number.startswith('ENE-'):
                    save_location = 'measurer'
                elif request_number.startswith('ES-DR-'):
                    save_location = 'unreceived'
                else:
                    save_location = 'measurer'
                
                # 정산표 업데이트 (비목 포함)
                csv_manager.update_settlement_csv(
                    metadata['request_number'],
                    metadata['client_name'],
                    metadata['items'],
                    metadata['sample_count'],
                    save_location,
                    expense_items=expense_items
                )
                
                # 항목정리 CSV 업데이트
                csv_manager.update_items_summary_csv(
                    metadata['request_number'],
                    metadata['client_name'],
                    metadata['items'],
                    metadata['sample_count']
                )
                
                result['csv_updated'] = True
        
        return jsonify(result)
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

if __name__ == '__main__':
    # 0.0.0.0으로 설정하면 같은 네트워크의 다른 PC에서 접속 가능
    app.run(host='0.0.0.0', port=5000, debug=True)
