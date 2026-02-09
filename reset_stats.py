# -*- coding: utf-8 -*-
"""
통계 데이터 초기화 스크립트
"""
import sqlite3
import os

def reset_all_stats():
    """모든 통계 데이터 삭제"""
    db_path = 'analysis_data.db'
    
    if not os.path.exists(db_path):
        print("❌ 데이터베이스 파일이 없습니다.")
        return
    
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    print("=" * 60)
    print("통계 데이터 초기화")
    print("=" * 60)
    
    # 1. 테이블 목록 확인
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
    tables = [row[0] for row in cursor.fetchall()]
    print(f"\n📊 데이터베이스 테이블: {', '.join(tables)}")
    
    # 2. 각 테이블의 데이터 개수 확인
    print("\n현재 데이터:")
    for table in tables:
        cursor.execute(f"SELECT COUNT(*) FROM {table}")
        count = cursor.fetchone()[0]
        print(f"  - {table}: {count}개")
    
    # 3. 통계 관련 테이블 삭제
    print("\n🗑️  통계 데이터 삭제 중...")
    
    # monthly_stats 테이블 데이터 삭제
    cursor.execute("DELETE FROM monthly_stats")
    deleted_monthly = cursor.rowcount
    print(f"  ✅ monthly_stats: {deleted_monthly}개 삭제")
    
    # requests 테이블 데이터 삭제
    cursor.execute("DELETE FROM requests")
    deleted_requests = cursor.rowcount
    print(f"  ✅ requests: {deleted_requests}개 삭제")
    
    # analysis_items 테이블 데이터 삭제
    cursor.execute("DELETE FROM analysis_items")
    deleted_items = cursor.rowcount
    print(f"  ✅ analysis_items: {deleted_items}개 삭제")
    
    # 4. 변경사항 저장
    conn.commit()
    
    # 5. 삭제 후 확인
    print("\n삭제 후 데이터:")
    for table in tables:
        cursor.execute(f"SELECT COUNT(*) FROM {table}")
        count = cursor.fetchone()[0]
        print(f"  - {table}: {count}개")
    
    conn.close()
    
    print("\n" + "=" * 60)
    print("✅ 통계 데이터 초기화 완료!")
    print("=" * 60)
    print("\n💡 업체 프리셋(client_presets)은 유지됩니다.")
    print("   프리셋도 삭제하려면 코드를 수정하세요.")

def show_stats_info():
    """통계 저장 방식 설명"""
    print("\n" + "=" * 60)
    print("📊 통계 저장 방식 설명")
    print("=" * 60)
    
    print("""
1. SQLite 데이터베이스 (analysis_data.db)
   
   📁 테이블 구조:
   
   ① requests (의뢰 기본 정보)
      - request_number: 의뢰번호
      - client_name: 기관명
      - sample_count: 시료 개수
      - save_location: 저장 위치
      - created_date: 생성 날짜
      - created_time: 생성 시간
   
   ② analysis_items (분석항목 상세)
      - request_id: 의뢰 ID (외래키)
      - item_name: 항목명
      - is_basic_item: 기본항목 여부
   
   ③ monthly_stats (월별 기본항목 통계)
      - year: 년도
      - month: 월
      - item_name: 항목명 (pH, SS, BOD, T-N, T-P, TOC)
      - total_count: 누계 (시료 개수 합계)
   
   ④ client_presets (업체 프리셋)
      - client_name: 업체명
      - default_sample_count: 기본 시료 개수
      - default_save_location: 기본 저장 위치
      - use_count: 사용 횟수
   
   ⑤ client_default_items (업체별 기본 항목)
      - client_id: 업체 ID
      - item_name: 항목명

2. CSV 파일
   
   ① 정산표.csv
      - 각 의뢰의 요약 정보
      - 날짜, 의뢰번호, 기관명, 시료수, 항목수 등
   
   ② 항목정리.csv
      - 각 항목별 상세 정보
      - 의뢰번호, 기관명, 항목명, 시료수 등
      - 한 의뢰당 여러 행 (항목 개수만큼)

3. 통계 계산 방식
   
   - 엑셀 생성 시 자동으로 데이터 저장
   - 기본항목(pH, SS, BOD, T-N, T-P, TOC)만 통계에 포함
   - 시료 개수만큼 누계 증가
   - 같은 의뢰번호 재생성 시 기존 데이터 차감 후 새로 추가
   
   예시:
   - 태영건설, 시료 5개, pH/SS/BOD 선택
   - pH: +5, SS: +5, BOD: +5 증가
   - 재생성 시 기존 값 차감 후 새 값 추가

4. 통계 조회
   
   - 메인 페이지: 올해 누계 (yearly_stats)
   - /stats 페이지: 월별, 연도별, 전체 통계
   - CSV 뷰어: CSV 파일 기반 통계
""")

if __name__ == '__main__':
    show_stats_info()
    
    print("\n" + "=" * 60)
    response = input("정말로 모든 통계 데이터를 삭제하시겠습니까? (yes/no): ")
    
    if response.lower() == 'yes':
        reset_all_stats()
    else:
        print("\n❌ 취소되었습니다.")
