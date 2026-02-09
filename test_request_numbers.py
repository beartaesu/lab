# -*- coding: utf-8 -*-
"""
의뢰번호 생성 테스트 스크립트
"""
from nas_helper import NASHelper
from datetime import datetime

def test_request_numbers():
    helper = NASHelper()
    
    print("=" * 60)
    print("의뢰번호 생성 테스트")
    print("=" * 60)
    
    # 측정인 (measurer) 테스트
    print("\n[측정인 위치]")
    measurer_number = helper.get_next_request_number('measurer')
    print(f"생성된 의뢰번호: {measurer_number}")
    print(f"예상 형식: ENE-YYMMDD-XXX")
    print(f"오늘 날짜: {datetime.now().strftime('%y%m%d')}")
    
    # 미접수 (unreceived) 테스트
    print("\n[미접수 위치]")
    unreceived_number = helper.get_next_request_number('unreceived')
    print(f"생성된 의뢰번호: {unreceived_number}")
    print(f"예상 형식: ES-DR-YYYY-XXX")
    print(f"올해: {datetime.now().year}")
    
    # 검증
    print("\n" + "=" * 60)
    print("검증 결과")
    print("=" * 60)
    
    # 측정인 검증
    if measurer_number.startswith('ENE-'):
        print("✅ 측정인: ENE prefix 정상")
    else:
        print("❌ 측정인: ENE prefix 오류")
    
    # 미접수 검증
    if unreceived_number.startswith('ES-DR-'):
        print("✅ 미접수: ES-DR prefix 정상")
    else:
        print("❌ 미접수: ES-DR prefix 오류")
    
    # NAS 연결 상태
    print(f"\nNAS 연결 상태: {'✅ 연결됨' if helper.check_nas_connection() else '❌ 연결 안됨'}")
    
    # 저장 위치 옵션
    print("\n저장 위치 옵션:")
    for option in helper.get_location_options():
        status = '✅' if option['connected'] else '❌'
        print(f"  {status} {option['name']} ({option['key']})")

if __name__ == '__main__':
    test_request_numbers()
