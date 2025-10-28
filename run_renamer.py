#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
이미지 파일 일괄 리네임 도구 실행 스크립트
Python 환경 확인 및 프로그램 실행
"""

import sys
import subprocess
import os
from pathlib import Path

def check_python_version():
    """Python 버전 확인"""
    if sys.version_info < (3, 7):
        print("❌ [오류] Python 3.7 이상이 필요합니다.")
        print(f"현재 버전: {sys.version}")
        return False
    print(f"✅ Python 버전 확인: {sys.version.split()[0]}")
    return True

def check_required_modules():
    """필요한 모듈 확인"""
    required_modules = ['tkinter', 'pathlib', 're', 'uuid']
    missing_modules = []
    
    for module in required_modules:
        try:
            __import__(module)
            print(f"✅ {module} 모듈 확인")
        except ImportError:
            missing_modules.append(module)
            print(f"❌ {module} 모듈 누락")
    
    if missing_modules:
        print(f"\n❌ [오류] 다음 모듈이 누락되었습니다: {', '.join(missing_modules)}")
        return False
    
    return True

def check_main_file():
    """메인 파일 존재 확인"""
    main_file = Path(__file__).parent / "rename_mock_exam_gui.py"
    if not main_file.exists():
        print(f"❌ [오류] 메인 파일을 찾을 수 없습니다: {main_file}")
        return False
    print(f"✅ 메인 파일 확인: {main_file.name}")
    return True

def run_program():
    """프로그램 실행"""
    try:
        print("\n🚀 프로그램을 시작합니다...")
        print("=" * 50)
        
        # 메인 프로그램 실행
        main_file = Path(__file__).parent / "rename_mock_exam_gui.py"
        exec(open(main_file, 'r', encoding='utf-8').read())
        
    except Exception as e:
        print(f"❌ [오류] 프로그램 실행 중 오류가 발생했습니다: {e}")
        return False
    
    return True

def main():
    """메인 함수"""
    print("=" * 50)
    print("    🎨 이미지 파일 일괄 리네임 도구")
    print("=" * 50)
    print()
    
    # 환경 확인
    if not check_python_version():
        input("\n엔터를 눌러 종료...")
        return
    
    if not check_required_modules():
        input("\n엔터를 눌러 종료...")
        return
    
    if not check_main_file():
        input("\n엔터를 눌러 종료...")
        return
    
    print("\n✅ 모든 환경 확인 완료!")
    
    # 프로그램 실행
    if not run_program():
        input("\n엔터를 눌러 종료...")
        return
    
    print("\n✅ 프로그램이 정상적으로 종료되었습니다.")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n👋 사용자에 의해 프로그램이 종료되었습니다.")
    except Exception as e:
        print(f"\n❌ 예상치 못한 오류가 발생했습니다: {e}")
        input("\n엔터를 눌러 종료...")


