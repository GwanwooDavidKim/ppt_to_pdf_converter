#!/usr/bin/env python3
"""
PPT to PDF Converter - Information Script

이 스크립트는 Windows 전용 데스크톱 애플리케이션에 대한 정보를 제공합니다.
"""

import sys
import platform

def show_info():
    print("=" * 70)
    print("PPT to PDF Converter - Windows 전용 데스크톱 애플리케이션")
    print("=" * 70)
    print()
    print("⚠️  중요: 이 애플리케이션은 Replit에서 실행할 수 없습니다.")
    print()
    print("이유:")
    print("  • Windows 운영체제 전용 (현재 시스템: {})".format(platform.system()))
    print("  • Microsoft PowerPoint 설치 필수")
    print("  • pywin32 (Windows COM 자동화) 라이브러리 필요")
    print()
    print("=" * 70)
    print("Windows PC에서 실행하는 방법:")
    print("=" * 70)
    print()
    print("1. 모든 파일을 Windows PC로 다운로드")
    print()
    print("2. 의존성 설치:")
    print("   pip install pywin32")
    print()
    print("3. 애플리케이션 실행:")
    print("   python main.py")
    print()
    print("4. 또는 EXE 파일 생성:")
    print("   pip install pyinstaller")
    print("   pyinstaller --onefile --windowed main.py")
    print()
    print("=" * 70)
    print("파일 구조:")
    print("=" * 70)
    print()
    print("  • main.py      - GUI 메인 애플리케이션")
    print("  • converter.py - PowerPoint COM 자동화 및 PDF 변환")
    print("  • utils.py     - 파일 시스템 탐색 유틸리티")
    print()
    print("=" * 70)
    print()

if __name__ == "__main__":
    show_info()
    sys.exit(0)
