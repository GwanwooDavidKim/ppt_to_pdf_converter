# PPT to PDF Converter

## Overview
Windows 데스크톱 애플리케이션으로, PowerPoint 파일을 PDF로 일괄 변환합니다. tkinter GUI와 COM 자동화를 사용하여 구현되었습니다.

## Project Architecture

### File Structure
- `main.py` - tkinter GUI 애플리케이션 메인 파일
- `converter.py` - PowerPoint COM 자동화 및 PDF 변환 로직
- `utils.py` - 파일 시스템 탐색 유틸리티
- `requirements.txt` - 프로젝트 의존성 (pywin32)

### Key Features
- 재귀적 폴더 스캔으로 모든 PPT/PPTX 파일 탐색
- 이중 패널 레이아웃 (PPT 파일 목록 / PDF 파일 경로)
- 색상 코딩 상태 표시 (초록색: 변환 완료, 검정색: 변환 대기)
- COM 기반 고품질 PDF 변환
- 스마트 중복 방지 (_convert.pdf 존재 시 건너뛰기)
- 스레드 기반 비동기 변환으로 UI 프리징 방지
- 실시간 진행 상황 업데이트

## Platform Requirements
**중요**: 이 애플리케이션은 Windows 전용입니다.

- Windows OS (COM 자동화 필요)
- Microsoft PowerPoint 설치 필수
- Python 3.7+

## Installation (Windows)
```bash
# 의존성 설치
pip install -r requirements.txt

# 애플리케이션 실행
python main.py
```

## Building Executable
```bash
# PyInstaller 설치
pip install pyinstaller

# EXE 파일 빌드
pyinstaller --onefile --windowed main.py
```

## Usage Notes
1. Replit 환경에서는 실행 불가 (Linux 기반, PowerPoint 없음)
2. Windows 로컬 환경에서 실행 필요
3. 변환 전 모든 PowerPoint 파일 종료 필수

## Recent Changes
- 2025-09-30: 초기 프로젝트 구조 및 전체 기능 구현 완료
- 2025-09-30: 에러 처리 개선 - 경로 정규화, 긴 경로 처리, 파일 잠금 감지, 상세 에러 메시지 추가
- 2025-09-30: UI 개선 - 좌우 스크롤 동기화, 제작자 표시 추가
- 2025-09-30: 안정성 개선 - 병렬 처리 제거하고 순차 처리로 변경 (COM 충돌 방지)
