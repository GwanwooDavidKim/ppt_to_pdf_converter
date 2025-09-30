## 코딩 베스트 프랙티스: PPT to PDF Converter
## 1. 코드 스타일
* **PEP 8 준수**: Python의 공식 스타일 가이드인 ~[PEP 8](https://www.python.org/dev/peps/pep-0008/)~을 철저히 따른다. linter(예: flake8)를 사용하여 일관성을 유지한다.
* **네이밍 규칙**:
* 함수 및 변수명: snake_case (예: convert_to_pdf)
* 클래스명: PascalCase (예: AppController)
* 상수: ALL_CAPS (예: WINDOW_WIDTH)
## 2. 프로젝트 구조
* **관심사 분리 (Separation of Concerns)**: UI 코드와 비즈니스 로직(파일 탐색, 변환 등)을 분리한다.
* main.py: 애플리케이션 시작점 및 GUI 클래스 정의
* converter.py: PowerPoint COM 객체를 다루고 실제 변환을 수행하는 클래스/함수 모듈
* utils.py: 파일 시스템 탐색 등 보조 기능을 담당하는 함수 모듈
## 3. 에러 핸들링
* **try-except 블록 사용**: 파일 I/O, COM 객체 상호작용 등 실패 가능성이 있는 모든 코드 블록은 try-except로 감싸 예상치 못한 종료를 방지한다.
* **구체적인 예외 처리**: except Exception: 과 같은 포괄적인 예외 처리 대신, FileNotFoundError, com_error 등 특정 예외를 명시하여 처리한다.
* **사용자에게 오류 알림**: 에러 발생 시, tkinter.messagebox를 사용하여 사용자에게 어떤 문제가 발생했는지 명확히 알린다.
## 4. GUI 프로그래밍
* **UI 프리징 방지**: 파일 탐색이나 PDF 변환과 같이 시간이 오래 걸릴 수 있는 작업은 메인 GUI 스레드를 차단하지 않도록 **별도의 스레드(threading 모듈)**에서 실행한다.
* **스레드 간 통신**: 작업 스레드에서 GUI를 업데이트해야 할 경우, queue 모듈이나 스레드에 안전한(thread-safe) 메커니즘을 사용하여 메인 스레드로 데이터를 전달한다.
## 5. 주석 및 문서화
* **Docstrings**: 모든 모듈, 클래스, 함수 최상단에는 목적, 인자(Args), 반환값(Returns)을 설명하는 Docstring을 작성한다. (예: Google 스타일 또는 reST 스타일)
* **인라인 주석**: 복잡하거나 직관적이지 않은 코드 라인에는 #을 사용하여 간결한 설명을 덧붙인다.
## 6. 의존성 관리
* requirements.txt 파일을 생성하여 pywin32와 같은 외부 라이브러리 의존성을 명시적으로 관리한다.