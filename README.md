# DocuPilot - 비전공자를 위한 AI 문서 자동화 데스크톱 프로그램

참고자료(PDF, Word, PPT, TXT, CSV)를 자동으로 읽고, 원하는 페르소나 규칙 또는 기존 양식(`.docx`, `.pptx`)에 맞춰 편집 가능한 Word/PowerPoint 문서를 생성해 주는 데스크톱 프로그램입니다.

---

## 주요 기능
1. **원클릭 작업 공간 생성**: 바탕화면에 프로젝트 폴더와 4개의 하위 폴더(`00_페르소나_설정`, `01_참고자료`, `02_작성할_문서`, `03_양식_템플릿`)를 자동 생성·연결합니다.
2. **참고자료 자동 파싱**: PDF(`PyMuPDF`), Word(`.docx` 문단+표), PPT(`.pptx` 슬라이드+표), 텍스트(`.txt`, `.md`, `.csv`) 내용을 자동 추출합니다.
3. **2가지 문서 작성 모드**:
   - **모드 1 (자유 생성)**: 마크다운(`.md`) 페르소나 규칙을 기반으로 새 `.docx` / `.pptx` 문서 생성
   - **모드 2 (양식 채우기)**: 기존 `.docx` / `.pptx` 양식의 `{{항목명}}` 태그를 감지해 기존 서식(폰트·굵기·색상·표 테두리)을 유지한 채 내용 채우기
4. **3가지 AI 실행 방식**:
   - **웹 AI 연동 (기본 추천)**: API 키 없이 평소 쓰는 Gemini / ChatGPT / Claude 웹사이트에 복사·붙여넣기로 무료/구독 계정 활용
   - **로컬 AI (Ollama)**: 오프라인 무료 로컬 LLM(`qwen2.5` 등) 연동
   - **API 키 직접 연결**: Gemini / OpenAI / Claude API 키 직접 연동 (`litellm` 통합 라우터)
5. **설정 자동 저장 (`config.json`)**: 마지막 작업 폴더, 선호 실행 모드, 모델명, API 키(Base64 인코딩)를 자동 저장해 재실행 시 바로 이어서 작업할 수 있습니다.

---

## 개발 환경 실행 방법

```powershell
pip install -r requirements.txt
python main.py
```

---

## 단일 실행 파일(`.exe`) 빌드 방법

아래 원클릭 빌드 스크립트를 실행하면 `customtkinter` 테마 파일과 `litellm` 데이터 파일이 모두 포함된 단일 실행 파일(`dist/DocuPilot.exe`)이 생성됩니다.

```powershell
pip install -r requirements.txt
python build_exe.py
```

빌드가 완료되면 `dist/DocuPilot.exe` 파일만 복사해서 다른 Windows PC에 배포할 수 있습니다.

---

## 비전공자 배포 시 주의사항
- **Windows SmartScreen(PC 보호) 경고**: 코드 서명 인증서가 없는 개인 빌드 `.exe`는 처음 실행 시 *"Windows의 PC 보호"* 팝업이 뜰 수 있습니다. **`추가 정보` → `실행`**을 누르면 정상 실행됩니다.
- **백신 오탐 안내**: PyInstaller `--onefile`로 패키징된 프로그램은 일부 백신에서 오탐(False Positive)으로 차단될 수 있으므로, 사내 배포 시 예외 폴더 등록을 안내해 주세요.
- **최초 실행 시 로딩 시간**: 단일 `.exe` 파일은 실행 시 임시 폴더에 압축을 풀기 때문에 첫 실행에 3~5초 정도 걸릴 수 있습니다.
- **설정 파일 저장 위치**: 사용자 설정(`config.json`)은 OS 앱데이터 폴더(`%APPDATA%\DocuPilot\config.json`)에 자동 저장됩니다.
- **Ollama 사용 시**: `로컬 AI (Ollama)` 모드를 사용하려면 PC에 [Ollama](https://ollama.com)가 설치·실행 중이어야 하며, 예: `ollama pull qwen2.5`로 모델이 미리 다운로드되어 있어야 합니다.
