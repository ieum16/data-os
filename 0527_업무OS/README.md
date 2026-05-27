# 데이터 인사이트 변환기

엑셀/CSV 매출·성과 데이터를 업로드하면 핵심 인사이트 3개, 선택 가능한 차트, 내부 의사결정자용 보고서 초안을 생성하는 로컬 웹앱입니다.

## 실행

```bash
/Users/kam/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 app.py
```

브라우저에서 `http://127.0.0.1:8000`을 엽니다.

## 지원 기능

- `.csv`, `.xlsx` 업로드
- 기간/수치/분류 컬럼 자동 감지
- 핵심 수치와 인사이트 3개 자동 생성
- 추천 차트 3개 자동 생성
- 선, 막대, 누적 막대, 파이/도넛, 산점도 직접 생성
- 선택한 차트 최대 3개를 `.docx`, `.pdf` 보고서에 포함
- 화면에서 Gemini API 키를 직접 입력해 보고서 문장 생성
- Gemini API 키가 없거나 호출이 실패하면 규칙 기반 보고서로 폴백
- 화면, 차트, DOCX/PDF 보고서에 Pretendard 폰트 사용

## 환경 변수

```bash
export GEMINI_API_KEY="..."
export GEMINI_MODEL="gemini-2.5-flash-lite"
```

환경 변수는 선택 사항입니다. 웹 화면의 “Gemini API 설정”에서 직접 입력해도 됩니다.

## 폰트

Pretendard 폰트는 `assets/fonts`에 포함되어 있습니다. PDF 한글 렌더링을 위해 `Pretendard-Regular.ttf`, `Pretendard-Bold.ttf`를 사용하고, 웹 화면은 같은 폰트의 `woff2` 파일을 사용합니다.

## 테스트

```bash
/Users/kam/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 test_app.py
```

## 참고

현재 환경에 `matplotlib`이 없어 차트 PNG는 `Pillow`로 생성합니다. 나중에 더 정교한 차트 스타일이 필요하면 `matplotlib` 또는 `plotly` 기반 렌더러로 교체하면 됩니다.
