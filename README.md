# Google Flow Excel Batch Helper

Excel 셀에 들어 있는 이미지 생성 프롬프트를 읽고, 이미 열어 둔 Google Flow 웹 UI를 Playwright로 조작해 하나씩 생성한 뒤 다운로드 파일을 지정 폴더로 저장하는 도우미입니다.

Google Flow의 공개 API가 없는 상황을 전제로 만들었습니다. 웹 UI 자동화는 Google의 약관, 로그인 보호, 캡차, UI 변경에 영향을 받을 수 있으니 본인 계정과 허용된 사용량 안에서 사용하세요.

## 설치

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python -m playwright install chromium
Copy-Item config.example.yaml config.yaml
```

## Excel 형식

기본 설정은 Excel의 모든 셀을 위에서 아래, 왼쪽에서 오른쪽 순서로 훑으면서 영어 프롬프트만 읽습니다. `이미지 1`, `본문 이미지 프롬프트`처럼 한글이 들어간 셀은 자동으로 무시합니다.

영어 프롬프트로 인식되는 기준은 한글이 없고, 영어 알파벳과 단어가 충분히 들어 있는 셀입니다. 공유해주신 예시처럼 긴 영어 문장 한 칸이 이미지 하나의 프롬프트가 됩니다.

여러 칸 전체를 왼쪽에서 오른쪽, 위에서 아래 순서로 읽고 싶으면 `config.yaml`에서 아래처럼 바꿉니다.

```yaml
prompts:
  mode: "english_cells"
  all_cells_order: "row"
```

## 최초 로그인

```powershell
.\.venv\Scripts\Activate.ps1
python flow_batch.py --setup
```

브라우저가 열리면 Google Flow에 로그인하고, 이미지 생성 화면까지 들어간 뒤 터미널에서 Enter를 누르세요. 로그인 세션은 `.flow-browser-profile`에 저장됩니다.

## 실행

```powershell
.\.venv\Scripts\Activate.ps1
python flow_batch.py
```

생성된 파일은 기본적으로 `generated-images` 폴더에 저장됩니다. 중간에 멈추면 `.flow-batch-state.json`에 완료된 셀이 기록되므로 다시 실행할 때 이어서 진행합니다.

## GUI 실행

카테고리별로 Excel 파일과 저장 경로를 지정하려면 GUI를 실행하세요.

```powershell
.\.venv\Scripts\Activate.ps1
python flow_gui.py
```

현재 GUI에는 5개 구분이 있습니다.

- 숏츠
- 네이버 블로그
- 애드샌스 블로그
- 유튜브
- 기타

각 구분마다 프롬프트 Excel 파일과 저장 폴더를 따로 지정할 수 있습니다. 5번째 구분 이름이 정해지면 `flow_gui.py`의 `CATEGORIES`에서 `기타`만 바꾸면 됩니다.

`선택 구분 실행`은 콤보박스에서 고른 구분 하나만 실행합니다. `전체 실행`은 Excel 파일이 지정된 구분을 위 목록 순서대로 모두 실행합니다.

`설정 저장`을 누르면 각 구분의 Excel 파일과 저장 경로가 `flow_gui_state.yaml`에 저장되고, 다음에 프로그램을 켤 때 자동으로 다시 불러옵니다. 창을 닫을 때도 현재 설정을 자동 저장합니다.

## Flow 화면 선택자 조정

Flow UI는 자주 바뀔 수 있습니다. 자동으로 입력창이나 버튼을 못 찾으면 `config.yaml`의 `selectors` 값을 직접 채워 주세요.

```yaml
selectors:
  prompt_input: "textarea[placeholder*='무엇을']"
  create_button: null
  download_button: "button:has-text('Download')"
```

현재 공유해주신 Flow 화면처럼 중앙 아래 입력칸에 프롬프트를 넣고 오른쪽 화살표 아이콘을 누르는 구조는 `create_button`을 비워 두면 자동으로 처리합니다. 그래도 시작이 안 되면 브라우저 개발자 도구에서 화살표 버튼의 `aria-label`이나 `data-testid`를 확인해 `create_button`에 넣으면 됩니다.

선택자를 모르면 브라우저에서 `F12`를 눌러 개발자 도구로 입력창/버튼을 찍어 확인하거나, Flow 화면 캡처를 보내주면 거기에 맞춰 제가 설정을 잡아드릴 수 있습니다.
