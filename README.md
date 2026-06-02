# 재무보고서 자동생성 웹앱

## 로컬 실행
```bash
pip install -r requirements.txt
python app.py
# http://localhost:5000 접속
```

## Render 배포 방법
1. GitHub에 이 폴더 전체를 push
2. https://render.com 접속 → New Web Service
3. GitHub 저장소 연결
4. 설정:
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `gunicorn app:app --bind 0.0.0.0:$PORT --workers 2 --timeout 120`
5. Deploy 클릭

## 파일 구조
```
webapp/
├── app.py              # Flask 백엔드
├── generate_report.py  # 보고서 생성 엔진
├── templates/
│   └── index.html      # 프론트엔드
├── requirements.txt    # Python 패키지
├── render.yaml         # Render 배포 설정
├── Procfile            # 프로세스 설정
└── README.md
```

## 파일 업로드 규칙
- A업체: 파일명 그대로
- B업체: 파일명 앞에 B_ 붙이기
  - B_기간별손익계산서_월별_YYYYMMDD.xlsx
  - B_재무상태표_과목별_YYYYMMDD.xlsx
