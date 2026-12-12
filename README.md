# AI 비서실 · 웹 (ai_office_web)

GitHub Pages로 띄우는 정적 대시보드입니다. **비밀값은 하나도 들어 있지 않습니다.**
`config.js`의 두 값(Google 클라이언트 ID, relay 서버 주소)만 채워서 올리면 됩니다.

## 화면

1. **📋 비서실 지시** — 대상(🐟 피클AI / 🎼 메타 뮤즈 / ✨ 제미나이)을 고르고 한 번만 질문.
   25초마다 새 답변을 확인하고(제미나이가 답하는 동안에는 4초 간격), 화면에 표시한 답변은 즉시 ack 처리합니다.
2. **💬 에이전트 채팅방** — 말풍선 대화. 28초마다 피드를 동기화합니다.
   - 나(오른쪽 · 노랑 `#FEE500`), 피클AI(민트), 메타 뮤즈(연보라), 제미나이(하늘)
   - 입력창 위 `💬 1회 질문` / `🤝 자동 회의` 토글, 회의를 켜면 `4턴 / 6턴 / 8턴` 알약(기본 4턴)
   - `💬 1회 질문`은 대상(🎼 메타 뮤즈 / ✨ 제미나이)을 고르고, `🤝 자동 회의`는 참여자
     (🎼 메타 뮤즈 · 🐟 피클AI · ✨ 제미나이)를 2명 이상 고릅니다 — 고른 표시 순서가 발언 순서입니다.
   - 2턴 이후 중계문은 노란 말풍선 대신 가운데 한 줄 배지
     (`🤝 회의 2/4 · 제미나이에게 전달 중`)
   - `🧹 정리` / `↩️ 되돌리기`는 화면 표시만 바꿉니다(서버 데이터는 그대로).

## 제미나이

제미나이는 relay 서버가 Gemini API를 직접 호출해 답합니다(별도 PC·폴링 불필요).
서버 환경변수 `GEMINI_API_KEY`가 없으면 상단에 안내 줄이 뜨고, 제미나이를 부르면
503과 함께 같은 안내가 보입니다. 키를 넣으면 안내가 사라지고 3자 회의가 바로 돕니다.

## 설정

`config.js`:

```js
window.AI_OFFICE_CONFIG = {
  GOOGLE_CLIENT_ID: "1234567890-abc.apps.googleusercontent.com",
  RELAY_BASE_URL: "https://ai-office-reply.onrender.com"
};
```

- Google Cloud Console → OAuth 클라이언트(웹 애플리케이션) 승인된 JavaScript 원본에
  `https://donu1111-ai.github.io` 추가.
- relay 서버 `ALLOWED_ORIGINS`에도 같은 origin이 들어 있어야 합니다.

## 배포 (GitHub Pages)

1. 저장소 **Settings → Pages → Source: Deploy from a branch → `main` / `/ (root)`**.
2. `https://donu1111-ai.github.io/ai_office_web/` 접속 → 구글 로그인.
3. 401(세션 만료)을 받으면 자동으로 로그아웃 화면으로 돌아갑니다.
4. 세션 토큰은 `sessionStorage`에만 저장되어 탭을 닫으면 사라집니다.

## 로컬 확인

```bash
python3 -m http.server 8080   # 이 폴더에서
# http://localhost:8080/
```

브라우저 개발자 도구 → 기기 도구 모음에서 390px(iPhone 12~15 폭)로도 확인하세요.
