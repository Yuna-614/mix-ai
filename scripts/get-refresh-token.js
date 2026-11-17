// Google Ads API refresh token 발급 스크립트 (데스크톱 앱 OAuth 클라이언트용)
// 사용법: node scripts/get-refresh-token.js   (Node 18+)
// .env 의 GOOGLE_ADS_CLIENT_ID / GOOGLE_ADS_CLIENT_SECRET 을 읽습니다.

const fs = require("fs");
const http = require("http");
const path = require("path");

const envPath = path.join(__dirname, "..", ".env");
if (!fs.existsSync(envPath)) {
  console.error(".env 파일이 없습니다. .env.example 을 복사해 값을 채우세요.");
  process.exit(1);
}
const env = Object.fromEntries(
  fs
    .readFileSync(envPath, "utf8")
    .split(/\r?\n/)
    .filter((l) => l.trim() && !l.trim().startsWith("#") && l.includes("="))
    .map((l) => {
      const i = l.indexOf("=");
      return [l.slice(0, i).trim(), l.slice(i + 1).trim()];
    })
);

const clientId = env.GOOGLE_ADS_CLIENT_ID;
const clientSecret = env.GOOGLE_ADS_CLIENT_SECRET;
if (!clientId || !clientSecret) {
  console.error(".env 에 GOOGLE_ADS_CLIENT_ID 와 GOOGLE_ADS_CLIENT_SECRET 을 채워주세요.");
  process.exit(1);
}

const PORT = 8080;
const redirectUri = `http://127.0.0.1:${PORT}`;
const scope = "https://www.googleapis.com/auth/adwords";

const authUrl =
  "https://accounts.google.com/o/oauth2/v2/auth?" +
  new URLSearchParams({
    client_id: clientId,
    redirect_uri: redirectUri,
    response_type: "code",
    scope,
    access_type: "offline",
    prompt: "consent",
  });

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, redirectUri);
  const code = url.searchParams.get("code");
  if (!code) {
    res.end("code 가 없습니다.");
    return;
  }
  try {
    const r = await fetch("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        code,
        client_id: clientId,
        client_secret: clientSecret,
        redirect_uri: redirectUri,
        grant_type: "authorization_code",
      }),
    });
    const data = await r.json();
    if (!data.refresh_token) throw new Error(JSON.stringify(data));
    res.end("완료! 터미널을 확인하고 이 창은 닫아도 됩니다.");
    console.log("\n아래 값을 .env 의 GOOGLE_ADS_REFRESH_TOKEN= 뒤에 붙여넣으세요:\n");
    console.log(data.refresh_token + "\n");
  } catch (e) {
    res.end("토큰 발급 실패. 터미널을 확인하세요.");
    console.error("토큰 발급 실패:", e.message);
  }
  server.close();
});

server.listen(PORT, "127.0.0.1", () => {
  console.log("아래 주소를 브라우저에서 열어 구글 애즈 계정으로 로그인하세요:\n");
  console.log(authUrl + "\n");
});
