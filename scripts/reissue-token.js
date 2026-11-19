// playddmt1 refresh token 재발급 (데스크톱 OAuth 클라이언트, 로컬 루프백)
// 사용: GOOGLE_CLIENT_SECRET=... NODE_OPTIONS=--use-system-ca node scripts/reissue-token.js
// 토큰을 받으면 Vercel production env 교체 + 재배포까지 수행
const http = require('http');
const { exec } = require('child_process');

const id = process.env.GOOGLE_CLIENT_ID || '115683159664-nlruobmbo7o2c0383b4m5q6i4dgkk80f.apps.googleusercontent.com';
const secret = process.env.GOOGLE_CLIENT_SECRET;
if (!id || !secret) { console.error('GOOGLE_CLIENT_ID / GOOGLE_CLIENT_SECRET 필요'); process.exit(1); }
const SCOPES = ['drive', 'spreadsheets', 'cloud-platform'].map(s => 'https://www.googleapis.com/auth/' + s).join(' ');

const server = http.createServer(async (req, res) => {
  const code = new URL(req.url, 'http://x').searchParams.get('code');
  if (!code) return res.end();
  const r = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    body: new URLSearchParams({ code, client_id: id, client_secret: secret, redirect_uri: redirect, grant_type: 'authorization_code' })
  }).then(r => r.json());
  res.end(r.refresh_token ? 'OK - 터미널 확인' : 'FAIL: ' + JSON.stringify(r));
  server.close();
  if (!r.refresh_token) return console.error(r);
  // Vercel production env 교체 + 재배포 (토큰은 화면에 출력하지 않음)
  const { execSync } = require('child_process');
  const sh = (cmd, input) => execSync(cmd, { input, stdio: [input ? 'pipe' : 'ignore', 'inherit', 'inherit'] });
  sh('vercel env add GOOGLE_REFRESH_TOKEN production --sensitive --force', r.refresh_token);
  sh('vercel env add GOOGLE_CLIENT_SECRET production --sensitive --force', secret); // 새 secret을 쓴 경우 대비
  sh('vercel deploy --prod --yes');
  console.log('\n완료: 토큰 교체 + 재배포');
});
let redirect;
server.listen(0, '127.0.0.1', () => {
  redirect = 'http://127.0.0.1:' + server.address().port;
  const url = 'https://accounts.google.com/o/oauth2/v2/auth?' + new URLSearchParams({
    client_id: id, redirect_uri: redirect, response_type: 'code', scope: SCOPES,
    access_type: 'offline', prompt: 'consent', login_hint: 'playddmt1@gmail.com'
  });
  console.log('브라우저에서 playddmt1@gmail.com으로 로그인:\n' + url);
  exec(`start chrome "${url}"`); // Edge(기본 브라우저) 말고 크롬
});
