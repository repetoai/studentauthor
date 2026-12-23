// 버셀이 배포할 때 실행합니다. src 폴더를 dist로 복사하고, 링크 미리보기에 필요한 사이트 주소를 넣습니다.
const fs = require('fs');
const host = process.env.SITE_URL || process.env.VERCEL_PROJECT_PRODUCTION_URL || process.env.VERCEL_URL || '';
const url = host ? 'https://' + host.replace(/^https?:\/\//, '').replace(/\/+$/, '') : '';
fs.rmSync('dist', {recursive: true, force: true});
fs.cpSync('src', 'dist', {recursive: true});
const page = 'dist/index.html';
fs.writeFileSync(page, fs.readFileSync(page, 'utf8').replaceAll('__SITE_URL__', url));
console.log('사이트 주소:', url || '(없음: 미리보기 이미지가 상대 주소로 들어갑니다)');
