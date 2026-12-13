'use strict';
// 안내 페이지 체험판(dist/guide/demo/)에 실제 프로그램(work/)을 붙여 배포용 폴더를 만든다.
// 사용: node dist/build-demo.js <work 폴더> <출력 폴더>   예) node dist/build-demo.js work _site/demo
// work/의 코드는 고치지 않고 그대로 복사한다. 체험판은 가짜 SpreadsheetApp(mock.js) 위에서 이 코드를 돌린다.
const fs = require('node:fs');
const path = require('node:path');
const [src, out] = process.argv.slice(2);
if (!src || !out) { console.error('사용: node dist/build-demo.js <work 폴더> <출력 폴더>'); process.exit(1); }
const shell = path.join(__dirname, 'guide', 'demo');
fs.mkdirSync(out, { recursive: true });
for (const name of ['index.html', 'style.css', 'mock.js', 'app.js']) fs.copyFileSync(path.join(shell, name), path.join(out, name));
const scripts = ['Core.js', 'Sheets.js', 'Relations.js', 'Adjust.js', 'Import.js'];
for (const name of scripts) fs.copyFileSync(path.join(src, name), path.join(out, name));
const html = fs.readdirSync(src).filter(n => n.endsWith('.html'));
const dialogs = Object.fromEntries(html.map(n => [path.basename(n, '.html'), fs.readFileSync(path.join(src, n), 'utf8')]));
fs.writeFileSync(path.join(out, 'dialogs.js'), 'window.DIALOG_FILES = ' + JSON.stringify(dialogs).replace(/<\/script/gi, '<\\/script') + ';\n');
console.log('체험판 빌드 완료: ' + out + ' (프로그램 ' + scripts.length + '개, 대화상자 ' + html.length + '개)');
