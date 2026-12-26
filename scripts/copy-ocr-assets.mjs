// OCR 엔진 파일(작업자 스크립트, wasm, 영문 학습 데이터)을 public/tesseract/로 복사합니다.
// 이렇게 하면 브라우저가 CDN 없이 이 PC에서 바로 OCR을 돌립니다.
// `npm run dev` / `npm run build` 전에 자동으로 실행됩니다.
import { cpSync, mkdirSync, readdirSync, existsSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const nm = join(root, 'node_modules');
const out = join(root, 'public', 'tesseract');

const need = [
  join(nm, 'tesseract.js', 'dist', 'worker.min.js'),
  join(nm, 'tesseract.js-core'),
  join(nm, '@tesseract.js-data', 'eng', '4.0.0_best_int', 'eng.traineddata.gz'),
];
for (const p of need) {
  if (!existsSync(p)) {
    console.error(`[copy-ocr-assets] ${p} 가 없습니다. 먼저 npm install 을 실행하세요.`);
    process.exit(1);
  }
}

mkdirSync(join(out, 'core'), { recursive: true });
mkdirSync(join(out, 'lang'), { recursive: true });
cpSync(need[0], join(out, 'worker.min.js'));
for (const f of readdirSync(need[1])) {
  if (/^tesseract-core.*\.(js|wasm)$/.test(f)) cpSync(join(need[1], f), join(out, 'core', f));
}
cpSync(need[2], join(out, 'lang', 'eng.traineddata.gz'));
console.log('[copy-ocr-assets] public/tesseract/ 준비 완료');
