// =====================================================================================
// 캡처 이미지 → 진료 날짜 (브라우저 안에서만 처리, 외부 전송 없음)
//
// 1) 헤더 바(주황/황토색 막대)를 픽셀 색으로 찾습니다. 서명 타임스탬프 줄(회색)은
//    아예 읽지 않으므로 이전 블록 날짜와 섞일 일이 없습니다.
// 2) 바의 앞부분(날짜·나이 영역)만 잘라 흰 글자만 남기고 흑백 반전, 4배 확대합니다.
// 3) Tesseract.js(영문)로 읽고 YYYY.MM.DD 패턴만 꺼냅니다.
//
// 이미지는 압축하지 않은 원본을 써야 정확합니다. 1200px JPEG로 줄인 사본에서는
// 숫자 하나가 틀리는 경우가 있었습니다.
// =====================================================================================

// EMR 화면 테마가 바뀌면 이 색을 조정하세요.
export const HEADER_COLOR = { r: 196, g: 166, b: 116, tolerance: 28 };

export function isHeaderPixel(r, g, b, color = HEADER_COLOR) {
  const t = color.tolerance;
  return Math.abs(r - color.r) < t && Math.abs(g - color.g) < t && Math.abs(b - color.b) < t + 5;
}

/**
 * 이미지에서 헤더 바 위치를 찾습니다. 읽는 순서(왼쪽 단 위→아래, 그다음 오른쪽 단)로 정렬해 반환합니다.
 * @param {{width:number, height:number, data:Uint8ClampedArray|Uint8Array}} img RGBA 픽셀
 * @returns {{x0:number, x1:number, y0:number, y1:number}[]}
 */
export function detectHeaderBars(img, color = HEADER_COLOR) {
  const { width: W, height: H, data } = img;
  const at = (x, y) => {
    const i = (y * W + x) * 4;
    return isHeaderPixel(data[i], data[i + 1], data[i + 2], color);
  };

  const minRow = Math.max(100, Math.floor(W * 0.1));
  const rowCounts = new Array(H);
  for (let y = 0; y < H; y++) {
    let c = 0;
    for (let x = 0; x < W; x++) if (at(x, y)) c++;
    rowCounts[y] = c;
  }

  const bars = [];
  let y = 0;
  while (y < H) {
    if (rowCounts[y] < minRow) { y++; continue; }
    const y0 = y;
    while (y < H && rowCounts[y] >= minRow) y++;
    const y1 = y;
    if (y1 - y0 < 6) continue; // 얇은 선은 무시

    const mid = Math.floor((y0 + y1) / 2);
    const xs = [];
    for (let x = 0; x < W; x++) if (at(x, mid)) xs.push(x);
    if (xs.length === 0) continue;

    // 한 줄에 단이 둘이면 막대도 둘: 40px 넘게 끊긴 곳에서 나눕니다.
    let start = xs[0], prev = xs[0];
    const runs = [];
    for (const x of xs.slice(1)) {
      if (x - prev > 40) { runs.push([start, prev]); start = x; }
      prev = x;
    }
    runs.push([start, prev]);

    for (const [x0, x1] of runs) {
      if (x1 - x0 >= 150) bars.push({ x0, x1, y0, y1 });
    }
  }

  const colWidth = W * 0.25;
  return bars.sort((a, b) => {
    const ca = Math.floor(a.x0 / colWidth), cb = Math.floor(b.x0 / colWidth);
    return ca !== cb ? ca - cb : a.y0 - b.y0;
  });
}

/**
 * 흰 글자만 검게, 나머지는 하얗게 바꿉니다 (OCR이 읽기 쉬운 검은 글자/흰 바탕).
 */
export function binarizeWhiteText(img, threshold = 215) {
  const d = img.data;
  for (let i = 0; i < d.length; i += 4) {
    const gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    const v = gray > threshold ? 0 : 255;
    d[i] = d[i + 1] = d[i + 2] = v;
    d[i + 3] = 255;
  }
  return img;
}

/**
 * OCR 결과 문자열에서 첫 번째 날짜를 "YYYY.MM.DD"로 꺼냅니다. 말이 안 되는 날짜는 null.
 */
export function parseDateFromOcr(text) {
  const m = String(text || '').match(/(\d{4})\s*[.,]\s*(\d{1,2})\s*[.,]\s*(\d{1,2})/);
  if (!m) return null;
  const year = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
  if (year < 2000 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  return `${m[1]}.${String(month).padStart(2, '0')}.${String(day).padStart(2, '0')}`;
}

// ---------------------------------------------------------------- 브라우저 전용 부분

function assetUrl(path) {
  const base = (import.meta.env && import.meta.env.BASE_URL) || '/';
  return new URL(base.replace(/\/?$/, '/') + path, window.location.href).href;
}

function loadImage(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('이미지를 불러오지 못했습니다.'));
    img.src = src;
  });
}

function cropForOcr(sourceCanvas, bar) {
  const SCALE = 4, PAD = 20;
  const w = Math.max(1, Math.floor((bar.x1 - bar.x0) * 0.4));
  const h = bar.y1 - bar.y0;
  const canvas = document.createElement('canvas');
  canvas.width = w * SCALE + PAD * 2;
  canvas.height = h * SCALE + PAD * 2;
  const ctx = canvas.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(sourceCanvas, bar.x0, bar.y0, w, h, PAD, PAD, w * SCALE, h * SCALE);
  const inner = ctx.getImageData(PAD, PAD, w * SCALE, h * SCALE);
  ctx.putImageData(binarizeWhiteText(inner), PAD, PAD);
  return canvas;
}

/**
 * 업로드 순서대로 이미지들을 읽어 날짜 목록을 반환합니다.
 * @param {string[]} imageSources 원본 이미지 data URL 목록
 * @param {(msg:string)=>void} [onProgress]
 * @returns {Promise<{dates:string[], unreadable:number[]}>} unreadable: 읽지 못해 빈칸으로 둔 위치(0부터)
 */
export async function extractDatesFromImages(imageSources, onProgress = () => {}) {
  const { createWorker } = await import('tesseract.js');
  onProgress('OCR 엔진을 준비하는 중입니다...');
  const worker = await createWorker('eng', 1, {
    workerPath: assetUrl('tesseract/worker.min.js'),
    corePath: assetUrl('tesseract/core'),
    langPath: assetUrl('tesseract/lang'),
  });

  const dates = [];
  const unreadable = [];
  try {
    for (let i = 0; i < imageSources.length; i++) {
      const img = await loadImage(imageSources[i]);
      const canvas = document.createElement('canvas');
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      ctx.drawImage(img, 0, 0);
      const bars = detectHeaderBars(ctx.getImageData(0, 0, canvas.width, canvas.height));

      for (let j = 0; j < bars.length; j++) {
        onProgress(`이미지 ${i + 1}/${imageSources.length}의 날짜 ${j + 1}/${bars.length}을 읽는 중입니다...`);
        const { data } = await worker.recognize(cropForOcr(canvas, bars[j]));
        const date = parseDateFromOcr(data.text);
        if (!date) unreadable.push(dates.length);
        dates.push(date || '');
      }
    }
  } finally {
    await worker.terminate();
  }
  return { dates, unreadable };
}
