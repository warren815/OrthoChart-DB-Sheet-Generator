import { describe, it, expect } from 'vitest';
import { detectHeaderBars, parseDateFromOcr, binarizeWhiteText, HEADER_COLOR } from '../src/dateOcr.js';

// 흰 배경에 헤더 바 색 막대를 그린 가짜 이미지 (2단 레이아웃)
function makeImage(width, height, rects) {
  const data = new Uint8ClampedArray(width * height * 4).fill(255);
  for (const { x0, x1, y0, y1, color = HEADER_COLOR } of rects) {
    for (let y = y0; y < y1; y++) {
      for (let x = x0; x < x1; x++) {
        const i = (y * width + x) * 4;
        data[i] = color.r; data[i + 1] = color.g; data[i + 2] = color.b; data[i + 3] = 255;
      }
    }
  }
  return { width, height, data };
}

describe('detectHeaderBars', () => {
  it('2단 캡처에서 바를 찾아 왼쪽 단 → 오른쪽 단 순서로 정렬한다', () => {
    const img = makeImage(1290, 850, [
      { x0: 17, x1: 549, y0: 683, y1: 699 },   // 왼쪽 단 아래
      { x0: 732, x1: 1264, y0: 379, y1: 395 }, // 오른쪽 단
      { x0: 17, x1: 549, y0: 324, y1: 340 },   // 왼쪽 단 위
    ]);
    const bars = detectHeaderBars(img);
    expect(bars.map(b => [b.x0, b.y0])).toEqual([[17, 324], [17, 683], [732, 379]]);
  });

  it('회색 서명 줄이나 얇은 선은 바로 치지 않는다', () => {
    const img = makeImage(640, 400, [
      { x0: 20, x1: 552, y0: 10, y1: 22, color: { r: 238, g: 238, b: 238 } }, // 서명 줄(회색)
      { x0: 20, x1: 552, y0: 100, y1: 103 },                                   // 얇은 선
      { x0: 20, x1: 552, y0: 200, y1: 216 },                                   // 진짜 헤더 바
    ]);
    const bars = detectHeaderBars(img);
    expect(bars).toHaveLength(1);
    expect(bars[0].y0).toBe(200);
  });
});

describe('parseDateFromOcr', () => {
  it('날짜 형식을 YYYY.MM.DD로 맞춘다', () => {
    expect(parseDateFromOcr('2023.08.17 18세 교정과재진2')).toBe('2023.08.17');
    expect(parseDateFromOcr('2024. 1. 5 19M]')).toBe('2024.01.05');
  });
  it('있을 수 없는 날짜는 null (사람이 직접 입력하도록)', () => {
    expect(parseDateFromOcr('2023.13.10 18M')).toBeNull();
    expect(parseDateFromOcr('2023.00.22')).toBeNull();
    expect(parseDateFromOcr('글자 없음')).toBeNull();
  });
});

describe('binarizeWhiteText', () => {
  it('흰 글자는 검게, 바 배경은 하얗게 바꾼다', () => {
    const img = { data: new Uint8ClampedArray([255, 255, 255, 255, HEADER_COLOR.r, HEADER_COLOR.g, HEADER_COLOR.b, 255]) };
    binarizeWhiteText(img);
    expect(Array.from(img.data)).toEqual([0, 0, 0, 255, 255, 255, 255, 255]);
  });
});
