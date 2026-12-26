import { describe, it, expect } from 'vitest';
import { sortByFileName } from '../src/imageOrder.js';

describe('sortByFileName', () => {
  it('파일 이름의 숫자 순서대로 정렬한다 (10.png가 2.png 뒤)', () => {
    // 이미지 읽기가 끝난 순서처럼 뒤섞인 입력
    const names = ['11.png', '0.png', '2.png', '4.png', '7.png', '3.png', '5.png', '6.png', '9.png', '12.png', '8.png', '10.png', '1.png'];
    const sorted = sortByFileName(names.map(name => ({ name }))).map(i => i.name);
    expect(sorted).toEqual(['0.png', '1.png', '2.png', '3.png', '4.png', '5.png', '6.png', '7.png', '8.png', '9.png', '10.png', '11.png', '12.png']);
  });

  it('캡처 프로그램 기본 이름도 숫자 순서로 정렬한다', () => {
    const sorted = sortByFileName([{ name: '캡처(10).png' }, { name: '캡처(2).png' }, { name: '캡처.png' }]).map(i => i.name);
    expect(sorted).toEqual(['캡처.png', '캡처(2).png', '캡처(10).png']);
  });
});
