import { describe, it, expect } from 'vitest';
import { parseChartText, sameToothTags, toothTags } from '../src/textRules.js';

// 실제 환자 정보가 아닌, EMR 형식만 흉내 낸 예시 텍스트입니다.
const SAMPLE = `
■ 주관적 소견
#16 불편감 있어요.

장치 관리 방법 문의함.
■ 치료 및 경과
{치식:~|~} ck -> 고무줄 착용 확인.

oral hygiene instruction
■ 진단명
Malocclusion, unspecified <00-000(가)>
■ 주관적 소견
특이사항 없어요.
■ 치료 및 경과
Fee) 진단검사 15D
Record taking
A-record taking (Initial)
Intra-oral  Extra oral
Cephalometry PA  Cephalometry lateral  Panorama
CBCT
Periapical x-ray
Impression
진단 준비
■ 진단명
Malocclusion, unspecified <00-000(가)>
■ 기타
* 예진자 : R1.홍길동
■ 치료 및 경과
{치식:||5|5} bonding, 014 NT
■ 진단명
Malocclusion, unspecified <00-000(가)>
■ 진료계획
n) {치식:4|4|4|4} ext 상담 예정
nn) wire 교체
■ 기타
* 예진자 : R2.김철수
R1.홍길동
■ 치료 및 경과
Arch wire (upper)
■ 진단명
Malocclusion, unspecified <00-000(가)>
■ 진료계획
상악 정중선 확인
`;

describe('parseChartText', () => {
  const blocks = parseChartText(SAMPLE);

  it('"■ 진단명" 기준으로 방문을 나눈다 (진료계획·기타는 같은 방문)', () => {
    expect(blocks).toHaveLength(4);
  });

  it('섹션을 S)/Tx) 라벨로 바꾸고 빈 줄을 없앤다', () => {
    expect(blocks[0]).toBe([
      'S) #16 불편감 있어요.',
      '장치 관리 방법 문의함.',
      'Tx) {치식:~|~} ck -> 고무줄 착용 확인.',
      'oral hygiene instruction',
    ].join('\n'));
  });

  it('진단명과 예진자 줄을 지우고 Record taking 항목은 A-record만 남긴다', () => {
    expect(blocks[1]).toBe([
      'S) 특이사항 없어요.',
      'Tx) Fee) 진단검사 15D',
      'A-record taking (Initial)',
      '진단 준비',
    ].join('\n'));
    expect(blocks.join('\n')).not.toMatch(/Malocclusion|예진자|홍길동|김철수/);
  });

  it('진료계획의 n)/nn)를 N)/NN)로 바꾸고 당일 방문에 둔다', () => {
    expect(blocks[2]).toBe([
      'Tx) {치식:||5|5} bonding, 014 NT',
      'N) {치식:4|4|4|4} ext 상담 예정',
      'NN) wire 교체',
    ].join('\n'));
  });

  it('번호 없는 진료계획에는 N)을 붙인다', () => {
    expect(blocks[3]).toBe('Tx) Arch wire (upper)\nN) 상악 정중선 확인');
  });

  it('치식 태그를 원문 그대로 유지한다', () => {
    expect(toothTags(blocks.join('\n'))).toEqual(toothTags(SAMPLE));
  });

  it('섹션 헤더가 없으면 빈 배열', () => {
    expect(parseChartText('')).toEqual([]);
  });
});

describe('sameToothTags', () => {
  it('순서와 공백 차이는 같게 본다', () => {
    expect(sameToothTags('a {치식:4|4} b {치식:7|||}', '{치식:7|||} x {치식: 4|4}')).toBe(true);
  });
  it('빠지거나 바뀌면 다르다', () => {
    expect(sameToothTags('{치식:4|4} {치식:7|||}', '{치식:4|4}')).toBe(false);
    expect(sameToothTags('{치식:4|4}', '{치식:4|5}')).toBe(false);
  });
});
