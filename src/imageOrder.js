// 업로드한 캡처를 파일 이름의 숫자 순서대로 정렬합니다 ("2.png"가 "10.png"보다 앞).
// 파일 선택 창이 돌려주는 순서와 이미지 읽기가 끝나는 순서는 매번 달라질 수 있어서,
// 날짜가 오름차순으로 나오려면 이름 기준으로 다시 정렬해야 합니다.
const collator = new Intl.Collator('ko', { numeric: true, sensitivity: 'base' });

export function compareFileNames(a, b) {
  return collator.compare(a, b);
}

export function sortByFileName(items) {
  return items.slice().sort((x, y) => compareFileNames(x.name, y.name));
}
