// =====================================================================================
// EMR 차트 텍스트 → DB sheet 블록 (규칙 기반, 외부 전송 없음)
//
// EMR에서 복사한 텍스트는 "■ 주관적 소견", "■ 치료 및 경과", "■ 진단명" 같은 섹션 헤더가
// 정해진 형태로 들어 있으므로, AI 없이도 방문 단위로 나누고 S)/O)/Tx)/N) 형식으로 바꿀 수 있습니다.
//
// 블록 경계 규칙 (기존 AI 프롬프트와 같은 기준):
//  - "■ 진단명"은 모든 방문 블록에 정확히 한 번 나옵니다.
//  - 진단명 뒤의 "■ 진료계획", "■ 기타"는 같은 블록에 속합니다.
//  - 진단명이 나온 뒤에 다시 진료 내용 섹션(주관적/객관적 소견, 치료 및 경과)이 나오면
//    거기서부터 다음 블록입니다.
// =====================================================================================

const SECTION_KINDS = {
  '주관적소견': 'S',
  '객관적소견': 'O',
  '치료및경과': 'Tx',
  '진단명': 'DX',
  '진료계획': 'PLAN',
  '기타': 'MISC',
};

// 치료 및 경과 안의 Record taking 세부 항목 (A-record taking 줄은 남깁니다)
const RECORD_ITEM_RE = /^(intra-?\s?oral|extra-?\s?oral|cephalometry|ceph\b|panorama|pano\b|cbct|periapical|impression|photo|model|(digital\s+)?scan)/i;

function sectionKind(headerLine) {
  const name = headerLine.replace(/^\s*■\s*/, '').replace(/\s+/g, '');
  return SECTION_KINDS[name] || 'OTHER';
}

function isHeader(line) {
  return /^\s*■/.test(line);
}

function cleanLines(lines) {
  return lines.map(l => l.replace(/\s+$/, '')).filter(l => l.trim() !== '').map(l => l.trim());
}

function withLabel(label, lines) {
  if (lines.length === 0) return [];
  return [`${label} ${lines[0]}`, ...lines.slice(1)];
}

function filterRecordTaking(lines) {
  const out = [];
  let inRecord = false;
  for (const line of lines) {
    if (/^record\s+taking$/i.test(line)) { inRecord = true; continue; }
    if (inRecord) {
      if (/a-?record/i.test(line)) { out.push(line); continue; }
      if (RECORD_ITEM_RE.test(line)) continue;
      inRecord = false;
    }
    out.push(line);
  }
  return out;
}

function formatPlan(lines) {
  return lines.map((line, i) => {
    if (/^nn\)\s*/i.test(line)) return line.replace(/^nn\)\s*/i, 'NN) ');
    if (/^n\)\s*/i.test(line)) return line.replace(/^n\)\s*/i, 'N) ');
    // 번호 없는 계획은 첫 줄에만 N)을 붙이고, 이어지는 줄은 그대로 둡니다.
    return i === 0 ? `N) ${line}` : line;
  });
}

function formatMisc(lines) {
  // 예진자/주치의 등 행정 정보 제거 ("* 예진자 : R1.xxx" 다음 줄의 "R1.xxx"도 포함)
  return lines.filter(l => !/예진자|주치의/.test(l) && !/^R\d+\.\S+$/.test(l));
}

function formatSection(kind, rawLines) {
  const lines = cleanLines(rawLines);
  switch (kind) {
    case 'S': return withLabel('S)', lines);
    case 'O': return withLabel('O)', lines);
    case 'Tx': return withLabel('Tx)', filterRecordTaking(lines));
    case 'DX': return []; // 진단명 반복 제거
    case 'PLAN': return formatPlan(lines);
    case 'MISC': return formatMisc(lines);
    default: return lines;
  }
}

/**
 * 차트 텍스트를 방문 블록 배열로 바꿉니다.
 * @param {string} text EMR에서 복사한 차트 텍스트
 * @returns {string[]} 블록마다 줄바꿈(\n)으로 이어진 DB sheet 형식 문자열
 */
export function parseChartText(text) {
  const lines = String(text || '').replace(/\r\n?/g, '\n').split('\n');

  const blocks = [];
  let current = null; // { sections: [{kind, lines}], diagnosisSeen }
  let section = null;

  const startBlock = () => {
    current = { sections: [], diagnosisSeen: false };
    blocks.push(current);
  };

  for (const line of lines) {
    if (isHeader(line)) {
      const kind = sectionKind(line);
      const isContent = kind === 'S' || kind === 'O' || kind === 'Tx' || kind === 'OTHER';
      if (!current || (isContent && current.diagnosisSeen)) startBlock();
      if (kind === 'DX') current.diagnosisSeen = true;
      section = { kind, lines: [] };
      current.sections.push(section);
      continue;
    }
    if (!section) {
      if (line.trim() === '') continue;
      startBlock();
      section = { kind: 'OTHER', lines: [] };
      current.sections.push(section);
    }
    section.lines.push(line);
  }

  return blocks
    .map(b => b.sections.flatMap(s => formatSection(s.kind, s.lines)).join('\n'))
    .filter(b => b.trim() !== '');
}

/** 블록 안의 {치식:...} 태그 목록 */
export function toothTags(text) {
  return (String(text || '').match(/\{치식:[^}]*\}/g) || []).map(t => t.replace(/\s+/g, ''));
}

/**
 * AI가 줄인 블록이 원래 블록의 치식 태그를 하나도 빠뜨리거나 바꾸지 않았는지 확인합니다.
 */
export function sameToothTags(original, shortened) {
  const a = toothTags(original).sort();
  const b = toothTags(shortened).sort();
  return a.length === b.length && a.every((t, i) => t === b[i]);
}
