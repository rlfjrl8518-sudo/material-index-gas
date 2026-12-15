// ====================================================
// 소재 검수 - InspectionCompare.gs
// 문자열 정규화/비교/판정 — AI가 아니라 GAS 함수로 처리한다
// ====================================================

// --------------------------------------------------
// 호환 문자 치환 — 로마 숫자(Ⅰ,Ⅱ...)·원문자(①,②...)는 의미상 ASCII/숫자와 동일하게
// 봐야 하는데, Apps Script V8 런타임의 normalize('NFKC')는 이런 호환 분해를 안정적으로
// 처리하지 못해(엔진 ICU 제약, Node/브라우저와 다르게 동작) 그대로 남는 경우가 있다.
// 그래서 런타임 normalize에 기대지 않고 직접 치환 테이블로 보정한다.
// (예: "보장플랜Ⅱ" vs "보장플랜II"가 서로 다른 문자로 남아 불일치 오판정되던 문제)
// --------------------------------------------------
const COMPAT_CHAR_MAP = {
  'Ⅰ': 'I', 'Ⅱ': 'II', 'Ⅲ': 'III', 'Ⅳ': 'IV', 'Ⅴ': 'V', 'Ⅵ': 'VI',
  'Ⅶ': 'VII', 'Ⅷ': 'VIII', 'Ⅸ': 'IX', 'Ⅹ': 'X', 'Ⅺ': 'XI', 'Ⅻ': 'XII',
  'ⅰ': 'i', 'ⅱ': 'ii', 'ⅲ': 'iii', 'ⅳ': 'iv', 'ⅴ': 'v', 'ⅵ': 'vi',
  'ⅶ': 'vii', 'ⅷ': 'viii', 'ⅸ': 'ix', 'ⅹ': 'x', 'ⅺ': 'xi', 'ⅻ': 'xii',
  '①': '1', '②': '2', '③': '3', '④': '4', '⑤': '5', '⑥': '6', '⑦': '7',
  '⑧': '8', '⑨': '9', '⑩': '10', '⑪': '11', '⑫': '12', '⑬': '13', '⑭': '14',
  '⑮': '15', '⑯': '16', '⑰': '17', '⑱': '18', '⑲': '19', '⑳': '20'
};
const COMPAT_CHAR_RE = new RegExp('[' + Object.keys(COMPAT_CHAR_MAP).join('') + ']', 'g');

function normalizeCompatChars(s) {
  return s.replace(COMPAT_CHAR_RE, function (ch) { return COMPAT_CHAR_MAP[ch] || ch; });
}

// --------------------------------------------------
// 정규화
// 심의필(isReviewNumber=true)은 숫자·하이픈이 중요하므로
// specialCharStrict 설정과 무관하게 특수문자를 제거하지 않는다
// --------------------------------------------------
function normalizeText(text, options, isReviewNumber) {
  let s = String(text || '');
  s = s.normalize('NFKC');
  s = normalizeCompatChars(s);

  if (options.ignoreLineBreak) s = s.replace(/[\r\n]+/g, ' ');

  if (options.spacingStrict) {
    s = s.replace(/\s+/g, ' ').trim();
  } else {
    s = s.replace(/\s+/g, '');
  }

  if (!options.caseSensitive) s = s.toLowerCase();

  if (!isReviewNumber && !options.specialCharStrict) {
    s = s.replace(/[!"#$%&'()*+,\-./:;<=>?@\[\]^_`{|}~·•""'']/g, '');
  }

  return s;
}

// --------------------------------------------------
// 글자 단위 차이 — 공통 접두/접미를 잘라내고 가운데 다른 부분만 보여준다
// 예: "확인필-제2026-123456호" vs "확인필-제2026-123465호"
//     → "123456 → 123465"
// --------------------------------------------------
function diffText(base, recognized) {
  const a = String(base || '');
  const b = String(recognized || '');
  if (a === b) return '';

  const maxOverlap = Math.min(a.length, b.length);
  let i = 0;
  while (i < maxOverlap && a[i] === b[i]) i++;

  let j = 0;
  while (j < (maxOverlap - i) && a[a.length - 1 - j] === b[b.length - 1 - j]) j++;

  const aMid = a.slice(i, a.length - j);
  const bMid = b.slice(i, b.length - j);

  if (aMid && bMid) return aMid + ' → ' + bMid;
  if (!aMid && bMid) return '(추가됨) ' + bMid;
  if (aMid && !bMid) return '(누락됨) ' + aMid;
  return '기준: ' + a + ' / 인식값: ' + b;
}

// --------------------------------------------------
// 필드 1개 판정 (상품명 / 심의필 / 기타문구1 / 기타문구2 공통)
// use=false면 검사 자체를 안 하므로 null 반환
// --------------------------------------------------
function judgeField(baseValue, useFlag, recognizedObj, options, isReviewNumber) {
  if (!useFlag) return null;

  if (!recognizedObj || recognizedObj.error) {
    const why = (recognizedObj && recognizedObj.message) || 'API 응답 실패';
    return { result: '확인 필요', recognizedText: '', diff: '[' + why + ']', reason: why };
  }

  const text = (recognizedObj.text || '').trim();
  // reads: 같은 이미지를 독립적으로 판독한 결과들(InspectionVision.gs _mergeVisionReads).
  // 모델의 자체 confidence는 틀린 답에도 0.9대라 쓰지 않고, 판독 간 합의와 '?'(판독 불가 글자)로 거른다.
  const reads = Array.isArray(recognizedObj.reads) && recognizedObj.reads.length ? recognizedObj.reads : [text];

  if (reads.every(function (r) { return !r; })) {
    return { result: '불일치', recognizedText: '', diff: diffText(baseValue, ''), reason: '문구 없음' };
  }

  if (reads.some(function (r) { return /[?？]/.test(r); })) {
    return { result: '확인 필요', recognizedText: text, diff: diffText(baseValue, text), reason: '판독 불가 글자 포함' };
  }

  const normReads = reads.map(function (r) { return normalizeText(r, options, isReviewNumber); });
  if (normReads.some(function (r) { return r !== normReads[0]; })) {
    return { result: '확인 필요', recognizedText: reads.join(' / '), diff: '[2회 판독 결과 상이]', reason: '판독 결과 상이' };
  }

  const normBase = normalizeText(baseValue, options, isReviewNumber);
  const normRec = normalizeText(text, options, isReviewNumber);

  if (normBase === normRec) {
    return { result: '일치', recognizedText: text, diff: '' };
  }
  return { result: '불일치', recognizedText: text, diff: diffText(_diffView(baseValue), _diffView(text)) };
}

// 차이 표시용 — 판정에서 무시하는 공백·호환 문자(Ⅱ↔II) 차이까지 diff에 섞이면 진짜 차이가 묻힌다
// (2026-12-15: 기준값에서 '보험'이 빠진 건데 diff는 '경증간편건강Ⅱ → 경증 간편건강보험 II'로 나왔다).
function _diffView(s) {
  return normalizeCompatChars(String(s || '').normalize('NFKC')).replace(/\s+/g, '');
}

// --------------------------------------------------
// 너무 작은 글자 — 실측(2026-12-15, 소형 배너 11장)에서 글자 높이 10px 미만은 3.5/3.7/3.8-flash·3.1-pro 모두
// 숫자를 지어냈고(194733→104733, 기간도 엉뚱하게), 두 판독이 같은 오독을 내기도 해 이중 판독으로도 못 거른다.
// 그런 글자의 '불일치'는 확정하지 않고 '확인 필요'로 돌려 사람이 원본을 보게 한다. '일치'는 우연히 기준값과
// 똑같이 오독될 리 없으므로 그대로 둔다. box: [ymin,xmin,ymax,xmax](0~1000), size: {w,h} 픽셀.
// --------------------------------------------------
const MIN_TEXT_PX = 10;

function downgradeTinyText(res, box, size) {
  if (!res || res.result !== '불일치' || !size || !size.h) return res;
  const px = box ? (box[2] - box[0]) / 1000 * size.h : null;
  // 문구를 아예 못 찾았으면(박스 없음) 이미지가 작을 때만 — 작은 배너는 글자가 있어도 못 찾는다
  if (px === null ? Math.min(size.w, size.h) >= 300 : px >= MIN_TEXT_PX) return res;
  const why = (px === null ? '작은 이미지(' + size.w + 'x' + size.h + ')에서 문구를 못 찾음' : '글자 높이 약 ' + Math.round(px) + 'px') +
    ' — AI 판독 신뢰 불가, 원본 육안 확인';
  return { result: '확인 필요', recognizedText: res.recognizedText, diff: '[' + why + '] ' + (res.diff || ''), reason: why };
}

// --------------------------------------------------
// 로고 판정 — 존재 여부 + 기준 로고와의 유사 여부만 확인 (MVP)
// --------------------------------------------------
function judgeLogo(logoCriteria, recognizedLogo) {
  if (!logoCriteria || !logoCriteria.use) return null;

  if (!recognizedLogo || recognizedLogo.error) {
    return { result: '확인 필요', detail: 'API 응답 실패' };
  }
  const detail = recognizedLogo.description || '';
  // detected는 판독 간 결과가 다르면 null로 들어온다(_mergeVisionReads) → 확인 필요
  if (recognizedLogo.detected === true) return { result: '일치', detail: detail };
  if (recognizedLogo.detected === false) return { result: '불일치', detail: detail || '로고가 확인되지 않음' };
  return { result: '확인 필요', detail: detail };
}

// --------------------------------------------------
// 폰트 판정 — 보조 항목. 최종 결과 계산에서는 항상 제외한다
// --------------------------------------------------
function judgeFont(fontCriteria, recognizedFont) {
  if (!fontCriteria || !fontCriteria.use) return null;

  if (!recognizedFont || recognizedFont.error) {
    return { result: '확인 필요', detail: 'API 응답 실패' };
  }
  const detail = recognizedFont.description || '';
  if (recognizedFont.matched === true) return { result: '일치 가능성 높음', detail: detail };
  if (recognizedFont.matched === false) return { result: '불일치 가능성 있음', detail: detail };
  return { result: '확인 필요', detail: detail };
}

// --------------------------------------------------
// 최종 결과 — 폰트는 참고 항목이라 제외하고 계산한다 (호출부에서 결과 배열에 폰트를 넣지 않는다)
// --------------------------------------------------
function computeFinalResult(fieldResults) {
  const active = fieldResults.filter(function (r) { return r !== null && r !== undefined; });
  if (active.some(function (r) { return r.result === '불일치'; })) return '불일치';
  if (active.some(function (r) { return r.result === '확인 필요'; })) return '확인 필요';
  return '정상';
}

// --------------------------------------------------
// 수정 요청 문구 — 실제로 발견된 불일치 항목만 포함한다
// items: [{ label, base, recognizedText }]
// --------------------------------------------------
function buildRevisionMessage(fileName, mismatchItems) {
  if (!mismatchItems || mismatchItems.length === 0) return '';

  const lines = [fileName + ' 소재 수정 요청드립니다.', ''];
  mismatchItems.forEach(function (item, idx) {
    lines.push((idx + 1) + '. ' + item.label + '이(가) 입력한 기준값과 다르게 적용되어 있습니다.');
    lines.push('- 기준: ' + item.base);
    lines.push('- 이미지 인식값: ' + (item.recognizedText || '(인식되지 않음)'));
    lines.push('');
  });
  lines.push('확인 후 수정 부탁드립니다.');
  return lines.join('\n');
}
