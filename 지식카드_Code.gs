/**
 * 지식카드 — 위키백과 API + Gemini API 실습
 *
 * 1단계: A열 검색어 → 한국어 위키백과 요약(B열)과 출처 링크(C열)  ※ 키 필요 없음
 * 2단계: B열 요약 → Gemini가 만든 선생님용 쉬운 설명(D열)        ※ Gemini API 키 필요
 *
 * 시트 이름: 지식카드
 * 1행 제목: A 검색어 | B 위키백과 요약 | C 출처 링크 | D 쉬운 설명 | E 처리 날짜
 */

// ===== 설정 =====
const SHEET_NAME = '지식카드';
// 무료 API 키로 쓸 수 있는 모델. 유료 키라면 'gemini-3.8-flash' 등으로 바꿔도 됩니다.
const MODEL = 'gemini-3.5-flash-lite';
const WAIT_MS = 1000; // 행마다 쉬는 시간(1초)
const COL = { WORD: 1, SUMMARY: 2, LINK: 3, EASY: 4, DATE: 5 };

// ===== 메뉴 =====
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('지식카드')
    .addItem('① 위키백과 요약 채우기', 'fillWikiSummaries')
    .addItem('② 쉬운 설명 만들기', 'fillEasyExplanations')
    .addSeparator()
    .addItem('시트 처음 만들기', 'setupSheet')
    .addToUi();
}

// 시트와 제목 줄을 만들어 줍니다. (이미 있으면 제목 줄만 확인)
function setupSheet() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  sheet.getRange(1, 1, 1, 5)
    .setValues([['검색어', '위키백과 요약', '출처 링크', '쉬운 설명', '처리 날짜']])
    .setFontWeight('bold')
    .setBackground('#EEF0FC');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(COL.SUMMARY, 360);
  sheet.setColumnWidth(COL.EASY, 360);
  sheet.getRange('B:B').setWrap(true);
  sheet.getRange('D:D').setWrap(true);
  if (sheet.getLastRow() < 2) {
    sheet.getRange(2, 1, 3, 1).setValues([['메타인지'], ['형성평가'], ['거꾸로 교실']]);
  }
  toast_('지식카드 시트를 준비했어요. A열에 검색어를 적어 보세요.');
}

// =====================================================
// 1단계 · 위키백과 요약 (키 필요 없음)
// =====================================================

function fillWikiSummaries() {
  const sheet = getSheet_();
  if (!sheet) return;
  const rows = sheet.getLastRow();
  if (rows < 2) { toast_('A열 2행부터 검색어를 적어 주세요.'); return; }

  const data = sheet.getRange(2, 1, rows - 1, 5).getValues();
  let done = 0, fail = 0;

  data.forEach((row, i) => {
    const word = String(row[COL.WORD - 1]).trim();
    const summary = String(row[COL.SUMMARY - 1]).trim();
    if (!word || summary) return; // 검색어가 없거나 이미 채운 행은 건너뜀

    const r = i + 2;
    const result = getWikiSummary_(word);
    sheet.getRange(r, COL.SUMMARY).setValue(result.text);
    sheet.getRange(r, COL.LINK).setValue(result.link);
    sheet.getRange(r, COL.DATE).setValue(new Date());
    result.ok ? done++ : fail++;
    SpreadsheetApp.flush();
    Utilities.sleep(WAIT_MS);
  });

  toast_(`위키백과 요약: ${done}개 채움, ${fail}개 실패`);
}

/**
 * 검색어 하나의 위키백과 요약을 가져옵니다.
 * 돌려주는 값: { ok: 성공 여부, text: B열에 넣을 글, link: C열에 넣을 주소 }
 */
function getWikiSummary_(word) {
  const title = encodeURIComponent(word.replace(/\s+/g, '_'));
  const url = 'https://ko.wikipedia.org/api/rest_v1/page/summary/' + title;

  try {
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true, // 오류가 나도 멈추지 않고 응답을 받아 봄
      headers: {
        // 위키백과는 누가 부르는지 알려 달라고 요청합니다.
        'Api-User-Agent': 'AX-Practice/1.0 (Apps Script class practice)'
      }
    });
    const code = res.getResponseCode();
    const body = res.getContentText();

    if (code === 404) return { ok: false, text: '위키백과에 없음', link: '' };
    if (code !== 200) {
      console.log(`[위키백과 오류] ${word} / 코드 ${code} / ${body.slice(0, 200)}`);
      return { ok: false, text: '오류', link: '' };
    }

    const json = JSON.parse(body);
    if (json.type === 'disambiguation') {
      return { ok: false, text: '뜻이 여러 개예요. 더 구체적으로 적어 주세요', link: pageUrl_(json) };
    }
    return { ok: true, text: json.extract || '(요약 없음)', link: pageUrl_(json) };

  } catch (e) {
    console.log(`[위키백과 오류] ${word} / ${e}`);
    return { ok: false, text: '오류', link: '' };
  }
}

function pageUrl_(json) {
  return (json.content_urls && json.content_urls.desktop && json.content_urls.desktop.page) || '';
}

// =====================================================
// 2단계 · Gemini로 쉬운 설명 (API 키 필요)
// =====================================================

function fillEasyExplanations() {
  const key = getGeminiKey_();
  if (!key) return;
  const sheet = getSheet_();
  if (!sheet) return;
  const rows = sheet.getLastRow();
  if (rows < 2) { toast_('먼저 ① 위키백과 요약 채우기를 눌러 주세요.'); return; }

  const data = sheet.getRange(2, 1, rows - 1, 5).getValues();
  let done = 0, fail = 0;

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const word = String(row[COL.WORD - 1]).trim();
    const summary = String(row[COL.SUMMARY - 1]).trim();
    const easy = String(row[COL.EASY - 1]).trim();
    if (!word || !summary || easy || !isRealSummary_(summary)) continue;

    const r = i + 2;
    const result = askGemini_(key, buildPrompt_(word, summary));

    if (result.limit) { // 한도 초과면 여기서 멈춤
      toast_(`잠시 후 다시 눌러 주세요. (한도 초과) ${done}개는 채웠어요.`);
      return;
    }
    sheet.getRange(r, COL.EASY).setValue(result.text);
    sheet.getRange(r, COL.DATE).setValue(new Date());
    result.ok ? done++ : fail++;
    SpreadsheetApp.flush();
    Utilities.sleep(WAIT_MS);
  }

  toast_(`쉬운 설명: ${done}개 채움, ${fail}개 실패`);
}

// 위키백과 단계에서 실패한 행에는 Gemini를 부르지 않습니다.
function isRealSummary_(text) {
  return !['위키백과에 없음', '오류', '(요약 없음)'].includes(text) && !text.startsWith('뜻이 여러 개예요');
}

function buildPrompt_(word, summary) {
  return [
    '너는 교사 연수 자료를 쓰는 교육연구사야.',
    `아래 [요약]만 근거로 삼아 "${word}"을(를) 학교 선생님이 바로 이해하도록 3문장으로 설명해 줘.`,
    '요약에 없는 내용은 덧붙이지 마. 어려운 한자어는 쉬운 말로 풀어 써.',
    '설명만 쓰고 머리말이나 인사는 쓰지 마.',
    '',
    '[요약]',
    summary
  ].join('\n');
}

/**
 * Gemini에 글을 보내고 답을 받습니다.
 * 돌려주는 값: { ok, text, limit(한도 초과 여부) }
 */
function askGemini_(key, prompt) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${MODEL}:generateContent`;
  try {
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const body = res.getContentText();

    if (code === 429) return { ok: false, text: '', limit: true };
    if (code !== 200) {
      console.log(`[Gemini 오류] 코드 ${code} / ${body.slice(0, 300)}`);
      return { ok: false, text: '오류', limit: false };
    }

    const json = JSON.parse(body);
    const parts = (json.candidates && json.candidates[0] &&
                   json.candidates[0].content && json.candidates[0].content.parts) || [];
    const text = parts.filter(p => p.text && !p.thought).map(p => p.text).join('').trim();
    return { ok: !!text, text: text || '오류', limit: false };

  } catch (e) {
    console.log(`[Gemini 오류] ${e}`);
    return { ok: false, text: '오류', limit: false };
  }
}

function getGeminiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) {
    SpreadsheetApp.getUi().alert('프로젝트 설정 → 스크립트 속성에 GEMINI_API_KEY를 넣어 주세요.');
    return null;
  }
  return key;
}

// =====================================================
// 시험용 함수 (편집기에서 골라 ▶ 실행, 결과는 실행 로그에)
// =====================================================

function testWiki() {
  const r = getWikiSummary_('메타인지');
  console.log(r);
}

function testGemini() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) { console.log('스크립트 속성에 GEMINI_API_KEY가 없어요.'); return; }
  const r = askGemini_(key, '형성평가가 무엇인지 한 문장으로 설명해 줘.');
  console.log(r);
}

// ===== 공통 =====
function getSheet_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert(`'${SHEET_NAME}' 시트가 없어요. 메뉴 → 시트 처음 만들기를 눌러 주세요.`);
  }
  return sheet;
}

function toast_(msg) {
  SpreadsheetApp.getActive().toast(msg, '지식카드', 6);
}
