/**
 * 새싹 반편성 마법사 🌱 - Google Apps Script 백엔드
 * Google 스프레드시트에 바인딩된 스크립트 프로젝트에서 index.html과 함께 배포하세요.
 */

const TEMPLATE_SHEET_NAME = '학생명단';
const INTEGRATED_SHEET_NAME = '전체통합명단';
const KOREAN_CLASS_NAMES = ['가', '나', '다', '라', '마', '바', '사', '아', '자', '차', '카', '타', '파', '하', '거', '너', '더', '러', '머', '버'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('새싹 반편성 마법사 🌱')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🌱 새싹 반편성 마법사')
    .addItem('📝 학생명단 입력 시트 생성', 'setupTemplateSheetFromMenu')
    .addToUi();
}

function setupTemplateSheetFromMenu() {
  const res = setupTemplateSheet();
  SpreadsheetApp.getUi().alert(res.message);
}

/**
 * '학생명단' 템플릿 시트를 생성하거나 초기화합니다.
 */
function setupTemplateSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(TEMPLATE_SHEET_NAME);
    const headers = [
      '이름', '성별', '기존 반', '등수',
      '특수학생', '문제행동', '기초학력', '학교폭력',
      '쌍생아', '전출예정', '절대 분리 학생', '비고'
    ];

    if (!sheet) {
      sheet = ss.insertSheet(TEMPLATE_SHEET_NAME);
    }

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#E0F2FE')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');

      const sampleRows = [
        ['김새싹', '남', 1, 1, 'X', 'X', 'X', 'X', 'X', 'X', '', '예시 데이터 (삭제 후 입력)'],
        ['이파랑', '남', 1, 2, 'X', 'O', 'X', 'X', 'O', 'X', '', ''],
        ['박하늘', '여', 1, 1, 'X', 'X', 'X', 'O', 'X', 'X', '최별빛', '학폭 분리'],
        ['최별빛', '여', 2, 1, 'X', 'X', 'X', 'O', 'X', 'O', '박하늘', '전출예정']
      ];
      sheet.getRange(2, 1, sampleRows.length, headers.length).setValues(sampleRows);
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers.length);
      return { success: true, message: `'${TEMPLATE_SHEET_NAME}' 시트와 예시 양식을 생성했습니다!` };
    }

    return { success: true, message: `'${TEMPLATE_SHEET_NAME}' 시트가 이미 존재합니다.` };
  } catch (err) {
    return { success: false, message: '시트 생성 오류: ' + err.message };
  }
}

function parseBool_(val) {
  if (typeof val === 'boolean') return val;
  if (val === null || val === undefined || val === '') return false;
  const s = String(val).trim().toUpperCase();
  return ['O', 'Y', 'YES', 'TRUE', '1', '○', '●', '해당', '있음'].indexOf(s) !== -1;
}

function pickCol_(rowObj, keys, defaultVal) {
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    if (rowObj[k] !== undefined && rowObj[k] !== null && String(rowObj[k]).trim() !== '') {
      return rowObj[k];
    }
  }
  return defaultVal;
}

function rowToStudent_(rowObj, idPrefix, seq, rankFallback) {
  const name = String(pickCol_(rowObj, ['이름', '성명', '학생명'], '학생' + seq)).trim();
  const rawGender = String(pickCol_(rowObj, ['성별'], '남')).trim();
  const gender = (rawGender.indexOf('여') !== -1 || rawGender.toUpperCase() === 'F') ? '여' : '남';
  const prevClass = parseInt(String(pickCol_(rowObj, ['기존 반', '기존반', '이전 반', '이전반', '구반', '반'], '1')).replace(/[^0-9]/g, ''), 10) || 1;
  const rawRank = pickCol_(rowObj, ['등수', '석차', '기존 석차', '성적'], '');
  const parsedRank = rawRank !== '' ? parseInt(String(rawRank).replace(/[^0-9]/g, ''), 10) : NaN;
  const rank = (!isNaN(parsedRank) && parsedRank > 0) ? parsedRank : rankFallback;
  const sepRaw = String(pickCol_(rowObj, ['절대 분리 학생', '분리대상', '분리 대상', '분리'], '')).trim();

  return {
    id: idPrefix + seq,
    name: name,
    gender: gender,
    prevClass: prevClass,
    rank: rank,
    prevRank: (!isNaN(parsedRank) && parsedRank > 0) ? parsedRank : null,
    special: parseBool_(pickCol_(rowObj, ['특수학생', '특수'], false)),
    behavior: parseBool_(pickCol_(rowObj, ['문제행동', '생활지도'], false)),
    basic: parseBool_(pickCol_(rowObj, ['기초학력', '학습지원'], false)),
    violence: parseBool_(pickCol_(rowObj, ['학교폭력', '학폭', '학교폭력 관련'], false)),
    twin: parseBool_(pickCol_(rowObj, ['쌍생아', '쌍둥이'], false)),
    transfer: parseBool_(pickCol_(rowObj, ['전출예정', '전출'], false)),
    separateFrom: sepRaw ? sepRaw.split(/[,/]/).map(s => s.trim()).filter(Boolean) : [],
    memo: String(pickCol_(rowObj, ['비고', '메모'], '')).trim()
  };
}

function sheetToRowObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (!values || values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  const list = [];
  for (let r = 1; r < values.length; r++) {
    const rowArr = values[r];
    if (rowArr.every(cell => String(cell).trim() === '')) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      if (headers[c]) obj[headers[c]] = rowArr[c];
    }
    list.push(obj);
  }
  return list;
}

/**
 * '학생명단' 시트에서 학생 목록을 불러옵니다.
 */
function loadStudentsFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(TEMPLATE_SHEET_NAME) || ss.getSheets()[0];
    if (!sheet) {
      return { success: false, message: '불러올 시트가 없습니다. 먼저 [시트 양식 생성]을 눌러주세요.' };
    }

    const rowObjects = sheetToRowObjects_(sheet);
    if (rowObjects.length === 0) {
      return { success: false, message: `'${sheet.getName()}' 시트에 학생 데이터가 없습니다.` };
    }

    const students = [];
    for (let i = 0; i < rowObjects.length; i++) {
      if (!pickCol_(rowObjects[i], ['이름', '성명', '학생명'], '')) continue;
      students.push(rowToStudent_(rowObjects[i], 'GS', i + 1, 99));
    }

    return {
      success: true,
      sheetName: sheet.getName(),
      students: students,
      message: `'${sheet.getName()}' 시트에서 ${students.length}명의 학생을 불러왔습니다!`
    };
  } catch (err) {
    return { success: false, message: '시트 읽기 오류: ' + err.message };
  }
}

/**
 * 편성 결과를 구글 스프레드시트(반별 시트 + 전체통합명단)에 저장합니다.
 */
function saveResultToSheet(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mode = payload.mode || 'teacher';
    const classes = payload.classes || [];
    const allRows = [];

    const headers = mode === 'teacher'
      ? ['진급 반', '번호', '이름', '성별', '기존 반', '등수', '특수학생', '문제행동', '기초학력', '학교폭력', '쌍생아', '전출예정', '분리대상', '비고']
      : ['진급 반', '번호', '이름', '성별', '기존 반'];

    classes.forEach(clsInfo => {
      const className = clsInfo.className;
      const sorted = (clsInfo.students || []).slice().sort((a, b) => a.name.localeCompare(b.name, 'ko'));
      const rows = sorted.map((s, idx) => {
        if (mode === 'teacher') {
          return [
            className, idx + 1, s.name, s.gender, s.prevClass,
            s.prevRank || s.rank || '',
            s.special ? 'O' : '',
            s.behavior ? 'O' : '',
            s.basic ? 'O' : '',
            s.violence ? 'O' : '',
            s.twin ? 'O' : '',
            s.transfer ? 'O' : '',
            (s.separateFrom || []).join(', '),
            s.memo || ''
          ];
        }
        return [className, idx + 1, s.name, s.gender, `${s.prevClass}반`];
      });

      writeSheetTable_(ss, className, headers, rows);
      rows.forEach(r => allRows.push(r));
    });

    writeSheetTable_(ss, INTEGRATED_SHEET_NAME, headers, allRows);

    const modeText = mode === 'teacher' ? '교사용 상세본' : '게시용 명단';
    return {
      success: true,
      message: `☁️ ${classes.length}개 반 시트와 '${INTEGRATED_SHEET_NAME}'(${modeText})을 저장했습니다!`
    };
  } catch (err) {
    return { success: false, message: '시트 저장 오류: ' + err.message };
  }
}

function writeSheetTable_(ss, sheetName, headers, rows) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clearContents();
  }
  const data = [headers].concat(rows);
  sheet.getRange(1, 1, data.length, headers.length).setValues(data);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#ECFDF5')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
}

/**
 * 기존에 저장된 반편성 결과('전체통합명단' 또는 반별 시트)를 불러옵니다.
 */
function loadAssignedResultFromSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const integrated = ss.getSheetByName(INTEGRATED_SHEET_NAME);
    const entries = [];
    let sourceLabel = INTEGRATED_SHEET_NAME;

    if (integrated) {
      const objs = sheetToRowObjects_(integrated);
      objs.forEach(obj => {
        if (!pickCol_(obj, ['이름', '성명', '학생명'], '')) return;
        const target = String(pickCol_(obj, ['진급 반', '진급반', '배정반', '배정 반', '편성반', '새반', '신반'], '')).trim();
        if (target) entries.push({ row: obj, targetClass: target });
      });
    }

    if (entries.length === 0) {
      const ignored = {};
      ignored[TEMPLATE_SHEET_NAME] = true;
      ignored[INTEGRATED_SHEET_NAME] = true;
      const usedNames = [];

      sheets.forEach(sh => {
        const name = sh.getName().trim();
        if (ignored[name]) return;
        const objs = sheetToRowObjects_(sh);
        if (objs.length === 0) return;
        let addedFromSheet = false;
        objs.forEach(obj => {
          if (!pickCol_(obj, ['이름', '성명', '학생명'], '')) return;
          const target = String(pickCol_(obj, ['진급 반', '진급반', '배정반', '배정 반', '편성반', '새반', '신반'], name)).trim();
          entries.push({ row: obj, targetClass: target });
          addedFromSheet = true;
        });
        if (addedFromSheet) usedNames.push(name);
      });
      sourceLabel = usedNames.length > 0 ? `${usedNames.length}개 반 시트` : sourceLabel;
    }

    if (entries.length === 0) {
      return { success: false, message: `'${INTEGRATED_SHEET_NAME}' 또는 기존 반편성 시트를 찾을 수 없습니다.` };
    }

    const buckets = {};
    const metaMap = {};
    const bucketOrder = [];

    entries.forEach((item, idx) => {
      const info = classifySheetClassName_(item.targetClass);
      const key = info.canonical;
      if (!buckets[key]) {
        buckets[key] = [];
        metaMap[key] = { kind: info.kind, index: info.index, order: bucketOrder.length };
        bucketOrder.push(key);
      }
      buckets[key].push(rowToStudent_(item.row, 'GSL', idx + 1, 0));
    });

    if (bucketOrder.length < 2) {
      return { success: false, message: '기존 반편성 데이터를 2개 반 이상 인식하지 못했습니다.' };
    }

    const kinds = {};
    bucketOrder.forEach(k => { kinds[metaMap[k].kind] = true; });
    const kindList = Object.keys(kinds);

    let namingStyle = 'korean';
    let customClassNames = null;

    if (kindList.length === 1 && kindList[0] === 'korean') {
      namingStyle = 'korean';
      bucketOrder.sort((a, b) => metaMap[a].index - metaMap[b].index);
    } else if (kindList.length === 1 && kindList[0] === 'number') {
      namingStyle = 'number';
      bucketOrder.sort((a, b) => metaMap[a].index - metaMap[b].index);
    } else {
      bucketOrder.sort((a, b) => {
        if (metaMap[a].index !== -1 && metaMap[b].index !== -1) return metaMap[a].index - metaMap[b].index;
        return metaMap[a].order - metaMap[b].order;
      });
      customClassNames = bucketOrder.slice();
    }

    const classes = bucketOrder.map(k => buckets[k]);
    const totalCount = classes.reduce((sum, c) => sum + c.length, 0);

    return {
      success: true,
      sheetName: sourceLabel,
      namingStyle: namingStyle,
      customClassNames: customClassNames,
      classes: classes,
      message: `☁️ '${sourceLabel}'에서 기존 반편성(${classes.length}개 반, ${totalCount}명)을 불러왔습니다!`
    };
  } catch (err) {
    return { success: false, message: '기존 반편성 불러오기 오류: ' + err.message };
  }
}

function classifySheetClassName_(label) {
  const trimmed = String(label || '').trim();
  const cleanKor = trimmed.replace(/반$/, '');
  const korIdx = KOREAN_CLASS_NAMES.indexOf(cleanKor);
  if (korIdx !== -1) {
    return { kind: 'korean', index: korIdx, canonical: KOREAN_CLASS_NAMES[korIdx] + '반' };
  }
  const numMatch = trimmed.match(/^(\d+)\s*반?$/);
  if (numMatch) {
    const num = parseInt(numMatch[1], 10);
    if (num >= 1 && num <= 30) {
      return { kind: 'number', index: num - 1, canonical: num + '반' };
    }
  }
  return { kind: 'custom', index: -1, canonical: trimmed };
}
