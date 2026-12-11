/**
 * EnglishStudio — Google Apps Script Web App Proxy (Option B)
 *
 * Sentences sheet columns (Row 1 header):
 *   A: id | B: category | C: categoryKo | D: ko | E: en | F: keyVocab | G: note | H: active
 *
 * Passages sheet columns (Row 1 header, optional tab):
 *   A: id | B: title | C: category | D: categoryKo | E: en | F: ko | G: keyVocab | H: question | I: note | J: active
 *
 * keyVocab format: newline-separated "en : ko" lines or JSON array.
 * Optional write protection:
 *   In Apps Script Project Settings -> Script Properties, set API_TOKEN
 *   if you want POST requests to require a matching token.
 */

const SHEET_NAME_PRIMARY = 'Sentences';
const HEADERS = ['id', 'category', 'categoryKo', 'ko', 'en', 'keyVocab', 'note', 'active'];

const SHEET_NAME_PASSAGES = 'Passages';
const PASSAGE_HEADERS = ['id', 'title', 'category', 'categoryKo', 'en', 'ko', 'keyVocab', 'question', 'note', 'active'];

function getTargetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME_PRIMARY) || ss.getSheets()[0];
}

function getPassagesSheet_(createIfMissing) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME_PASSAGES);
  if (!sheet && createIfMissing) {
    sheet = ss.insertSheet(SHEET_NAME_PASSAGES);
    sheet.getRange(1, 1, 1, PASSAGE_HEADERS.length).setValues([PASSAGE_HEADERS]);
  }
  return sheet || null;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseKeyVocab_(raw) {
  if (Array.isArray(raw)) {
    return raw
      .filter(function(item) { return item && item.en; })
      .map(function(item) {
        return { en: String(item.en).trim(), ko: String(item.ko || '').trim() };
      });
  }
  const str = String(raw || '').trim();
  if (!str) return [];

  if (str.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(str);
      if (Array.isArray(parsed)) {
        return parseKeyVocab_(parsed);
      }
    } catch (err) {
      // Fallback to line-based parsing below
    }
  }

  return str
    .split(/\r?\n/)
    .map(function(line) { return line.trim(); })
    .filter(function(line) { return line.length > 0; })
    .map(function(line) {
      const idx = line.indexOf(':');
      if (idx === -1) {
        return { en: line, ko: '' };
      }
      return {
        en: line.slice(0, idx).trim(),
        ko: line.slice(idx + 1).trim()
      };
    });
}

function formatKeyVocab_(arr) {
  const list = parseKeyVocab_(arr);
  return list.map(function(item) {
    return item.ko ? (item.en + ' : ' + item.ko) : item.en;
  }).join('\n');
}

function isRowActive_(val) {
  if (val === false || val === 0) return false;
  const s = String(val === undefined || val === null ? 'TRUE' : val).trim().toUpperCase();
  return s !== 'FALSE' && s !== '0' && s !== 'NO';
}

function getHeaderIndexMap_(sheet, minCols) {
  const minCount = minCols || HEADERS.length;
  const lastCol = Math.max(sheet.getLastColumn(), minCount);
  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  rawHeaders.forEach(function(h, i) {
    const clean = String(h || '').replace(/^\uFEFF/, '').trim();
    if (clean) map[clean] = i;
  });
  return map;
}

function getNextId_(sheet, idxId) {
  const lastRow = sheet.getLastRow();
  let maxId = 0;
  if (lastRow >= 2) {
    const idVals = sheet.getRange(2, idxId + 1, lastRow - 1, 1).getValues();
    idVals.forEach(function(r) {
      const n = Number(r[0]);
      if (!isNaN(n) && n > maxId) maxId = n;
    });
  }
  return maxId + 1;
}

function findRowById_(sheet, idxId, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const idVals = sheet.getRange(2, idxId + 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < idVals.length; i++) {
    if (Number(idVals[i][0]) === targetId) {
      return i + 2;
    }
  }
  return -1;
}

function readSentences_(sheet) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const colMap = getHeaderIndexMap_(sheet, HEADERS.length);
  const lastCol = Math.max(sheet.getLastColumn(), HEADERS.length);
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  const idxId = colMap.id !== undefined ? colMap.id : 0;
  const idxCat = colMap.category !== undefined ? colMap.category : 1;
  const idxCatKo = colMap.categoryKo !== undefined ? colMap.categoryKo : 2;
  const idxKo = colMap.ko !== undefined ? colMap.ko : 3;
  const idxEn = colMap.en !== undefined ? colMap.en : 4;
  const idxVocab = colMap.keyVocab !== undefined ? colMap.keyVocab : 5;
  const idxNote = colMap.note !== undefined ? colMap.note : 6;
  const idxActive = colMap.active !== undefined ? colMap.active : 7;

  const sentences = [];
  values.forEach(function(row, rowOffset) {
    const en = String(row[idxEn] || '').trim();
    const ko = String(row[idxKo] || '').trim();
    if (!en && !ko) return;
    if (!isRowActive_(row[idxActive])) return;

    const rawId = Number(row[idxId]);
    const id = !isNaN(rawId) && rawId > 0 ? rawId : (rowOffset + 1);
    const category = String(row[idxCat] || 'General').trim();
    const categoryKo = String(row[idxCatKo] || category).trim();

    sentences.push({
      id: id,
      category: category,
      categoryKo: categoryKo,
      ko: ko,
      en: en,
      keyVocab: parseKeyVocab_(row[idxVocab]),
      note: String(row[idxNote] || '').trim()
    });
  });
  return sentences;
}

function readPassages_(sheet) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const colMap = getHeaderIndexMap_(sheet, PASSAGE_HEADERS.length);
  const lastCol = Math.max(sheet.getLastColumn(), PASSAGE_HEADERS.length);
  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  const idxId = colMap.id !== undefined ? colMap.id : 0;
  const idxTitle = colMap.title !== undefined ? colMap.title : 1;
  const idxCat = colMap.category !== undefined ? colMap.category : 2;
  const idxCatKo = colMap.categoryKo !== undefined ? colMap.categoryKo : 3;
  const idxEn = colMap.en !== undefined ? colMap.en : 4;
  const idxKo = colMap.ko !== undefined ? colMap.ko : 5;
  const idxVocab = colMap.keyVocab !== undefined ? colMap.keyVocab : 6;
  const idxQuestion = colMap.question !== undefined ? colMap.question : 7;
  const idxNote = colMap.note !== undefined ? colMap.note : 8;
  const idxActive = colMap.active !== undefined ? colMap.active : 9;

  const passages = [];
  values.forEach(function(row, rowOffset) {
    const title = String(row[idxTitle] || '').trim();
    const en = String(row[idxEn] || '').trim();
    const ko = String(row[idxKo] || '').trim();
    if (!title && !en && !ko) return;
    if (!isRowActive_(row[idxActive])) return;

    const rawId = Number(row[idxId]);
    const id = !isNaN(rawId) && rawId > 0 ? rawId : (rowOffset + 1);
    const category = String(row[idxCat] || 'Reading').trim();
    const categoryKo = String(row[idxCatKo] || category).trim();

    passages.push({
      id: id,
      title: title || ('Passage #' + id),
      category: category,
      categoryKo: categoryKo,
      en: en,
      ko: ko,
      keyVocab: parseKeyVocab_(row[idxVocab]),
      question: String(row[idxQuestion] || '').trim(),
      note: String(row[idxNote] || '').trim()
    });
  });
  return passages;
}

function doGet(e) {
  try {
    const sheet = getTargetSheet_();
    const sentences = readSentences_(sheet);
    const passagesSheet = getPassagesSheet_(false);
    const passages = readPassages_(passagesSheet);

    return jsonResponse_({
      ok: true,
      sheetName: sheet.getName(),
      updatedAt: new Date().toISOString(),
      count: sentences.length,
      sentences: sentences,
      passageCount: passages.length,
      passages: passages
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(rawBody);
    const expectedToken = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
    if (expectedToken && String(payload.token || '') !== String(expectedToken)) {
      return jsonResponse_({ ok: false, error: '인증 토큰이 일치하지 않습니다.' });
    }

    const action = String(payload.action || 'add').trim();

    if (action === 'addPassage' || action === 'updatePassage' || action === 'deletePassage') {
      const pSheet = getPassagesSheet_(action === 'addPassage');
      if (!pSheet) {
        return jsonResponse_({ ok: false, error: 'Passages 시트를 찾을 수 없습니다.' });
      }
      const pColMap = getHeaderIndexMap_(pSheet, PASSAGE_HEADERS.length);
      const pIdxId = pColMap.id !== undefined ? pColMap.id : 0;
      const pIdxActive = pColMap.active !== undefined ? pColMap.active : 9;

      if (action === 'addPassage') {
        const p = payload.passage || payload;
        const title = String(p.title || '').trim();
        const en = String(p.en || '').trim();
        const ko = String(p.ko || '').trim();
        const category = String(p.category || 'Reading').trim();
        const categoryKo = String(p.categoryKo || category).trim();
        const keyVocab = parseKeyVocab_(p.keyVocab);
        const question = String(p.question || '').trim();
        const note = String(p.note || '').trim();

        if (!title || !en) {
          return jsonResponse_({ ok: false, error: '지문 제목(title)과 영어 본문(en)은 필수입니다.' });
        }

        const nextPassageId = getNextId_(pSheet, pIdxId);
        pSheet.appendRow([
          nextPassageId,
          title,
          category,
          categoryKo,
          en,
          ko,
          formatKeyVocab_(keyVocab),
          question,
          note,
          true
        ]);

        return jsonResponse_({
          ok: true,
          passage: {
            id: nextPassageId,
            title: title,
            category: category,
            categoryKo: categoryKo,
            en: en,
            ko: ko,
            keyVocab: keyVocab,
            question: question,
            note: note
          }
        });
      }

      const targetPassageId = Number(payload.id || (payload.passage && payload.passage.id));
      if (!targetPassageId) {
        return jsonResponse_({ ok: false, error: '수정/삭제할 지문 id가 필요합니다.' });
      }
      const pMatchRow = findRowById_(pSheet, pIdxId, targetPassageId);
      if (pMatchRow === -1) {
        return jsonResponse_({ ok: false, error: '해당 id의 지문을 찾을 수 없습니다.' });
      }

      if (action === 'deletePassage') {
        pSheet.getRange(pMatchRow, pIdxActive + 1).setValue(false);
        return jsonResponse_({ ok: true, id: targetPassageId });
      }

      const pUp = payload.passage || payload;
      const curPRow = pSheet.getRange(pMatchRow, 1, 1, PASSAGE_HEADERS.length).getValues()[0];
      const updatedPassage = {
        id: targetPassageId,
        title: pUp.title !== undefined ? String(pUp.title).trim() : String(curPRow[1]).trim(),
        category: pUp.category !== undefined ? String(pUp.category).trim() : String(curPRow[2]).trim(),
        categoryKo: pUp.categoryKo !== undefined ? String(pUp.categoryKo).trim() : String(curPRow[3]).trim(),
        en: pUp.en !== undefined ? String(pUp.en).trim() : String(curPRow[4]).trim(),
        ko: pUp.ko !== undefined ? String(pUp.ko).trim() : String(curPRow[5]).trim(),
        keyVocab: pUp.keyVocab !== undefined ? parseKeyVocab_(pUp.keyVocab) : parseKeyVocab_(curPRow[6]),
        question: pUp.question !== undefined ? String(pUp.question).trim() : String(curPRow[7]).trim(),
        note: pUp.note !== undefined ? String(pUp.note).trim() : String(curPRow[8]).trim()
      };

      pSheet.getRange(pMatchRow, 1, 1, PASSAGE_HEADERS.length).setValues([[
        updatedPassage.id,
        updatedPassage.title,
        updatedPassage.category,
        updatedPassage.categoryKo,
        updatedPassage.en,
        updatedPassage.ko,
        formatKeyVocab_(updatedPassage.keyVocab),
        updatedPassage.question,
        updatedPassage.note,
        true
      ]]);

      return jsonResponse_({ ok: true, passage: updatedPassage });
    }

    const sheet = getTargetSheet_();
    const colMap = getHeaderIndexMap_(sheet, HEADERS.length);
    const idxId = colMap.id !== undefined ? colMap.id : 0;
    const idxActive = colMap.active !== undefined ? colMap.active : 7;

    if (action === 'add') {
      const s = payload.sentence || payload;
      const en = String(s.en || '').trim();
      const ko = String(s.ko || '').trim();
      const category = String(s.category || '').trim();
      const categoryKo = String(s.categoryKo || category).trim();
      const keyVocab = parseKeyVocab_(s.keyVocab);
      const note = String(s.note || '').trim();

      if (!en || !ko || !category) {
        return jsonResponse_({ ok: false, error: 'category, ko, en 값은 필수입니다.' });
      }

      const nextId = getNextId_(sheet, idxId);
      sheet.appendRow([
        nextId,
        category,
        categoryKo,
        ko,
        en,
        formatKeyVocab_(keyVocab),
        note,
        true
      ]);

      return jsonResponse_({
        ok: true,
        sentence: {
          id: nextId,
          category: category,
          categoryKo: categoryKo,
          ko: ko,
          en: en,
          keyVocab: keyVocab,
          note: note
        }
      });
    }

    if (action === 'update' || action === 'delete') {
      const targetId = Number(payload.id || (payload.sentence && payload.sentence.id));
      if (!targetId) {
        return jsonResponse_({ ok: false, error: '수정/삭제할 문장 id가 필요합니다.' });
      }
      const matchRow = findRowById_(sheet, idxId, targetId);
      if (matchRow === -1) {
        return jsonResponse_({ ok: false, error: '해당 id의 문장을 찾을 수 없습니다.' });
      }

      if (action === 'delete') {
        sheet.getRange(matchRow, idxActive + 1).setValue(false);
        return jsonResponse_({ ok: true, id: targetId });
      }

      const s = payload.sentence || payload;
      const currentRow = sheet.getRange(matchRow, 1, 1, HEADERS.length).getValues()[0];
      const updated = {
        id: targetId,
        category: s.category !== undefined ? String(s.category).trim() : String(currentRow[1]).trim(),
        categoryKo: s.categoryKo !== undefined ? String(s.categoryKo).trim() : String(currentRow[2]).trim(),
        ko: s.ko !== undefined ? String(s.ko).trim() : String(currentRow[3]).trim(),
        en: s.en !== undefined ? String(s.en).trim() : String(currentRow[4]).trim(),
        keyVocab: s.keyVocab !== undefined ? parseKeyVocab_(s.keyVocab) : parseKeyVocab_(currentRow[5]),
        note: s.note !== undefined ? String(s.note).trim() : String(currentRow[6]).trim()
      };

      sheet.getRange(matchRow, 1, 1, HEADERS.length).setValues([[
        updated.id,
        updated.category,
        updated.categoryKo,
        updated.ko,
        updated.en,
        formatKeyVocab_(updated.keyVocab),
        updated.note,
        true
      ]]);

      return jsonResponse_({ ok: true, sentence: updated });
    }

    return jsonResponse_({ ok: false, error: '지원하지 않는 action입니다: ' + action });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}
