/**
 * EnglishStudio — Google Apps Script Web App Proxy (Option B)
 *
 * Sheet columns (Row 1 header):
 *   A: id
 *   B: category
 *   C: categoryKo
 *   D: ko
 *   E: en
 *   F: keyVocab  (newline-separated "en : ko" lines or JSON array)
 *   G: note
 *   H: active    (TRUE / FALSE)
 *
 * Optional write protection:
 *   In Apps Script Project Settings -> Script Properties, set API_TOKEN
 *   if you want POST (add/update/delete) requests to require a matching token.
 */

const SHEET_NAME_PRIMARY = 'Sentences';
const HEADERS = ['id', 'category', 'categoryKo', 'ko', 'en', 'keyVocab', 'note', 'active'];

function getTargetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME_PRIMARY) || ss.getSheets()[0];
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

function getHeaderIndexMap_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), HEADERS.length);
  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  rawHeaders.forEach(function(h, i) {
    const clean = String(h || '').replace(/^\uFEFF/, '').trim();
    if (clean) map[clean] = i;
  });
  return map;
}

function doGet(e) {
  try {
    const sheet = getTargetSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return jsonResponse_({
        ok: true,
        sheetName: sheet.getName(),
        updatedAt: new Date().toISOString(),
        count: 0,
        sentences: []
      });
    }

    const colMap = getHeaderIndexMap_(sheet);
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

    return jsonResponse_({
      ok: true,
      sheetName: sheet.getName(),
      updatedAt: new Date().toISOString(),
      count: sentences.length,
      sentences: sentences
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
    const sheet = getTargetSheet_();
    const colMap = getHeaderIndexMap_(sheet);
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

      const lastRow = sheet.getLastRow();
      let maxId = 0;
      if (lastRow >= 2) {
        const idVals = sheet.getRange(2, idxId + 1, lastRow - 1, 1).getValues();
        idVals.forEach(function(r) {
          const n = Number(r[0]);
          if (!isNaN(n) && n > maxId) maxId = n;
        });
      }
      const nextId = maxId + 1;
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
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) {
        return jsonResponse_({ ok: false, error: '문장을 찾을 수 없습니다.' });
      }
      const idVals = sheet.getRange(2, idxId + 1, lastRow - 1, 1).getValues();
      let matchRow = -1;
      for (var i = 0; i < idVals.length; i++) {
        if (Number(idVals[i][0]) === targetId) {
          matchRow = i + 2;
          break;
        }
      }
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
