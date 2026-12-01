/**
 * =====================================================================
 *  Jadlet — Google Apps Script + 스프레드시트 백엔드
 * =====================================================================
 *  데이터는 전부 선생님 드라이브의 스프레드시트에 저장됩니다.
 *
 *  [설치]
 *   1) 구글 드라이브에서 새 스프레드시트를 하나 만듭니다.
 *   2) 확장 프로그램 → Apps Script 를 열고, 이 파일 내용을 Code.gs 에 붙여넣습니다.
 *   3) 저장 후 setup() 함수를 한 번 실행합니다 (권한 승인 필요).
 *   4) 배포 → 새 배포 → 유형 "웹 앱"
 *        - 실행 사용자: 나
 *        - 액세스 권한: 모든 사용자            ← 학생이 로그인 없이 쓰게 하려면 필수
 *      → 생성된 /exec 주소를 복사합니다.
 *   5) index.html 맨 위의 API_URL 에 그 주소를 붙여넣고 웹에 올립니다.
 *
 *  [수정 후 반영]
 *   코드를 고쳤으면 반드시 "배포 → 배포 관리 → 편집(연필) → 버전: 새 버전 → 배포"
 *   를 눌러야 /exec 주소에 반영됩니다. (저장만으로는 반영되지 않습니다)
 * =====================================================================
 */

/** 비워두면 이 스크립트가 붙어 있는 스프레드시트를 사용합니다. */
var SHEET_ID = '';

var BOARD_SHEET = 'Boards';
var POST_SHEET = 'Posts';
var FOLDER_NAME = 'Jadlet 첨부파일';

var BOARD_HEAD = ['보드ID', '제목', '게시물수', '수정시각', '설정(JSON)'];
var POST_HEAD = ['보드ID', '글ID', '섹션', '제목', '본문', '작성자', '작성시각', '반응', '댓글수', '첨부', '데이터(JSON)'];

/* ------------------------------------------------------------------ */
/*  설치                                                               */
/* ------------------------------------------------------------------ */
function setup() {
  boardSheet();
  postSheet();
  attachFolder();
  SpreadsheetApp.getUi && SpreadsheetApp.getActiveSpreadsheet().toast('Jadlet 시트를 준비했습니다.');
  return '완료: Boards / Posts 시트와 첨부 폴더를 만들었습니다.';
}

/* ------------------------------------------------------------------ */
/*  라우팅                                                             */
/* ------------------------------------------------------------------ */
function doGet(e) {
  return handle((e && e.parameter) || {});
}

function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = (e && e.parameter) || {}; }
  return handle(p);
}

function handle(p) {
  var action = p.action || 'list';
  try {
    switch (action) {
      case 'list':    return json({ boards: listBoards() });
      case 'load':    return json(loadBoard(p.b));
      case 'version': return json({ v: versionOf(p.b) });
      case 'save':    return json(saveBoard(p));
      case 'create':  return json(createBoard(p.b, p.state));
      case 'rename':  return json(renameBoard(p.b, p.title));
      case 'remove':  return json(removeBoard(p.b));
      case 'upload':  return json(upload(p));
      default:        return json({ error: '알 수 없는 요청: ' + action });
    }
  } catch (err) {
    return json({ error: String((err && err.message) || err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ */
/*  시트 유틸                                                          */
/* ------------------------------------------------------------------ */
function ss() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function getSheet(name, head) {
  var s = ss().getSheetByName(name);
  if (!s) {
    s = ss().insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function boardSheet() { return getSheet(BOARD_SHEET, BOARD_HEAD); }
function postSheet() { return getSheet(POST_SHEET, POST_HEAD); }

/** 헤더를 뺀 전체 값 (없으면 빈 배열) */
function allRows(sheet, cols) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, cols).getValues();
}

function parseJson(v, fallback) {
  try { return JSON.parse(v); } catch (e) { return fallback; }
}

function lock() {
  var l = LockService.getScriptLock();
  l.waitLock(25000);
  return l;
}

/* ------------------------------------------------------------------ */
/*  버전 (폴링용) — 캐시에 두어 매번 시트를 읽지 않게 한다              */
/* ------------------------------------------------------------------ */
function versionOf(boardId) {
  if (!boardId) return 0;
  var cache = CacheService.getScriptCache();
  var hit = cache.get('v_' + boardId);
  if (hit) return Number(hit);
  var rows = allRows(boardSheet(), BOARD_HEAD.length);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(boardId)) {
      var v = Number(rows[i][3]) || 0;
      cache.put('v_' + boardId, String(v), 21600);
      return v;
    }
  }
  return 0;
}

function bumpVersion(boardId, v) {
  CacheService.getScriptCache().put('v_' + boardId, String(v), 21600);
}

/* ------------------------------------------------------------------ */
/*  보드                                                               */
/* ------------------------------------------------------------------ */
function listBoards() {
  var rows = allRows(boardSheet(), BOARD_HEAD.length);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var meta = parseJson(r[4], {});
    meta.id = String(r[0]);
    meta.title = r[1] || meta.title || String(r[0]);
    meta.postCount = Number(r[2]) || 0;
    meta.updatedAt = Number(r[3]) || 0;
    out.push(meta);
  }
  return out;
}

function findBoardRow(sheet, boardId) {
  var rows = allRows(sheet, 1);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(boardId)) return i + 2;   // 헤더 보정
  }
  return 0;
}

function loadBoard(boardId) {
  if (!boardId) throw new Error('보드 ID가 없습니다');
  var bs = boardSheet();
  var row = findBoardRow(bs, boardId);
  if (!row) return { board: null, posts: [] };

  var r = bs.getRange(row, 1, 1, BOARD_HEAD.length).getValues()[0];
  var meta = parseJson(r[4], {});
  meta.id = String(r[0]);
  meta.title = r[1] || meta.title;
  meta.postCount = Number(r[2]) || 0;
  meta.updatedAt = Number(r[3]) || 0;

  var posts = [];
  var rows = allRows(postSheet(), POST_HEAD.length);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) !== String(boardId)) continue;
    var p = parseJson(rows[i][10], null);
    if (p) posts.push(p);
  }
  return { board: meta, posts: posts, v: meta.updatedAt };
}

function createBoard(boardId, state) {
  var l = lock();
  try {
    var bs = boardSheet();
    if (findBoardRow(bs, boardId)) throw new Error('같은 주소의 보드가 이미 있어요');
    var now = Date.now();
    state = state || {};
    state.id = boardId;
    state.updatedAt = now;
    state.postCount = 0;
    delete state.posts;
    bs.appendRow([boardId, state.title || boardId, 0, now, JSON.stringify(state)]);
    bumpVersion(boardId, now);
    return { ok: true, v: now };
  } finally { l.releaseLock(); }
}

function renameBoard(boardId, title) {
  var l = lock();
  try {
    var bs = boardSheet();
    var row = findBoardRow(bs, boardId);
    if (!row) throw new Error('보드를 찾을 수 없어요');
    var now = Date.now();
    var meta = parseJson(bs.getRange(row, 5).getValue(), {});
    meta.title = title;
    meta.updatedAt = now;
    bs.getRange(row, 2).setValue(title);
    bs.getRange(row, 4).setValue(now);
    bs.getRange(row, 5).setValue(JSON.stringify(meta));
    bumpVersion(boardId, now);
    return { ok: true, v: now };
  } finally { l.releaseLock(); }
}

function removeBoard(boardId) {
  var l = lock();
  try {
    var ps = postSheet();
    var rows = allRows(ps, 1);
    for (var i = rows.length - 1; i >= 0; i--) {          // 아래에서부터 지워야 행 번호가 밀리지 않음
      if (String(rows[i][0]) === String(boardId)) ps.deleteRow(i + 2);
    }
    var bs = boardSheet();
    var row = findBoardRow(bs, boardId);
    if (row) bs.deleteRow(row);
    bumpVersion(boardId, Date.now());
    return { ok: true };
  } finally { l.releaseLock(); }
}

/* ------------------------------------------------------------------ */
/*  저장 — 바뀐 글만 받아서 반영한다                                    */
/*    p = { b, meta?, posts: [...], deleted: [id...] }                 */
/* ------------------------------------------------------------------ */
function saveBoard(p) {
  var boardId = p.b;
  if (!boardId) throw new Error('보드 ID가 없습니다');
  var l = lock();
  try {
    var now = Date.now();
    var ps = postSheet();
    var keys = allRows(ps, 2);                            // [보드ID, 글ID]
    var index = {};
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(boardId)) index[String(keys[i][1])] = i + 2;
    }

    // 1) 삭제
    var del = (p.deleted || []).map(String);
    var delRows = [];
    for (var d = 0; d < del.length; d++) if (index[del[d]]) delRows.push(index[del[d]]);
    delRows.sort(function (a, b) { return b - a; });
    for (var r = 0; r < delRows.length; r++) {
      ps.deleteRow(delRows[r]);
      // 삭제로 밀린 행 번호 보정
      for (var k in index) if (index[k] > delRows[r]) index[k]--;
      for (var k2 in index) if (index[k2] === delRows[r]) delete index[k2];
    }

    // 2) 추가 / 수정
    var adds = [];
    var posts = p.posts || [];
    for (var j = 0; j < posts.length; j++) {
      var row = postRow(boardId, posts[j]);
      var at = index[String(posts[j].id)];
      if (at) ps.getRange(at, 1, 1, POST_HEAD.length).setValues([row]);
      else adds.push(row);
    }
    if (adds.length) ps.getRange(ps.getLastRow() + 1, 1, adds.length, POST_HEAD.length).setValues(adds);

    // 3) 보드 메타 + 개수
    var bs = boardSheet();
    var brow = findBoardRow(bs, boardId);
    var meta = p.meta || null;
    var count = countPosts(boardId);
    if (!brow) {
      meta = meta || { id: boardId, title: boardId };
      meta.updatedAt = now; meta.postCount = count;
      bs.appendRow([boardId, meta.title || boardId, count, now, JSON.stringify(meta)]);
    } else {
      if (meta) {
        meta.updatedAt = now; meta.postCount = count;
        delete meta.posts;
        bs.getRange(brow, 2).setValue(meta.title || boardId);
        bs.getRange(brow, 5).setValue(JSON.stringify(meta));
      }
      bs.getRange(brow, 3).setValue(count);
      bs.getRange(brow, 4).setValue(now);
    }
    bumpVersion(boardId, now);
    return { ok: true, v: now, count: count };
  } finally { l.releaseLock(); }
}

function countPosts(boardId) {
  var rows = allRows(postSheet(), 1);
  var n = 0;
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(boardId)) n++;
  return n;
}

/** 스프레드시트에서 사람이 읽을 수 있게 주요 항목을 열로 펼치고, 전체는 JSON 열에 보관 */
function postRow(boardId, p) {
  var a = p.attachment || null;
  var att = '';
  if (a) {
    att = a.type === 'link' || a.type === 'youtube' || a.type === 'spotify' ? (a.url || a.type)
        : a.type === 'poll' ? '설문'
        : (a.name || a.type);
  }
  var reactions = 0;
  if (p.reactions) for (var k in p.reactions) reactions += Number(p.reactions[k]) || 0;
  reactions += (Number(p.likes) || 0) + (Number(p.up) || 0);

  return [
    boardId,
    String(p.id),
    p.sectionName || p.sectionId || '',
    p.title || '',
    p.body || '',
    p.author || '',
    p.createdAt ? new Date(p.createdAt) : '',
    reactions,
    (p.comments || []).length,
    att,
    JSON.stringify(p),
  ];
}

/* ------------------------------------------------------------------ */
/*  첨부파일 → 드라이브                                                 */
/* ------------------------------------------------------------------ */
function attachFolder() {
  var it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

/** p = { dataUrl, name, mime } → { url } */
function upload(p) {
  var dataUrl = p.dataUrl || '';
  var m = dataUrl.match(/^data:([^;]+);base64,(.*)$/);
  if (!m) throw new Error('올바른 파일이 아닙니다');
  var mime = p.mime || m[1];
  var bytes = Utilities.base64Decode(m[2]);
  var name = (p.name || 'file').replace(/[\\\/:*?"<>|]/g, '_');
  var blob = Utilities.newBlob(bytes, mime, name);

  var file = attachFolder().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var id = file.getId();

  // 이미지는 썸네일 주소가 <img> 에서 가장 잘 뜬다
  var url = mime.indexOf('image/') === 0
    ? 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1600'
    : 'https://drive.google.com/uc?export=download&id=' + id;
  return { url: url, id: id, name: name };
}
