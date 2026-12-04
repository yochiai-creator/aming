/**
 * 生産管理Excel（出荷予定 日程表変更A(26年10月7日).xlsm など）→ アーム台帳
 * 元フォルダの一番新しいExcelを、まだ取り込んでいなければ取り込む（Excelは毎回3年分の累積なので最新1本で足りる）。
 * 元ファイルは動かさない。台帳はExcel由来のマスタ。タップ記録は別シートなので取込で消えることはない。
 */
function importLatest(force) {
  // 毎朝のついでに、済んで30日たった読取キューの行を消す
  try { cleanupQueue_(30); } catch (e) { console.warn('読取キュー掃除に失敗: ' + e.message); }
  const f = latestSourceFile_();
  if (!f) { console.log('取込対象なし'); return null; }
  const stamp = f.getId() + '@' + f.getLastUpdated().getTime();
  const props = PropertiesService.getScriptProperties();
  // トリガーから呼ばれると force にイベントが入るので true のときだけ強制
  // 台帳の列を増やしたら、同じファイルでも1回は取り込み直す
  // 読み方を変えた時（PARSE_VER）も同じファイルを1回取り込み直す
  const colsVer = String(ARM_COLS.length) + (PARSE_VER > 1 ? ':p' + PARSE_VER : '');
  if (props.getProperty('ARM_COLS_VER') !== colsVer) force = true;
  if (force !== true && props.getProperty('LAST_IMPORTED') === stamp) {
    console.log('取込済み: %s', f.getName());
    return {file: f.getName(), skipped: true};
  }
  const res = importFile_(f);
  try { requeueCandidates_(14); } catch (e) { console.warn('候補の読み直しに失敗: ' + e.message); }
  props.setProperty('LAST_IMPORTED', stamp);
  props.setProperty('ARM_COLS_VER', colsVer);
  return res;
}

// ファイル名の (26年10月7日) で一番新しいもの。日付が読めなければ作成日時
function latestSourceFile_() {
  const it = DriveApp.getFolderById(cfg_('INBOX_FOLDER_ID')).getFiles();
  let best = null, bestKey = '';
  while (it.hasNext()) {
    const f = it.next();
    if (!CONFIG.SRC_FILE_RE.test(f.getName())) continue;
    const key = fileDateKey_(f.getName()) + Utilities.formatDate(f.getDateCreated(), 'Asia/Tokyo', 'yyyyMMddHHmmss');
    if (key > bestKey) { best = f; bestKey = key; }
  }
  return best;
}
// ファイル名の全角数字・全角かっこを半角に（12/1 版が「(26年１２月１日)」で日付が読めず、11/26 版のままだった）
function hankakuName_(name) {
  return String(name || '').replace(/[０-９（）]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
}
function fileDateKey_(name) {
  const m = /(\d{2})年(\d{1,2})月(\d{1,2})日/.exec(hankakuName_(name));
  return m ? '20' + m[1] + m[2].padStart(2, '0') + m[3].padStart(2, '0') : '00000000';
}

function importFile_(file) {
  const started = new Date();
  const stamp = Utilities.formatDate(started, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  // xlsm → Googleスプレッドシート（一時ファイル）
  const tmp = Drive.Files.create(
    {name: '_tmp_' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS, parents: [cfg_('DONE_FOLDER_ID')]},
    file.getBlob(),
    {supportsAllDrives: true}  // 共有ドライブのフォルダに作るのに必要
  );
  try {
    const sh = SpreadsheetApp.openById(tmp.id).getSheetByName(cfg_('SRC_SHEET'));
    if (!sh) throw new Error('シート「' + cfg_('SRC_SHEET') + '」がありません: ' + file.getName());
    const values = sh.getDataRange().getValues();
    const parsed = parseShipValues_(values);
    // 12/4：Googleシートに変換すると数式が #ERROR! になる版があり、出荷日などが空で台帳を上書きするところだった
    // → 出荷日が入っているアームが今の台帳の8割未満、または #ERROR! だらけなら取り込まない（次の版を待つ）
    const shipN = parsed.arms.filter(a => a['出荷日']).length;
    const curN = loadArms_().filter(a => a['出荷日']).length;
    let errN = 0; values.forEach(r => r.forEach(c => { if (c === '#ERROR!') errN++; }));
    if ((curN >= 100 && shipN < curN * 0.8) || errN > 500) {
      appendRows_(CONFIG.SHEETS.LOG, [[stamp, file.getName() + '（取込中止：Excelが正しく読めない 出荷日あり ' + shipN + ' / 今 ' + curN + '、#ERROR! ' + errN + '）', 0, 0, 0, 0]]);
      throw new Error('取込を止めました：' + file.getName() + ' が正しく読めません（出荷日あり ' + shipN + ' / 今の台帳 ' + curN + '、#ERROR! ' + errN + ' か所）');
    }
    const stat = mergeArms_(parsed.arms, stamp, file.getName());
    const dupRows = parsed.dups.map(d => [stamp, 'Excel内で図番+号機が重複', d.key, d.note]);
    if (dupRows.length) appendRows_(CONFIG.SHEETS.CHECK, dupRows);
    appendRows_(CONFIG.SHEETS.LOG, [[stamp, file.getName(), parsed.arms.length, stat.added, stat.updated, parsed.dups.length, parsed.skipped]]);
    console.log('取込: %s 件 (新規 %s / 更新 %s / 日付等の変更 %s / 重複 %s) %s', parsed.arms.length, stat.added, stat.updated, stat.changes, parsed.dups.length, file.getName());
    return {file: file.getName(), count: parsed.arms.length, added: stat.added, updated: stat.updated, changes: stat.changes, dups: parsed.dups.length};
  } finally {
    DriveApp.getFileById(tmp.id).setTrashed(true);
  }
}

/**
 * シートの2次元配列 → [{キー, 図番, 号機, ...}]（純粋関数）
 * 同じ図番+号機が複数行ある場合は出荷日が新しい方を採用し、dups に記録する。
 */
const OPTIONAL_SRC = ['塗装指定', '情報①'];
// 2＝11/18 図番の末尾の改訂記号（YN16B00044F1R01 の R01）を外して取り込む。刻印には R01 が無く、前は図番の形に合わず読み飛ばしていた（B165テレスコのアーム 66・67）
const PARSE_VER = 2;
const zubanBase_ = z => String(z || '').trim().toUpperCase().replace(/R\d{1,2}$/, '');
/** 取込のあと：台帳に無くて「候補」止まりだった最近の写真をもう一度読む（台帳に後から入ったアームを拾う） */
function requeueCandidates_(days) {
  const from = Utilities.formatDate(new Date(Date.now() - days * 864e5), 'Asia/Tokyo', 'yyyy/MM/dd');
  queueRows_().filter(r => r['状態'] === '候補' && !r['キー'] && String(r['日時']) >= from)
    .forEach(r => queueSet_(r, {'状態': '待ち'}));
}
function parseShipValues_(values) {
  const hi = values.findIndex(r => String(r[0]).trim() === CONFIG.SRC_HEADER_MARK);
  if (hi < 0) throw new Error('ヘッダー行（' + CONFIG.SRC_HEADER_MARK + '）が見つかりません');
  const hdr = values[hi].map(h => String(h).replace(/\s+$/, ''));
  const col = {};
  Object.keys(CONFIG.SRC_COLS).forEach(src => {
    const i = hdr.indexOf(src);
    if (i < 0) { if (OPTIONAL_SRC.indexOf(src) >= 0) return; throw new Error('列「' + src + '」が見つかりません'); }  // 塗装指定などは無くても取込む
    col[CONFIG.SRC_COLS[src]] = i;
  });
  const byKey = {}, dups = [];
  const exclude = cfgList_('EXCLUDE_KISHU');
  let skipped = 0;
  for (let r = hi + 1; r < values.length; r++) {
    const row = values[r];
    const z = zubanBase_(row[col['図番']]);
    const g = row[col['号機']];
    const kishu = String(row[col['機種']] || '').trim();
    if (!CONFIG.ZUBAN_RE.test(z) || !/^\d+$/.test(String(g).trim()) || exclude.indexOf(kishu) >= 0) { if (z) skipped++; continue; }
    const arm = {'キー': armKey_(z, String(+g)), '図番': z, '号機': String(+g)};
    Object.keys(col).forEach(name => {
      if (name === '図番' || name === '号機') return;
      arm[name] = DATE_COLS.indexOf(name) >= 0 ? fmtDate_(row[col[name]]) : cleanCell_(row[col[name]]);
    });
    const prev = byKey[arm['キー']];
    if (prev) {
      dups.push({key: arm['キー'], note: '出荷日 ' + (prev['出荷日'] || '-') + ' / ' + (arm['出荷日'] || '-') + '（' + (r + 1) + '行目）'});
      if ((arm['出荷日'] || '') < (prev['出荷日'] || '')) continue;
    }
    byKey[arm['キー']] = arm;
  }
  return {arms: Object.keys(byKey).map(k => byKey[k]), dups: dups, skipped: skipped};
}

function cleanCell_(v) {
  if (v === null || v === undefined) return '';
  if (isDate_(v)) return fmtDate_(v);
  const s = String(v).trim();
  return /^#(N\/A|NUM!|VALUE!|REF!|DIV\/0!|NAME\?|ERROR!)$/.test(s) ? '' : s;
}
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
// 1900年以前（Excelの0日付）や文字列は空にする
function fmtDate_(v) {
  if (!isDate_(v) || isNaN(v) || v.getFullYear() < 2000) {
    const m = /^(20\d{2})[\/-](\d{1,2})[\/-](\d{1,2})/.exec(String(v || ''));
    return m ? m[1] + '/' + m[2].padStart(2, '0') + '/' + m[3].padStart(2, '0') : '';
  }
  return v.getFullYear() + '/' + String(v.getMonth() + 1).padStart(2, '0') + '/' + String(v.getDate()).padStart(2, '0');
}

// 台帳に上書きマージ（Excelから消えたアームは残す）
function mergeArms_(arms, at, fileName) {
  const sh = sheet_(CONFIG.SHEETS.ARMS);
  const cur = readTable_(sh);
  const byKey = {};
  cur.forEach(a => { byKey[a['キー']] = a; });
  let added = 0, updated = 0;
  const changes = [];
  arms.forEach(a => {
    const old = byKey[a['キー']];
    if (!old) added++;
    else if (ARM_COLS.some(c => c !== '更新日時' && String(old[c] || '') !== String(a[c] || ''))) {
      updated++;
      diffArm_(old, a).forEach(d => changes.push([at, a['キー'], d[0], d[1], d[2], fileName || '']));
    }
    else return;
    a['更新日時'] = at;
    byKey[a['キー']] = a;
  });
  // Excelから消えた行（号機の打ち間違いを直した等）は台帳からも消す。Excelは数年分あるので、その出荷日の範囲内で無くなった行だけ
  // ただし写真や記録が付いているアームは消さない（号機変更で行が消えても、塗った記録を失わないように。変更履歴に残して人が確認）
  const used = Object.assign({}, photoKeys_(), liveSteps_(), latestTaps_(loadTaps_()));
  const gone = goneKeys_(cur, arms).filter(k => {
    if (!used[k]) return true;
    changes.push([at, k, '要確認', byKey[k]['出荷日'] || '', 'Excelから消えたが記録・写真があるので残した', fileName || '']);
    return false;
  });
  gone.forEach(k => { changes.push([at, k, '削除', byKey[k]['出荷日'] || '', 'Excelから消えた', fileName || '']); delete byKey[k]; });
  const rows = Object.keys(byKey).sort().map(k => ARM_COLS.map(c => byKey[k][c] === undefined ? '' : byKey[k][c]));
  if (sh.getMaxColumns() < ARM_COLS.length) sh.insertColumnsAfter(sh.getMaxColumns(), ARM_COLS.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, ARM_COLS.length).setValues([ARM_COLS]).setFontWeight('bold');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, ARM_COLS.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, ARM_COLS.length).setNumberFormat('@').setValues(rows);
  clearArmsCache_();
  if (changes.length) appendRows_(CONFIG.SHEETS.CHANGES, changes);
  return {added: added, updated: updated, removed: gone.length, changes: changes.length};
}

// 今の台帳にあって新しいExcelに無いキー（純粋関数）。読み違いで大量に消さないよう、新しいExcelが今の9割未満の本数なら何も消さない
function goneKeys_(cur, arms) {
  if (!arms.length || arms.length < cur.length * 0.9) return [];
  const now = {};
  let from = '';
  arms.forEach(a => { now[a['キー']] = 1; if (a['出荷日'] && (!from || a['出荷日'] < from)) from = a['出荷日']; });
  return cur.filter(a => !now[a['キー']] && a['出荷日'] && a['出荷日'] >= from).map(a => a['キー']);
}

// 追跡する列のうち値が変わったもの [[列, 前, 後]]（純粋関数）
function diffArm_(old, a) {
  return TRACK_CHANGE_COLS.filter(c => String(old[c] || '') !== String(a[c] || '')).map(c => [c, String(old[c] || ''), String(a[c] || '')]);
}

function readTable_(sh) {
  // シートは全部テキスト書式なので getValues で十分（getDisplayValues より速い）。日付が混ざっても文字にそろえる
  const v = sh.getDataRange().getValues().map(r => r.map(x => isDate_(x) ? Utilities.formatDate(x, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') : String(x)));
  const hdr = v.shift();
  return v.filter(r => r[0] !== '').map(r => { const o = {}; hdr.forEach((h, i) => { o[h] = r[i]; }); return o; });
}
function appendRows_(name, rows) {
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

if (typeof module !== 'undefined') module.exports = {parseShipValues_, fmtDate_, cleanCell_, fileDateKey_, diffArm_, goneKeys_};
