/**
 * アーム機種別出荷明細PDF（10/25 「アーム出荷明細pdf生成」プロジェクトから aming へ移植。中身はそのまま）
 * ・15分おき checkAndGenerateArmPDF（setupTriggers で作成）：元の.xlsmが変わった時だけPDFを作り直す
 * ・画面の「設定」から最新PDFを開く／今すぐ作る（apiArmPdf / apiArmPdfMake）
 * ・彦右衛門からは ?fn=main / ?fn=check（02_メイン.js の CLI_FUNCTIONS）＝元の口と同じ {ok, result}
 */
/**
 * ===================================================================
 * アーム機種別出荷明細PDF 自動生成（Google Apps Script 単体版 / 日またぎ防止）
 * ------------------------------------------------------------
 * 方式: HTML→PDF ＋ 自前ページ制御（バケット方式）
 *   ・1ページに載せる行数を固定（ROWS_PER_PAGE=52）し、入るだけ複数日を詰めて区切りで強制改ページ。
 *     → 平均的な2日分（約24行×2）は1枚にまだまる。入り切る限り2日・3日と同一ページに載る。
 *     → 同一出荷日がページの変わり目で分断されない（reportlab の KeepTogether 相当）。
 *     → 余りは下部の余白になる（日またぎ防止を優先）。
 *   ・1日だけで ROWS_PER_PAGE を超える超大量日は、その日だけ自然に複数ページへ（不可避）。
 *
 * 処理: マスター「アーム出荷明細」フォルダの最新「日程表変更」.xlsm を
 *   スプレッドシートに一時変換して読み取り → 実行日から直近31日を抽出 →
 *   体裁付きHTMLを生成 → PDF化 → 「①出荷作業用」に保存。元Excelは変更しない。
 *
 * 列: 検査完了日 / 機器 / 機種 / 図番 / 号機 / 仕様 / 最新出荷日 / 情報① / 出荷先（9列）
 * 体裁: 13ton行=黄色 / 出荷日グループ先頭に赤い区切り線 / 見出しは各ページ上部に繰り返し /
 *       最新出荷日はグループ内の全行に表示（先頭=大きく黒／継続=小さくグレー）/ ブームブラケット除外 / 号機は整数表示
 *
 * 実行タイミング: 元の.xlsmは別の自動化がメール添付から本フォルダへ保存する。
 *   このスクリプトは POLL_INTERVAL_MINUTES おきに対象ファイルをチェックし、
 *   「前回PDF化した時と同じファイル(ID+更新日時)」なら何もしない。
 *   実際にファイルが更新された時だけPDFを再生成する（毎日律儀に作り直さない）。
 *
 * セットアップ（初回のみ）:
 *   1. script.google.com に貼付
 *   2. 「サービス ＋」→ Drive API(v3・識別子 Drive) を追加
 *   3. プロジェクト設定でタイムゾーン=Asia/Tokyo
 *   4. installPdfTrigger を1回実行（権限許可）→ 以後 POLL_INTERVAL_MINUTES おきに自動チェック
 *   5. すぐ作るときは generateArmPDF を手動実行
 *
 * 調整ポイント:
 *   ・ページの変わり目で日付が割れる/はみ出す場合は ROWS_PER_PAGE を1〜2下げる（例:52→50）。
 *   ・もっと詰めたい場合は少し上げる（実データ検証では56行まで日またぎ無し）。
 *   ・行高/文字サイズを詰めた密度版。仕様欄が長い日が多いと1ページの実容量は変動するため、52は安全側の既定値。
 * ==========================================================
 */

// ==== 設定 ====
var SRC_FOLDER_ID = '1NS4WoClO0xlGWSxvFimFcqFGUT0jOKQL'; // 読み込み元：アーム出荷明細フォルダ(.xlsm)
var OUT_FOLDER_ID = '1-RrriADJSmBt2a7HsYpb_c8TUHHJpxkz'; // 保存先：①出荷作業用
var NAME_KEYWORD  = '日程表変更';
var SHEET_NAME    = '出荷明細';
var DAYS          = 31;
var ROWS_PER_PAGE = 52;          // 1ページの最大データ行数。全列8ptに統一した密度での既定値。
                                 //   ・日付が割れる/はみ出す → 1〜2下げる
                                 //   ・もっと詰めたい → 少し上げる
var TZ            = 'Asia/Tokyo';
var POLL_INTERVAL_MINUTES = 15;  // 対象ファイルの更新チェック間隔
var NOTIFY_EMAIL  = Session.getEffectiveUser().getEmail(); // 対象ファイルが見つからない時の通知先

// 出荷明細シートの列(1-based)
var COL = { insp:5, kk:6, zu:9, go:12, spec:13, ship:33, info:40, dest:43, kenki:7, order:1 }; // kenki＝建機号機・order＝注文番号（写し）：号機・図番の変更を見つける用（11/19）

var LAST_SOURCE_KEY   = 'ARM_LAST_SOURCE_SIGNATURE';
var LAST_NOTIFY_KEY   = 'ARM_LAST_NOTIFY_DATE';

var SNAPSHOT_FILE_NAME = 'arm_pdf_snapshot.json'; // 前回生成時点の内容（変更点の赤字判定用）
var SNAPSHOT_BASE_NAME = 'arm_pdf_snapshot_base.json'; // aming：今の元ファイルで最初に作った時の比較の基準
var SNAP_SRC_KEY = 'ARM_SNAPSHOT_SOURCE';             // aming：その基準を作った元ファイル

// 同一出荷日内の出荷先の並び順。無い出荷先はスキップされるだけなので問題ない。
// リストに無い出荷先は末尾に回す。
var DEST_ORDER = ['あゆみ', '本間', '東条', '正和', '正和(13ton)'];


/** 手動実行用エントリポイント。見つかったファイルで無条件に生成する。 */
function generateArmPDF(){
  var res = resolveSource_();
  if(!res.file){
    Logger.log('対象ファイル（日程表変更 .xlsm）が見つかりません');
    notifySourceNotFound_();
    return;
  }
  var ok = generateArmPDF_core_(res.file);
  if(ok) saveSourceSignature_(res.file);
}

/**
 * ポーリング用エントリポイント。トリガーはこちらを呼ぶ。
 * 前回PDF化した時と同じファイル(ID+更新日時)なら何もしない。
 */
function checkAndGenerateArmPDF(){
  var res = resolveSource_();
  if(!res.file){
    Logger.log('対象ファイル（日程表変更 .xlsm）が見つかりません');
    notifySourceNotFound_();
    return;
  }

  var sig = pdfSignature_(res.file);
  var props = PropertiesService.getScriptProperties();
  if(props.getProperty(LAST_SOURCE_KEY) === sig){
    Logger.log('変更なし（' + res.file.getName() + '）のためスキップ');
    return;
  }

  Logger.log('更新を検知: ' + res.file.getName());
  var ok = generateArmPDF_core_(res.file);
  if(ok || PDF_BAD_) props.setProperty(LAST_SOURCE_KEY, sig);
}


var PDF_BAD_ = ''; // 元ファイルが読めなかった時の理由（同じ元ファイルでは作り直さない）
/** 実際の生成処理。成功時true、対象データ0件などでスキップした場合false。 */
function generateArmPDF_core_(src){
  Logger.log('元ファイル: '+src.getName());
  cleanupStaleTempFiles_();

  // xlsm → スプレッドシート（読み取り用の一時コピー）
  var conv = Drive.Files.create(
    { name:'tmp_arm_src', mimeType: MimeType.GOOGLE_SHEETS },
    src.getBlob(), { supportsAllDrives:true });
  var convId = conv.id;

  try{
    var ss = SpreadsheetApp.openById(convId);
    var sh = ss.getSheetByName(SHEET_NAME);
    if(!sh) throw new Error('シート「'+SHEET_NAME+'」が見つかりません');
    var lastRow = sh.getLastRow();
    if(lastRow < 6){ Logger.log('データ行なし'); return false; }
    var n = lastRow - 5;

    // aming 12/4：変換で #ERROR! だらけ（数式が残った版）なら、Excel が保存した値を直接読む
    var all = sh.getRange(1,1,lastRow,Math.max(sh.getLastColumn(),COL.dest)).getValues();
    if (xlsxBadCount_(all) > 200) {
      try {
        var direct = xlsxSheetValues_(src.getBlob(), SHEET_NAME);
        Logger.log('変換で #ERROR! ' + xlsxBadCount_(all) + ' か所 → Excelの値を直接読む（#エラー ' + xlsxBadCount_(direct) + ' か所）');
        if (xlsxBadCount_(direct) < xlsxBadCount_(all)) { all = direct; n = all.length - 5; }
      } catch (e) { Logger.log('Excelの直接読み失敗: ' + e); }
    }
    var colOf = function(c){ var a=[]; for(var i=0;i<n;i++){ var r=all[i+5]||[]; a.push([r[c-1]===undefined?'':r[c-1]]); } return a; };
    var insp = colOf(COL.insp), kk = colOf(COL.kk), zu = colOf(COL.zu), go = colOf(COL.go), spec = colOf(COL.spec);
    var ship = colOf(COL.ship), info = colOf(COL.info), dest = colOf(COL.dest), kenki = colOf(COL.kenki), order = colOf(COL.order);

    var start = midnight_(new Date());
    var end = new Date(start.getTime()); end.setDate(end.getDate()+DAYS);

    var rows=[];
    for(var i=0;i<n;i++){
      var s = ship[i][0];
      if(!(s instanceof Date)) continue;
      var sd = midnight_(s);
      if(!(sd.getTime()>=start.getTime() && sd.getTime()<end.getTime())) continue;
      var kkv=String(kk[i][0]||''), specv=String(spec[i][0]||'');
      if(kkv.indexOf('ブームブラケット')>=0 || specv.indexOf('ブームブラケット')>=0) continue;
      var kiki=kkv, kishu='', p=kkv.indexOf('　');
      if(p>=0){ kiki=kkv.substring(0,p); kishu=kkv.substring(p+1); }
      rows.push({ insp:mdOrStr_(insp[i][0]), kiki:kiki, kishu:kishu, zu:strv_(zu[i][0]),
                  go:numi_(go[i][0]), spec:specv, ship:sd, info:strv_(info[i][0]),
                  dest:strv_(dest[i][0]), is13:(kkv.indexOf('13')===0),
                  kenki:strv_(kenki[i][0]), order:strv_(order[i][0]) });
    }
    if(rows.length===0){ Logger.log('該当データ0件のためPDFは作成しません'); return false; }

    // 前回生成時からの変更行を検出（赤字表示用）。図番＋号機で同一出荷物とみなす。
    // aming：同じ元ファイルで作り直す時（塗装済の○が増えた・今すぐ作る）は、最初に作った時と同じ基準と比べる＝赤字が消えない
    var props = PropertiesService.getScriptProperties(), srcSig = sourceSignature_(src), sameSrc = props.getProperty(SNAP_SRC_KEY) === srcSig;
    var prevSnapshot = sameSrc ? loadSnapshot_(SNAPSHOT_BASE_NAME) : loadSnapshot_();
    // 前回が読めない元ファイルで作った小さいPDFだった時（12/4 版は22行だけ）は、その前の基準と比べる＝ほぼ全部が赤字にならないように
    if (!sameSrc && prevSnapshot && Object.keys(prevSnapshot).length < 100) {
      var bsnap = loadSnapshot_(SNAPSHOT_BASE_NAME);
      if (bsnap && Object.keys(bsnap).length > Object.keys(prevSnapshot).length * 3) prevSnapshot = bsnap;
    }
    // aming 12/4：Googleシートに変換した時に数式が #ERROR! になる版（26年12月4日・12MB）で、出荷日が読めず1ページだけのPDFになった
    // → 読めた行が前回の半分未満、または #ERROR! だらけなら作らない（前のPDFのまま）。同じ元ファイルでは作り直しもしない
    PDF_BAD_ = '';
    var errN = 0; for (var ei = 0; ei < n; ei++) { if (String(insp[ei][0]) === '#ERROR!' || String(ship[ei][0]) === '#ERROR!') errN++; }
    var prevN = prevSnapshot ? Object.keys(prevSnapshot).length : 0;
    if ((prevN >= 50 && rows.length < prevN * 0.5) || errN > 200) {
      PDF_BAD_ = '元ファイルが正しく読めないのでPDFを作りませんでした（読めた行 ' + rows.length + ' / 前回 ' + prevN + '、#ERROR! ' + errN + ' か所）。Googleシートに変換すると数式がエラーになっています';
      Logger.log(PDF_BAD_);
      PropertiesService.getScriptProperties().setProperty('ARM_PDF_BAD', src.getName() + '：' + PDF_BAD_);
      return false;
    }
    PropertiesService.getScriptProperties().deleteProperty('ARM_PDF_BAD');
    if (!sameSrc) writeSnapshotFile_(SNAPSHOT_BASE_NAME, prevSnapshot);
    markChanges_(rows, prevSnapshot);
    // 前回のスナップショットに建機号機・注文番号が無い（11/19 より前に作った）分は aming の台帳から補う
    if (prevSnapshot) { try {
      var byKey = null;
      Object.keys(prevSnapshot).forEach(function(k){
        var o = prevSnapshot[k]; if (o.kenki || o.order) return;
        if (!byKey) { byKey = {}; loadArms_().forEach(function(a){ byKey[a['キー']] = a; }); }
        var a = byKey[k.replace('||', '_')]; if (a) { o.kenki = String(a['建機号機'] || ''); o.order = String(a['注文番号'] || ''); }
      });
    } catch (e) { Logger.log('台帳から補えず: ' + e.message); } }
    var idChanges = idChanges_(rows, prevSnapshot); // aming 11/19：号機・図番が変わったアームの一覧（PDFの1枚目）
    // aming：塗装済みは号機に○（11/4 ユーザー：○は要らない＝PDF_MARU=false）
    var painted = PDF_MARU ? armPaintedKeys_() : {};
    rows.forEach(function(x){ x.painted = !!painted[x.zu + '_' + x.go]; });

    rows.sort(function(a,b){ return (a.ship.getTime()-b.ship.getTime()) || (destRank_(a.dest)-destRank_(b.dest)); });

    // 出荷日ごとにグループ化
    var groups=[], gi=0;
    while(gi<rows.length){
      var gj=gi;
      while(gj<rows.length && rows[gj].ship.getTime()===rows[gi].ship.getTime()) gj++;
      groups.push(rows.slice(gi,gj)); gi=gj;
    }

    // ページへバケット（グループは分割しない。単独で超過する日だけ自然フロー）
    // 各日の末尾に合計行（通常の行より背が高い）が付くので、グループの行数は +2 で数える。
    var pages=[], cur=[], curcnt=0;
    for(var gk=0; gk<groups.length; gk++){
      var g=groups[gk], gn=g.length+2;
      if(gn>ROWS_PER_PAGE){ if(cur.length){pages.push(cur);cur=[];curcnt=0;} pages.push([g]); continue; }
      if(curcnt+gn>ROWS_PER_PAGE){ pages.push(cur); cur=[g]; curcnt=gn; }
      else { cur.push(g); curcnt+=gn; }
    }
    if(cur.length) pages.push(cur);

    var rng = fmtJ_(start)+' 〜 '+fmtJ_(new Date(end.getTime()-86400000));
    var html = buildHtml_(pages, rng, idChanges);

    var srcTag = srcDateTag_(src.getName()); // 日程表変更ファイル名に埋め込まれた日付（例:9月16日）
    var pdfName='アーム出荷明細'+(srcTag?'('+srcTag+')':'')+'_'+Utilities.formatDate(new Date(),TZ,'yyyy-MM-dd')+'.pdf';
    var blob=Utilities.newBlob(html,'text/html','arm.html').getAs('application/pdf').setName(pdfName);

    var outFolder=DriveApp.getFolderById(OUT_FOLDER_ID);
    var ex=outFolder.getFilesByName(pdfName);
    while(ex.hasNext()) ex.next().setTrashed(true);   // 同名の古い版はゴミ箱へ
    var saved=outFolder.createFile(blob);
    Logger.log('保存完了: '+pdfName+' / 件数='+rows.length+' / ページ='+pages.length+' / '+saved.getUrl());

    saveSnapshot_(rows, prevSnapshot); // 次回比較用に今回の内容を保存
    props.setProperty(SNAP_SRC_KEY, srcSig);
    return true;

  } finally {
    safeRemove_(convId);
  }
}


// ==== HTML生成 ====
function buildHtml_(pages, rng, idChanges){
  var css =
    '@page{size:A4 portrait;margin:6mm;}'
  // 印刷エンジンは既定でbackground(塗り)を「インク節約」のため印刷しない。
  // 枠線(border)は対象外なので赤い区切り線だけ出て黄色い塗りが消える、という症状になる。
  // print-color-adjust:exactで塗りも忠実に出すよう強制する。
  + '*{font-family:"IPAGothic","IPAPGothic","Noto Sans JP",sans-serif;box-sizing:border-box;'
  + '-webkit-print-color-adjust:exact;print-color-adjust:exact;color-adjust:exact;}'
  + 'body{margin:0;}'
  + '.page.brk{page-break-after:always;break-after:page;}'
  + 'tbody.grp{page-break-inside:avoid;break-inside:avoid;}'    // 出荷日グループ単位で分断防止
  + '.title{text-align:center;font-size:13pt;font-weight:bold;margin:0 0 1px;}'
  + '.sub{text-align:center;font-size:9pt;margin:0 0 3px;}'
  + 'table{border-collapse:collapse;width:100%;table-layout:fixed;}'
  + 'thead th{background:#d2d2d2;border:0.4pt solid #000;font-size:8pt;text-align:center;vertical-align:middle;padding:1.5px;line-height:1.15;}'
  + 'td{border:0.4pt solid #000;font-size:8pt;vertical-align:middle;padding:1px 2.5px;overflow-wrap:anywhere;line-height:1.15;}'
  + 'tr.gtop td{border-top:1.6pt solid #d90000;}'               // グループ先頭の赤線
  + 'tr.r13 td{background:#ffff8c;}'                            // 13ton 黄色
  + '.c-insp{width:15mm}.c-kiki{width:21mm}.c-kishu{width:17mm}.c-zu{width:27mm}'
  + '.c-go{width:10.5mm;text-align:center;padding:1px 0}.c-spec{width:42.5mm}'
  + '.maru{display:inline-block;border:0.9pt solid #000;border-radius:999px;padding:0 2px;line-height:1.1}'  // aming：塗装済み
  + '.c-ship{width:18mm;text-align:center}.c-info{width:19mm}.c-dest{width:22mm}'
  + '.d1{font-size:8pt;font-weight:bold}.dc{font-size:8pt;color:#666}'
  + '.dprev{font-size:6.5pt;white-space:nowrap;}'                // 出荷日変更時の「旧日付」注記（改行位置が乱れないよう別行・小さめに）
  + 'tr.gsum td{background:#333;color:#fff;font-size:10pt;font-weight:bold;text-align:right;padding:3px 8px;border:1pt solid #000;}' // 1日ごとの出荷合計行（濃い帯）
  + '.gtot{color:#ffe14d;font-size:12pt;margin-left:12px;}'      // 合計本数だけさらに強調
  + 'tr.chg td, tr.chg td *{color:#d90000 !important;}';        // 前回から変更/新規の行は赤字

  var thead='<thead><tr>'
    +'<th class="c-insp">検査<br>完了日</th><th class="c-kiki">機器</th><th class="c-kishu">機種</th>'
    +'<th class="c-zu">図番</th><th class="c-go">号<br>機</th><th class="c-spec">仕様</th>'
    +'<th class="c-ship">最新<br>出荷日</th><th class="c-info">情報①</th><th class="c-dest">出荷先</th>'
    +'</tr></thead>';

  var body='';
  for(var pi=0; pi<pages.length; pi++){
    var pg=pages[pi];
    var last=(pi===pages.length-1);
    var cls='page'+(last?'':' brk');
    var tbodies='';
    for(var g=0; g<pg.length; g++){
      var grp=pg[g];
      var trs='';
      for(var k=0;k<grp.length;k++){
        var x=grp[k];
        var rowcls=[]; if(x.is13) rowcls.push('r13'); if(k===0) rowcls.push('gtop'); if(x.chg) rowcls.push('chg');
        // 出荷日が変わった行は「旧日付」を小さめの別行で注記する（1行に→でつなぐと折返し位置が乱れて読みにくいため）
        var prevLine = x.prevShip ? '<div class="dprev">(旧'+fmtJ_(x.prevShip)+')</div>' : '';
        var dcell = (k===0)
          ? '<div class="d1">'+fmtJ_(x.ship)+'</div>'+prevLine
          : '<div class="dc">'+fmtJ_(x.ship)+'</div>'+prevLine;
        trs+='<tr class="'+rowcls.join(' ')+'">'
          +'<td class="c-insp">'+esc_(x.insp)+'</td>'
          +'<td class="c-kiki">'+esc_(x.kiki)+'</td>'
          +'<td class="c-kishu">'+esc_(x.kishu)+'</td>'
          +'<td class="c-zu">'+esc_(x.zu)+'</td>'
          +'<td class="c-go">'+(x.painted ? '<span class="maru">'+esc_(x.go)+'</span>' : esc_(x.go))+'</td>'
          +'<td class="c-spec">'+esc_(x.spec)+'</td>'
          +'<td class="c-ship">'+dcell+'</td>'
          +'<td class="c-info">'+esc_(x.info)+'</td>'
          +'<td class="c-dest">'+esc_(x.dest)+'</td>'
          +'</tr>';
      }
      // 1日ごとの出荷本数の内訳と合計（1行=1本）。グループと同じ<tbody>に入れて一緒に改ページさせる。
      var sum = daySummary_(grp);
      trs+='<tr class="gsum"><td colspan="9">'+fmtJ_(grp[0].ship)+'　'+esc_(sum.items)
          +'<span class="gtot">合計 '+sum.total+'本</span></td></tr>';
      // 出荷日グループごとに<tbody>を分け、そのグループだけpage-break-inside:avoidする。
      // ページ全体をavoid指定すると、行の折り返しで見積もり行数(ROWS_PER_PAGE)を実際の高さが
      // わずかに超えた場合に、印刷エンジンが同一出荷日の途中で強制的にページを割ってしまう
      // （最後の1行だけ次ページに孤立する等）不具合があったため、分断禁止の単位をグループへ
      // 縮小し、はみ出しても頁またぎはグループの境界でのみ起きるようにする。
      tbodies+='<tbody class="grp">'+trs+'</tbody>';
    }
    body+='<div class="'+cls+'"><div class="title">アーム機種別出荷明細</div>'
        +'<div class="sub">出荷日 '+esc_(rng)+'（直近1ヶ月）'+(PDF_MARU ? '　号機の○＝塗装済み（aming の記録）' : '')+'</div>'
        +'<table>'+thead+tbodies+'</table></div>';
  }
  // aming 11/19（ユーザー：出荷明細で変更があった号機の一覧を入れてほしい。号機が変わったり、仕様が変わって図番が変わったりする）
  // 前回のPDFから「同じアーム（建機号機、無ければ注文番号が同じ）なのに号機・図番が変わった」ものを1枚目に一覧で出す
  if (idChanges && idChanges.length) {
    var ctr = idChanges.map(function(c){
      return '<tr><td>'+esc_(c.kind)+'</td><td>'+esc_(c.oldZu)+' <b>'+esc_(c.oldGo)+'</b></td><td>→</td><td>'+esc_(c.zu)+' <b>'+esc_(c.go)+'</b></td>'
        +'<td>'+esc_(c.by)+'</td><td>'+esc_(fmtJ_(c.ship))+'</td><td>'+esc_(c.dest)+'</td></tr>';
    }).join('');
    body = '<div class="page brk"><div class="title">号機・図番の変更（前回のPDFから）</div>'
      +'<div class="sub">'+idChanges.length+'件　同じ建機号機（無ければ注文番号）で、号機や図番が変わったもの。刻印・塗装の記録と照らし合わせてください</div>'
      +'<table class="chgt"><thead><tr><th style="width:24mm">変更</th><th style="width:40mm">前</th><th style="width:6mm"></th><th style="width:40mm">今</th>'
      +'<th style="width:32mm">建機号機／注文番号</th><th style="width:20mm">出荷日</th><th>出荷先</th></tr></thead><tbody>'+ctr+'</tbody></table></div>' + body;
  }
  css += '.chgt td{font-size:9.5pt;padding:3px 4px;color:#d90000}.chgt td b{font-size:10.5pt}';
  return '<!doctype html><html lang="ja"><head><meta charset="utf-8"><style>'+css+'</style></head><body>'+body+'</body></html>';
}


// ==== 対象ファイル解決 ====

/**
 * SRC_FOLDER_ID配下からNAME_KEYWORDを含む最新の.xlsmを探す。
 * ファイル名から日付が読み取れる場合はその日付が最新のものを、
 * 1件も読み取れない場合は更新日時が最新のものにフォールバックする
 * (命名規則がずれても「対象ファイルなし」で無言停止しないようにするため)。
 */
function resolveSource_(){
  var folder=DriveApp.getFolderById(SRC_FOLDER_ID);
  var it=folder.getFiles(), best=null, bestKey=-1, candidates=[];
  while(it.hasNext()){
    var f=it.next(), name=f.getName();
    if(name.indexOf(NAME_KEYWORD)<0) continue;
    if(name.toLowerCase().slice(-5)!=='.xlsm') continue;
    candidates.push(f);
    var k=dateKeyFromName_(name);
    if(k>bestKey){ bestKey=k; best=f; }
  }
  if(best) return { file: best, viaFallback: false };
  if(candidates.length>0){
    candidates.sort(function(a,b){ return b.getLastUpdated().getTime() - a.getLastUpdated().getTime(); });
    Logger.log('警告: ファイル名から日付を判定できないため、更新日時で最新の「'+candidates[0].getName()+'」を使用します');
    return { file: candidates[0], viaFallback: true };
  }
  return { file: null, viaFallback: false };
}

// aming：号機の○（塗装済み）を付けるか。11/4 ユーザー：○は無くして
var PDF_MARU = false;
/** aming：塗装済みのキー（図番_号機）。工程記録の塗装完了・塗装後修正完了・出荷か、タップの記録 */
function armPaintedKeys_(){
  // 刻印の写真がアプリにあるアームだけ○（11/3 ユーザー：刻印の写真が無いものは塗ってない。写真なしの手入力の記録では○にしない）
  // Excelの日付は予定なので○にしない（10/27 ユーザー：アプリで記録した物だけ）
  return photoKeys_();
}
/** aming：変更チェック用。元ファイル＋塗装済みの顔ぶれ（○が増えたら作り直す） */
function pdfSignature_(f){
  if (!PDF_MARU) return sourceSignature_(f);
  var keys = Object.keys(armPaintedKeys_()).sort().join(',');
  var h = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, keys).map(function(b){ return ((b + 256) % 256).toString(16); }).join('');
  return sourceSignature_(f) + '#' + h;
}
function writeSnapshotFile_(name, obj){
  var folder = DriveApp.getFolderById(OUT_FOLDER_ID);
  var ex = folder.getFilesByName(name);
  while(ex.hasNext()) ex.next().setTrashed(true);
  folder.createFile(name, JSON.stringify(obj), MimeType.PLAIN_TEXT);
}
function sourceSignature_(f){
  return f.getId() + '::' + f.getLastUpdated().getTime();
}

function saveSourceSignature_(f){
  PropertiesService.getScriptProperties().setProperty(LAST_SOURCE_KEY, pdfSignature_(f));
}

/** 対象ファイルが見つからない時、1日1回までメール通知する(トリガーが連続で無言失敗しないように) */
function notifySourceNotFound_(){
  var props = PropertiesService.getScriptProperties();
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  if(props.getProperty(LAST_NOTIFY_KEY) === today) return;
  try{
    MailApp.sendEmail(NOTIFY_EMAIL,
      '【アーム出荷明細PDF】対象ファイルが見つかりません',
      '「'+NAME_KEYWORD+'」を含む.xlsmファイルが下記フォルダに見つからないため、\n' +
      'アーム機種別出荷明細PDFを生成できませんでした。\n\n' +
      'フォルダ: https://drive.google.com/drive/folders/'+SRC_FOLDER_ID+'\n\n' +
      '(このメールは1日1回までの通知です)');
    props.setProperty(LAST_NOTIFY_KEY, today);
  }catch(e){
    Logger.log('通知メール送信に失敗: '+e.message);
  }
}


// ==== ヘルパ ====
/**
 * 1日分の出荷本数の内訳。出荷先があゆみ・本間・東条ならその出荷先で数える
 * （13tonの行でも出荷先を優先。例:13tonを東条へ出す場合は「東条」）。
 * それ以外は、13ton(黄色の行)→「13トン」、白い行で正和→「ライン」、残りは「その他」。
 * 0本の項目は出さない。{items: 内訳の文字列, total: 合計本数} を返す。
 */
function daySummary_(grp){
  var c = { line:0, ayumi:0, honma:0, tojo:0, t13:0, other:0 };
  for(var i=0;i<grp.length;i++){
    var x = grp[i], d = String(x.dest).trim();
    if(d==='あゆみ') c.ayumi++;
    else if(d==='本間') c.honma++;
    else if(d==='東条') c.tojo++;
    else if(x.is13) c.t13++;
    else if(d==='正和') c.line++;
    else c.other++;
  }
  var items = [['あゆみ',c.ayumi],['本間',c.honma],['東条',c.tojo],['その他',c.other],['ライン',c.line],['13トン',c.t13]];
  var parts = [];
  for(var k=0;k<items.length;k++){ if(items[k][1]>0) parts.push(items[k][0]+' '+items[k][1]+'本'); }
  return { items: parts.join('　'), total: grp.length };
}
/** DEST_ORDERでの並び順。無い出荷先は末尾に回す。 */
function destRank_(dest){
  var i = DEST_ORDER.indexOf(dest);
  return (i>=0) ? i : DEST_ORDER.length;
}
function dateKeyFromName_(name){
  var m=hankakuName_(name).match(/\((\d{2})年(\d{1,2})月(\d{1,2})日\)/);
  if(!m) return -1;
  return (2000+parseInt(m[1],10))*10000+parseInt(m[2],10)*100+parseInt(m[3],10);
}
/** 日程表変更ファイル名の「(25年9月16日)」部分から「9/16」を取り出す。無ければnull。 */
function srcDateTag_(name){
  var m=hankakuName_(name).match(/\((\d{2})年(\d{1,2})月(\d{1,2})日\)/);
  if(!m) return null;
  return parseInt(m[2],10)+'/'+parseInt(m[3],10);
}
function midnight_(d){ return new Date(d.getFullYear(),d.getMonth(),d.getDate()); }
function fmtJ_(d){ return (d.getMonth()+1)+'月'+d.getDate()+'日'; }
function mdOrStr_(v){ if(v instanceof Date) return (v.getMonth()+1)+'/'+v.getDate(); return v==null?'':String(v); }
function strv_(v){ return v==null?'':String(v); }
function numi_(v){
  if(v==null||v==='') return '';
  if(typeof v==='number') return (v===Math.floor(v))?String(Math.floor(v)):String(v);
  return String(v);
}
function esc_(t){
  return String(t==null?'':t)
    .replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
function safeRemove_(id){ try{ Drive.Files.remove(id); }catch(e){ try{ DriveApp.getFileById(id).setTrashed(true);}catch(e2){} } }

// ==== 前回との差分（変更行の赤字表示） ====

/** 図番＋号機で同一出荷物とみなすためのキー。 */
function snapshotKey_(zu, go){ return zu+'||'+go; }

/**
 * 号機・図番の変更を見つける（aming 11/19）。前回のスナップショットと今回の行を、建機号機（YC14022016 のような本物の号機だけ）
 * →無ければ注文番号で突き合わせ、図番か号機が違えば一覧に入れる。どちらも同じ値が複数あるものは使わない（単品出荷などで取り違えないように）。
 * 例（11/12→11/16 版）：建機号機 YC14022016 が LC12B10249F1 445 → LC12B10246F1 445、注文番号 A5000018643300170002 が 445 → 457
 */
function idChanges_(rows, prevMap){
  if(!prevMap) return [];
  var okKenki = function(v){ return /^[A-Z]{2}\d{6,}$/.test(String(v||'')); };
  var okOrder = function(v){ v = String(v||''); return v.length >= 8 && v !== '0'; };
  var uniq = function(list, f, ok){ var m={}, dup={}; list.forEach(function(o){ var k=f(o); if(!ok(k)) return; if(m[k]) dup[k]=1; else m[k]=o; }); Object.keys(dup).forEach(function(k){ delete m[k]; }); return m; };
  var prevList = Object.keys(prevMap).map(function(k){ var o=prevMap[k], p=k.split('||'); return {zu:o.zu||p[0], go:o.go||p[1], kenki:o.kenki, order:o.order}; });
  var pK = uniq(prevList, function(o){return o.kenki;}, okKenki), pO = uniq(prevList, function(o){return o.order;}, okOrder);
  var cK = uniq(rows, function(o){return o.kenki;}, okKenki), cO = uniq(rows, function(o){return o.order;}, okOrder);
  var out=[], seen={}, num = function(v){ return /^\d+$/.test(String(v)); };
  rows.forEach(function(x){
    if(!num(x.go)) return; // 号機が「仮」などはまだ決まっていないので出さない
    var p=null, by='';
    if(okKenki(x.kenki) && cK[x.kenki] && pK[x.kenki]){ p=pK[x.kenki]; by=x.kenki; }
    else if(okOrder(x.order) && cO[x.order] && pO[x.order]){ p=pO[x.order]; by=x.order; }
    if(!p || !num(p.go) || (p.zu===x.zu && String(p.go)===String(x.go))) return;
    var k = x.zu+'_'+x.go; if(seen[k]) return; seen[k]=1;
    var kind = p.zu!==x.zu && String(p.go)!==String(x.go) ? '図番・号機' : (p.zu!==x.zu ? '図番' : '号機');
    out.push({kind:kind, oldZu:p.zu, oldGo:String(p.go), zu:x.zu, go:String(x.go), by:by, ship:x.ship, dest:x.dest});
  });
  out.sort(function(a,b){ return a.ship.getTime()-b.ship.getTime(); });
  return out;
}

/**
 * 前回生成時の内容と比較し、変更があった行・新規行に x.chg=true を立てる（赤字用、1回だけ光る）。
 * 出荷日については別に、最初に見つけた時点の日付(origShip)とも比較し、ズレていれば
 * x.prevShip に元の日付(Date)を入れる（表示用）。こちらはorigShipに一致するまでは
 * 赤字かどうかに関わらずずっと表示され続ける（黒字の行にも旧日付の注記が出る）。
 * prevMapがnull（＝比較対象となる前回スナップショットがまだ存在しない）の場合は、
 * 比較のしようがないので今回分は基準点として扱い、どの行も赤字にしない。
 *
 * 検査完了日(insp)は比較対象に含めない。検査が進むたびに空欄→日付へと
 * ほぼ毎日大量の行で自然に埋まっていく項目なので、これを含めると「本当に
 * 注意すべき変更」が埋もれてページの大半が赤字になってしまうため。
 */
function markChanges_(rows, prevMap){
  var noBaseline = (prevMap===null);
  for(var i=0;i<rows.length;i++){
    var x = rows[i];
    if(noBaseline){ x.chg=false; x.prevShip=null; continue; }
    var prev = prevMap[snapshotKey_(x.zu, x.go)];
    if(!prev){ x.chg=true; x.prevShip=null; continue; }
    var shipMs = x.ship.getTime();
    x.chg = (prev.kiki!==x.kiki || prev.kishu!==x.kishu ||
             prev.spec!==x.spec || prev.ship!==shipMs ||
             prev.info!==x.info || prev.dest!==x.dest || prev.is13!==x.is13);
    x.prevShip = (prev.origShip!==shipMs) ? new Date(prev.origShip) : null;
  }
}

/**
 * 今回生成分をスナップショットとして保存し、次回の比較に使う。
 * origShip（最初に見つけた時点の出荷日）は前回のスナップショットにあればそのまま
 * 引き継ぎ、今回上書きしない。新規の出荷物だけ今回の出荷日を基準にする。
 */
function saveSnapshot_(rows, prevMap){
  try{
    var map={};
    for(var i=0;i<rows.length;i++){
      var x=rows[i];
      var key = snapshotKey_(x.zu,x.go);
      var prev = prevMap && prevMap[key];
      var origShip = (prev && prev.origShip!=null) ? prev.origShip : x.ship.getTime();
      map[key] = { origShip:origShip, kiki:x.kiki, kishu:x.kishu,
        spec:x.spec, ship:x.ship.getTime(), info:x.info, dest:x.dest, is13:x.is13,
        zu:x.zu, go:x.go, kenki:x.kenki, order:x.order };
    }
    writeSnapshotFile_(SNAPSHOT_FILE_NAME, map);
  }catch(e){
    Logger.log('スナップショットの保存に失敗: '+e.message);
  }
}

/**
 * 前回生成時のスナップショットを読み込む。
 * ファイルが無い（初回実行など）・読込に失敗した場合はnullを返す
 * ＝比較対象が無いので今回は赤字を出さず基準点にする、とmarkChanges_側で扱う。
 */
function loadSnapshot_(name){
  try{
    var folder = DriveApp.getFolderById(OUT_FOLDER_ID);
    var it = folder.getFilesByName(name || SNAPSHOT_FILE_NAME);
    if(!it.hasNext()) return null;
    return JSON.parse(it.next().getBlob().getDataAsString('UTF-8'));
  }catch(e){
    Logger.log('スナップショットの読込に失敗: '+e.message);
    return null;
  }
}

/**
 * クラッシュ(GASのINTERNALエンジンエラー等)でfinallyが実行されず
 * tmp_arm_srcが残ってしまった場合の掃除。実行中の他インスタンスを誤って
 * 消さないよう、作成から10分以上経過したものだけ対象にする。
 */
function cleanupStaleTempFiles_(){
  try{
    var it = DriveApp.searchFiles("title = 'tmp_arm_src' and trashed = false");
    var cutoff = Date.now() - 10*60*1000;
    while(it.hasNext()){
      var f = it.next();
      if(f.getDateCreated().getTime() < cutoff){
        try{ Drive.Files.remove(f.getId()); }catch(e){ try{ f.setTrashed(true); }catch(e2){} }
      }
    }
  }catch(e){
    Logger.log('一時ファイルの掃除に失敗: '+e.message);
  }
}

function installPdfTrigger(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    var fn = t.getHandlerFunction();
    if(fn==='generateArmPDF' || fn==='checkAndGenerateArmPDF') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkAndGenerateArmPDF').timeBased().everyMinutes(POLL_INTERVAL_MINUTES).create();
  Logger.log(POLL_INTERVAL_MINUTES+'分おきに更新チェックする自動実行トリガーを設置しました。'+
             '対象ファイルが実際に更新された時だけPDFを再生成します。');
}

/** 無条件に起こす。generateArmPDF と同じ処理を、結果を返せる形にしたもの。 */
function armRun_() {
  var t0 = Date.now();
  var res = resolveSource_();
  if (!res.file) {
    notifySourceNotFound_();
    return {
      結果: '起こせず',
      仔細: '「' + NAME_KEYWORD + '」を含む .xlsm が読み込み元フォルダに見当たりませぬ',
      読み込み元: 'https://drive.google.com/drive/folders/' + SRC_FOLDER_ID
    };
  }
  var ok = generateArmPDF_core_(res.file);
  if (ok) saveSourceSignature_(res.file);
  return armReport_(res, ok, t0);
}

/** 元ファイルに変更が無ければ起こさぬ。checkAndGenerateArmPDF と同じ判断。 */
function armCheck_() {
  var t0 = Date.now();
  var res = resolveSource_();
  if (!res.file) {
    notifySourceNotFound_();
    return { 結果: '起こせず', 仔細: '元ファイルが見当たりませぬ' };
  }
  var sig = pdfSignature_(res.file);
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(LAST_SOURCE_KEY) === sig) {
    return {
      結果: '起こさず',
      仔細: '元ファイル「' + res.file.getName() + '」に変更がござらぬゆえ、前の物のままにて',
      今ある物: armPdfLine_(newestArmPdf_())
    };
  }
  var ok = generateArmPDF_core_(res.file);
  if (ok) props.setProperty(LAST_SOURCE_KEY, sig);
  return armReport_(res, ok, t0);
}

/** 起こした後の報せを組む。出来上がりは保存先の最も新しいPDFから拾う。 */
function armReport_(res, ok, t0) {
  var pdf = ok ? newestArmPdf_() : null;
  var rep = {
    結果: ok ? '起こしましてござる' : PDF_BAD_ || '該当のデータが無いゆえ起こしませなんだ',
    元ファイル: res.file.getName(),
    出来上がり: pdf ? pdf.getName() : '(なし)',
    置き場: pdf ? pdf.getUrl() : '',
    かかった時: ((Date.now() - t0) / 1000).toFixed(1) + '秒'
  };
  // ファイル名から日付が読めず、更新日時で選んだ時は黙っておらぬ。
  if (res.viaFallback) rep.断り = 'ファイル名から日付が読めず、更新の最も新しい物を使い申した';
  return rep;
}

/** 保存先で最も新しいアーム出荷明細PDFを拾う。無ければ null。 */
function newestArmPdf_() {
  try {
    var it = DriveApp.getFolderById(OUT_FOLDER_ID).getFiles(), best = null;
    while (it.hasNext()) {
      var f = it.next(), n = f.getName();
      if (n.indexOf('アーム出荷明細') !== 0) continue;
      if (n.toLowerCase().slice(-4) !== '.pdf') continue;
      if (!best || f.getDateCreated().getTime() > best.getDateCreated().getTime()) best = f;
    }
    return best;
  } catch (e) {
    return null;
  }
}

function armPdfLine_(f) {
  return f ? (f.getName() + ' / ' + f.getUrl()) : '(なし)';
}

/* ===== aming の画面から ===== */
/** 最新の出荷明細PDF {name, url, at} */
function apiArmPdf() {
  const f = newestArmPdf_();
  return f ? {name: f.getName(), url: f.getUrl(), at: Utilities.formatDate(f.getDateCreated(), TZ, 'yyyy/MM/dd HH:mm')} : null;
}
/** 今すぐ作る（元ファイルが変わっていなくても作り直す） */
function apiArmPdfMake() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { const r = armRun_(); return {report: r, pdf: apiArmPdf()}; } finally { lock.releaseLock(); }
}
