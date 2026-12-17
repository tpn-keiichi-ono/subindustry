/**
 * 統合版を、「INDEX_会議資料」に貼ってあるリンク先の資料（PDF）からまとめる（2026/12/17）。
 *
 * MTG_OPTIONS.combined.source が 'links' のとき（既定）、統合版・統合版の報告案件版は、各サブインダストリーのページをシートの値から作り直さず、
 * インデックスのその会議日の「会議資料」のセルのリンク先のファイル（手で直して差し替えた資料も）をそのままつなげる。
 * 前のページ（表紙・目次・全サブインダストリーの状況・計画に対する積み上げ）は今までどおりシートの値から作り、目次のページ番号は、つなげた資料の
 * ページの数で決める。'build' にすると前の版（各サブインダストリーのページをシートの値から作り直す）。
 *
 * PDF をつなげるのは pdf-lib（MIT License。combined.pdfLibUrl から読む）。pdf-lib は Promise で動くので、つなげる手順は
 * async の関数（mtgCombinedMergeFinish_）で、続きのトリガー（continueBusinessMtgSummaries）の中で動かす。
 */

/**
 * インデックス（INDEX_会議資料）の、サブインダストリー name・会議日 meeting の「会議資料」のセルのリンク先のファイル。
 * {fileId, url, name: ファイル名} か {error: 理由}。読むだけ（行・列が無くても足さない）
 */
function mtgIndexDocFile_(ss, name, meeting) {
  const o = MTG_OPTIONS.index;
  const sheet = ss.getSheetByName(o.sheet);
  if (!sheet) return {error: '「' + o.sheet + '」シートが無い'};
  const layout = mtgIndexLayout_(sheet);
  if (!layout) return {error: '「' + o.sheet + '」シートの見出しが読めない'};
  let row = 0;
  let col = 0;
  if (layout.matrix) {
    row = layout.rows[name] || 0;
    const m = mtgIndexMatrixMeeting_(layout, meeting, o.kind);
    col = m ? m.doc : 0;
  } else {
    col = layout.columns[name] || 0;
    const kinds = mtgIndexKinds_(o.kind);
    const last = sheet.getLastRow();
    const lines = last > 1 ? sheet.getRange(2, 1, last - 1, Math.max(layout.date, layout.kind || 1)).getValues() : [];
    const at = lines.findIndex(line => mtgIndexDate_(line[layout.date - 1]) === meeting &&
      (!layout.kind || !String(line[layout.kind - 1] || '').trim() || kinds.indexOf(String(line[layout.kind - 1]).trim()) >= 0));
    row = at >= 0 ? at + 2 : 0;
  }
  if (!row || !col) return {error: '「' + o.sheet + '」に、' + mtgShortDate_(meeting) + ' の会議資料のセルが無い'};
  const url = mtgCellLinkUrl_(ss, sheet, row, col);
  if (!url) return {error: '「' + o.sheet + '」の ' + mtgShortDate_(meeting) + ' の会議資料のセルにリンクが無い'};
  const fileId = mtgDriveFileId_(url);
  if (!fileId) return {error: 'リンクが Google ドライブのファイルではない（' + url + '）'};
  try {
    const file = DriveApp.getFileById(fileId);
    const type = file.getMimeType();
    if (type !== MimeType.PDF && type !== MimeType.GOOGLE_SLIDES) return {error: 'リンク先が PDF ではない（' + file.getName() + '）'};
    return {fileId, url, name: file.getName()};
  } catch (error) {
    return {error: 'リンク先のファイルを開けない（' + (error && error.message || error) + '）'};
  }
}

/** セル（row, col。1 から）のリンクの URL（スマートチップ・セルのリンク・一部の文字のリンク・=HYPERLINK・文字の中の URL）。無ければ '' */
function mtgCellLinkUrl_(ss, sheet, row, col) {
  // スマートチップ（ファイルのチップ）は SpreadsheetApp では読めないことがあるので、Sheets API で読む
  try {
    if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets) {
      const a1 = "'" + sheet.getName().replace(/'/g, "''") + "'!" + sheet.getRange(row, col).getA1Notation();
      const got = Sheets.Spreadsheets.get(ss.getId(), {ranges: [a1],
        fields: 'sheets/data/rowData/values(hyperlink,chipRuns/chip/richLinkProperties/uri,textFormatRuns/format/link/uri)'});
      const value = (((((got.sheets || [])[0] || {}).data || [])[0] || {}).rowData || [])[0];
      const v = value && (value.values || [])[0];
      if (v) {
        const urls = (v.chipRuns || []).map(run => run.chip && run.chip.richLinkProperties && run.chip.richLinkProperties.uri)
          .concat([v.hyperlink], (v.textFormatRuns || []).map(run => run.format && run.format.link && run.format.link.uri)).filter(Boolean);
        if (urls.length) return urls[0];
      }
    }
  } catch (error) {
    console.warn('インデックスのリンクを Sheets API で読めませんでした（SpreadsheetApp で読みます）：' + (error && error.message || error));
  }
  const links = mtgCellLinks_(sheet.getRange(row, col))[0] || [];
  return links[0] || '';
}

/** Google ドライブのファイルの URL から、ファイルの ID（読めなければ ''） */
function mtgDriveFileId_(url) {
  const m = /\/d\/([-\w]{4,})/.exec(String(url || '')) || /[?&]id=([-\w]{4,})/.exec(String(url || ''));
  return m ? m[1] : '';
}

/** リンク先のファイル（fileId）の PDF（Google スライドなら PDF にしたもの） */
function mtgLinkedPdfBlob_(fileId) {
  const file = DriveApp.getFileById(fileId);
  return file.getMimeType() === MimeType.PDF ? file.getBlob() : file.getAs(MimeType.PDF);
}

/**
 * pdf-lib（combined.pdfLibUrl）を読み込む（1回の実行で1回だけ）。Apps Script には setTimeout が無いので、pdf-lib の中の
 * setTimeout を、待ってから続ける形に置き換えてから読み込む
 */
function mtgPdfLib_() {
  if (typeof PDFLib !== 'undefined') return PDFLib;
  if (globalThis.PDFLib) return globalThis.PDFLib;
  const code = UrlFetchApp.fetch(MTG_OPTIONS.combined.pdfLibUrl).getContentText()
    .replace(/setTimeout\(.*?,.*?(\d*?)\)/g, 'Utilities.sleep($1);return t();');
  (0, eval)(code);   // 全体の場所で読み込む（PDFLib ができる）
  if (!globalThis.PDFLib) throw new Error('PDF をつなげる部品（pdf-lib）を読み込めませんでした');
  return globalThis.PDFLib;
}

/** バイト列（Uint8Array）を、Apps Script の Blob にする */
function mtgBytesBlob_(bytes, name) {
  const out = new Array(bytes.length);
  for (let i = 0; i < bytes.length; i++) out[i] = bytes[i] > 127 ? bytes[i] - 256 : bytes[i];
  return Utilities.newBlob(out, MimeType.PDF, name);
}

/** Blob のバイト列（Uint8Array） */
function mtgBlobBytes_(blob) {
  const raw = blob.getBytes();
  const out = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) out[i] = raw[i] & 255;
  return out;
}

/**
 * 統合版（リンク先の資料をつなげる形）を仕上げる：各リンク先の PDF のページの数から目次のページ番号を決め、前のページ（表紙・目次・状況・計画）を
 * Google スライドで作って PDF にし、前のページ → 各サブインダストリーの資料（シートの順）の順に1つの PDF につなげる。目次の名前・ページ番号には、
 * つなげた PDF の中のページへのリンクを付ける。保存（上書き）・会議のフォルダへの格納・インデックスへの記入は、作り直す形と同じ。
 * job.items = [{name, lite, fileId}]（mtgCombinedRun_ が入れる）。戻り値は true（終わった）の Promise
 */
async function mtgCombinedMergeFinish_(job, folder, fileName) {
  const o = MTG_OPTIONS;
  const P = mtgPdfLib_();
  const timer = mschTimer_('統合版の仕上げ（リンク先の資料をつなげる）', true);
  // 各サブインダストリーの資料（リンク先の PDF）を読み、ページの数を決める
  const docs = [];
  for (const item of job.items) {
    const doc = await P.PDFDocument.load(mtgBlobBytes_(mtgLinkedPdfBlob_(item.fileId)), {ignoreEncryption: true});
    docs.push(doc);
  }
  timer.lap('リンク先の資料を読む（' + docs.length + '件）');
  let page = mtgCombinedFrontCount_();
  job.items.forEach((item, i) => {
    item.start = page + 1;
    item.pages = docs[i].getPageCount();
    page += item.pages;
  });
  job.page = page;
  // 前のページ（表紙・目次・状況・計画）を Google スライドで作り、PDF にする（一時のファイル。つなげたら消す）
  const sections = job.items.map(item => ({summary: item.lite, start: item.start}));
  const front = mtgCombinedFront_(sections, job.meeting, true, new Date(job.now));
  const temp = fileName + '_前のページ';
  const deck = mtgDeckStart_(temp, folder);
  let frontPdf;
  try {
    mtgDeckAdd_(deck, front, 0);
    const out = mtgDeckFinish_(deck, temp, folder, null);
    frontPdf = out.pdf;
    if (out.pptx) out.pptx.setTrashed(true);
  } catch (error) {
    mtgDeckDiscard_(deck);
    throw error;
  }
  const frontDoc = await P.PDFDocument.load(mtgBlobBytes_(frontPdf.getBlob()), {ignoreEncryption: true});
  frontPdf.setTrashed(true);
  timer.lap('表紙・目次・状況のページ');
  // つなげる（前のページ → 各サブインダストリーの資料）
  const merged = await P.PDFDocument.create();
  for (const doc of [frontDoc].concat(docs)) {
    const pages = await merged.copyPages(doc, doc.getPageIndices());
    pages.forEach(p => merged.addPage(p));
  }
  mtgPdfTocLinks_(P, merged, front);
  const blob = mtgBytesBlob_(await merged.save(), fileName + '.pdf');
  timer.lap('つなげて PDF にする（' + merged.getPageCount() + 'ページ）');
  // 保存（上書きなら、前の資料の中身を書き換える）
  const existing = job.overwrite ? mtgExistingPdf_(fileName, o.combined.name, job.meeting, true, folder) : null;
  let pdf = null;
  if (existing) {
    const written = mtgOverwriteFile_(existing, blob);
    if (written.error) console.warn('統合版：前の資料に上書きできなかったので、新しいファイルに作りました（' + written.error + '）');
    else pdf = existing;
  }
  const overwritten = !!pdf;
  if (!pdf) pdf = folder.createFile(blob);
  const result = {name: o.combined.name, file: pdf, pages: job.page, overwritten, variant: job.variant || '', merged: true};
  const stored = mtgStoreToMeetingFolder_(o.combined.name, job.meeting, pdf);
  if (stored.error) result.storeError = stored.error;
  else {
    result.stored = stored;
    result.index = mtgWriteIndex_(o.combined.name, job.meeting, stored);
  }
  job.result = mtgCombinedPlain_(result);
  job.deck = null;
  return true;
}

/**
 * つなげた PDF（doc）の目次のページに、各項目（名前・ページ番号の部品。link にページの番号（0 から））からそのページへのリンクを付ける。
 * 前のページの PDF にあったリンク（つなげると飛び先が無くなる）は消して付け直す。front は前のページのスライド（2枚目が目次）
 */
function mtgPdfTocLinks_(P, doc, front) {
  const toc = front.findIndex(slide => slide.title === MTG_TITLES.contents);
  if (toc < 0 || toc >= doc.getPageCount()) return;
  const page = doc.getPage(toc);
  const scale = page.getWidth() / MTG_SLIDE.width;
  const height = page.getHeight();
  const annots = [];
  front[toc].elements.forEach(el => {
    if (el.link == null || el.link < 0 || el.link >= doc.getPageCount()) return;
    const rect = [el.x * scale, height - (el.y + el.h) * scale, (el.x + el.w) * scale, height - el.y * scale];
    annots.push(doc.context.register(doc.context.obj({Type: 'Annot', Subtype: 'Link', Rect: rect, Border: [0, 0, 0],
      Dest: [doc.getPage(el.link).ref, 'Fit']})));
  });
  page.node.set(P.PDFName.of('Annots'), doc.context.obj(annots));
}
