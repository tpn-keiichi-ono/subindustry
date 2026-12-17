/**
 * RX Business Meeting の会議サマリ「報告案件版」（MeetingSummary.gs の会議サマリと同じ作り方で、案件のページだけを変えたもの）。
 *
 * - 数字のページ（表紙・サマリー・計画に対する積み上げ・パイプラインの変化・RXシナリオのポートフォリオ）は、会議サマリと同じ。
 * - 案件のページのうち「期待値上位案件の状況・課題」と Appendix（扉と ①〜③）は入れない。
 *   代わりに、シートの「報告フラグ」（MTG_OPTIONS.columns.reportFlag）にチェックを入れた案件を、1件1枚の「報告案件」のスライド
 *   （見出しは MTG_OPTIONS.report.title「RXシナリオ進捗における報告案件」と番号）にする。
 * - 報告案件のあとに「前回から変化のある案件」（会議サマリと同じ表。Appendix が無いので、上から7件までにせず全件を載せる。mtgMovesSlide_ の all）。
 * - 報告案件のスライドは枠の位置を固定（ひな形として同じ形）にし、中の文章の分量で字の大きさを変える
 *   （右の文章の枠は、枠ごとに文の量と枠の大きさで入るいちばん大きい字（MTG_OPTIONS.report の maxSize（見出しと同じ）から minSize まで）。どの枠も文は省略しない）。
 *
 * 作り方（エディタから実行）：createBusinessMtgReportSummaries()（本番）・previewBusinessMtgReportSummaries()（試作）。
 * 前の関数（createBusinessMtgSummaries()・previewBusinessMtgSummaries()）はそのまま使える。本番は、会議日ごとにどちらか一方で作る
 * （時点コピー・会議日の記録・会議のフォルダ・インデックスは同じものを使うため）。ファイル名には MTG_OPTIONS.report.fileSuffix（「_報告案件版」）が付く。
 */

/** 報告案件版の会議サマリを作る（本番。資料を作る画面を開く。会議日を記録し、時点コピーを保存する） */
function createBusinessMtgReportSummaries() {
  mschOpenRunDialog_('report', true);
}

/** 報告案件版の会議サマリを試しに作る（会議日は記録しない。ファイル名に「_試作」が付く） */
function previewBusinessMtgReportSummaries() {
  mschOpenRunDialog_('report', false);
}

/**
 * 各サブインダストリーのシート（DIFF_RULES の追跡シート）の MTG_OPTIONS.report.flagColumn（AH。2026/12/10 に粗利の列を足すまでは AG）列に、「報告フラグ」の列を足す（エディタから実行。管理者の作業）。
 * 見出しの行（headerRow）に「報告フラグ」と書き（書式は左の列の見出しと同じ）、その下の行をすべてチェックボックスにする（入力規則だけ。値は書かないので、
 * シートの最後の行は変わらない）。何度実行してもよい：もう「報告フラグ」の列があるシートは、チェックボックスを付け直すだけ（AG 以外の列にあれば、そのまま）。
 * 足さないシート：その列に何か書いてある（上書きしない）・その列が追跡範囲（DIFF_RULES の ranges）の中・その左の列まで無い（列を増やすと追跡範囲が変わるため）。
 * 追跡範囲の外なので、チェックしても変更の記録（差分追跡）には残らない。列を増やしたシート（AF列までのシート）は、差分追跡が列の数の変化を
 * 「構成が変わった」として止めるので、足したあとにその場で比較基準を取り直す（diffRebaselineSheet_。列を足すだけなので値は変わらない）。
 * 取り直す前に、まだ記録していない変更（取りこぼし回収の印）があるシートは足さない（取り直すと、その変更が記録されなくなるため）
 */
function addBusinessMtgReportFlagColumn() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const o = MTG_OPTIONS;
  const names = mtgTrackedNames_(ss);
  if (!names.length) throw new Error('追跡しているシート（test.gs の DIFF_RULES）が見つかりません。');
  const ui = mtgUiOrNull_();
  const column = o.report.flagColumn;
  if (ui) {
    const answer = ui.alert(CRED_OPTIONS.menuTitle, '「' + names.join('」「') + '」の ' + column + '列に「' + o.columns.reportFlag +
      '」の列（チェックボックス）を足します。\n' + column + '列に何か書いてあるシートには足しません。よろしいですか？', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;
  }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('ほかの処理（差分追跡など）が実行中です。少し待ってからもう一度お試しください。');
  let lines;
  try {
    lines = names.map(name => '「' + name + '」：' + mtgReportAddFlagColumn_(ss, ss.getSheetByName(name), DIFF_RULES[name], column));
  } finally {
    lock.releaseLock();
  }
  const message = '報告フラグの列\n' + lines.join('\n') + '\n\n営業リーダーが、会議で報告する案件にチェックを入れます。' +
    '報告案件版の資料は createBusinessMtgReportSummaries()（試作は previewBusinessMtgReportSummaries()）で作ります。';
  console.log(message);
  if (ui) ui.alert(CRED_OPTIONS.menuTitle, message, ui.ButtonSet.OK);
  return lines;
}

/** 1つのシートに報告フラグの列を足す（addBusinessMtgReportFlagColumn。ドキュメントロックの中で呼ぶ）。結果の文（足した・付け直した・足さなかった理由） */
function mtgReportAddFlagColumn_(ss, sheet, rule, letter) {
  const o = MTG_OPTIONS;
  const label = o.columns.reportFlag;
  const col = mtgColumnNumber_(letter);
  const headerRow = rule.headerRow;
  const maxRows = sheet.getMaxRows();
  const maxCols = sheet.getMaxColumns();
  const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  const boxes = c => (maxRows > headerRow ? sheet.getRange(headerRow + 1, c, maxRows - headerRow, 1) : null);
  // もう列があれば、チェックボックスを付け直すだけ
  const headers = sheet.getRange(headerRow, 1, 1, maxCols).getDisplayValues()[0];
  const found = mtgColumnIndex_(headers, 'reportFlag');
  if (found >= 0) {
    if (found + 1 !== col) return '「' + label + '」の列は ' + mtgColumnLetter_(found + 1) + '列にあります（そのまま）。';
    const range = boxes(col);
    if (range) range.setDataValidation(checkbox);
    return '「' + label + '」の列は ' + letter + '列にあります（チェックボックスを付け直しました）。';
  }
  // 追跡範囲の中には置かない（チェックのたびに変更の記録が増え、会議サマリの「その他更新」にも出るため）
  const tracked = (rule.ranges || []).filter(a1 => {
    const m = /^\$?([A-Z]*)\$?\d*(?::\$?([A-Z]*)\$?\d*)?$/.exec(String(a1).toUpperCase().trim());
    if (!m) return false;
    const from = m[1] ? mtgColumnNumber_(m[1]) : 1;
    const to = m[2] === undefined ? from : m[2] ? mtgColumnNumber_(m[2]) : Infinity;
    return from <= col && col <= to;
  });
  if (tracked.length) return letter + '列が追跡範囲（' + tracked.join('・') + '）の中のため、足しませんでした（MTG_OPTIONS.report.flagColumn を範囲の外の列にしてください）。';
  // 左の列まで無いシートは、列を増やすと追跡範囲（D3:AG など）が広がって変更の記録の比べ方が変わるので、足さない
  if (maxCols < col - 1) return mtgColumnLetter_(col - 1) + '列まで無いため、足しませんでした（今は ' + mtgColumnLetter_(maxCols) + '列まで）。';
  let rebuilt = false;
  if (maxCols < col) {
    // 差分追跡は列の数（gridColumns）を覚えていて、変わると次の編集で止まるので、列を足したら比較基準を取り直す。
    // まだ記録していない変更があれば、取り直すと記録されなくなるので足さない（数分ごとの取りこぼし回収のあとで、もう一度実行する）
    const saved = diffSavedState_(sheet);
    const tracking = !!(saved && !saved.paused);
    if (tracking && diffPendingSheetIds_(PropertiesService.getDocumentProperties().getProperties()).indexOf(String(sheet.getSheetId())) >= 0) {
      return 'まだ変更の記録に書いていない編集があるため、足しませんでした（数分ごとの取りこぼし回収のあとで、もう一度実行してください）。';
    }
    sheet.insertColumnsAfter(maxCols, col - maxCols);
    if (tracking) {
      diffRebaselineSheet_(ss, sheet.getName());
      rebuilt = true;
    }
  } else {
    // AG列に何か書いてあれば上書きしない
    const values = sheet.getRange(1, col, maxRows, 1).getDisplayValues();
    const used = values.findIndex(v => String(v[0]).trim() !== '');
    if (used >= 0) {
      return letter + '列に値があるため、足しませんでした（' + letter + (used + 1) + '：「' + mtgWrap_(values[used][0], 200, 9, 1)[0] + '」）。' +
        'MTG_OPTIONS.report.flagColumn を空いている列にしてください。';
    }
  }
  const head = sheet.getRange(headerRow, col);
  if (col > 1) sheet.getRange(headerRow, col - 1).copyTo(head, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  head.setValue(label);
  const range = boxes(col);
  if (range) range.setDataValidation(checkbox).setHorizontalAlignment('center');
  sheet.setColumnWidth(col, o.report.flagWidth);
  return letter + '列に「' + label + '」の列を足しました（' + (headerRow + 1) + '行目から下をチェックボックスに' +
    (rebuilt ? '。列が増えたので、変更履歴の比較基準を取り直しました' : '') + '）。';
}

/**
 * 各サブインダストリーのシート（DIFF_RULES の追跡シート）の「期待値調整済想定売上規模（百万）」の列の右に、「粗利（百万）」の列
 * （MTG_OPTIONS.columns.grossProfit）を1列挿入する（エディタから実行。管理者の作業。2026/12/10）。
 * 列は見出しで探す（期待値の列が M列でなくてもよい）。見出しの書式は期待値の列の見出し、2行目から下の書式・入力規則・列の幅は
 * 想定売上（手入力）の列に合わせる。値は入れない（手で入力する）。何度実行してもよい：もう粗利の列があるシートは足さない。
 * 列を足すと追跡範囲の右端（サービスのリクエスト）が1列右に動くので、DIFF_RULES の ranges は D3:AG にしてある（このファイルと一緒に test.gs を貼る）。
 * 足したシートは、その場で変更履歴の比較基準を取り直す（diffRebaselineSheet_。列を足すだけなので値は変わらない）。粗利の列があっても
 * 比較基準が今の DIFF_RULES と合っていなければ取り直す（貼ったあと、列を足す前に止まったときのやり直し）
 */
function addBusinessMtgGrossProfitColumn() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const o = MTG_OPTIONS;
  const names = mtgTrackedNames_(ss);
  if (!names.length) throw new Error('追跡しているシート（test.gs の DIFF_RULES）が見つかりません。');
  const ui = mtgUiOrNull_();
  const label = o.columns.grossProfit;
  const after = String(o.columns.weighted).replace(/\s+/g, '');
  if (ui) {
    const answer = ui.alert(CRED_OPTIONS.menuTitle, '「' + names.join('」「') + '」の「' + after + '」の列の右に、「' + label + '」の列を挿入します。\n' +
      'もう「' + label + '」の列があるシートには足しません。シートを編集している人がいない時間に実行してください。よろしいですか？', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;
  }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('ほかの処理（差分追跡など）が実行中です。少し待ってからもう一度お試しください。');
  let lines;
  try {
    lines = names.map(name => {
      try {
        return '「' + name + '」：' + mtgAddGrossProfitColumn_(ss, ss.getSheetByName(name), DIFF_RULES[name]);
      } catch (error) {
        console.error(error.stack || String(error));
        return '「' + name + '」：止まりました（' + (error && error.message || error) + '）。直してから、もう一度実行してください。';
      }
    });
  } finally {
    lock.releaseLock();
  }
  const message = '粗利の列\n' + lines.join('\n') + '\n\n「' + label + '」に粗利を入力します（百万円）。粗利の変更も変更履歴に残ります（会議サマリなどの資料には、まだ出しません）。';
  console.log(message);
  if (ui) ui.alert(CRED_OPTIONS.menuTitle, message, ui.ButtonSet.OK);
  return lines;
}

/** 1つのシートに粗利の列を挿入する（addBusinessMtgGrossProfitColumn。ドキュメントロックの中で呼ぶ）。結果の文 */
function mtgAddGrossProfitColumn_(ss, sheet, rule) {
  const o = MTG_OPTIONS;
  const label = o.columns.grossProfit;
  const headerRow = rule.headerRow;
  const maxRows = sheet.getMaxRows();
  const headers = sheet.getRange(headerRow, 1, 1, sheet.getMaxColumns()).getDisplayValues()[0];
  const saved = diffSavedState_(sheet);
  // 比較基準を取り直す（追跡を始めていないシートは取り直さない）。まだ記録していない編集があれば、取り直すと記録されなくなるので知らせる
  const rebuild = () => {
    if (!saved) return '';
    const pending = diffPendingSheetIds_(PropertiesService.getDocumentProperties().getProperties()).indexOf(String(sheet.getSheetId())) >= 0;
    diffRebaselineSheet_(ss, sheet.getName());
    return '変更履歴の比較基準を取り直しました' + (pending ? '（まだ記録していなかった編集は、変更履歴に残りません）' : '');
  };
  const found = mtgColumnIndex_(headers, 'grossProfit');
  if (found >= 0) {
    // もう列がある：比較基準が今の DIFF_RULES・列の数と合っていなければ取り直す
    const note = diffSameLayout_(sheet, rule, saved) ? '' : rebuild();
    return '「' + label + '」の列は ' + mtgColumnLetter_(found + 1) + '列にあります（足しませんでした' + (note ? '。' + note : '') + '）。';
  }
  const weighted = mtgColumnIndex_(headers, 'weighted');
  if (weighted < 0) return '「' + String(o.columns.weighted).replace(/\s+/g, '') + '」の見出しが無いため、足しませんでした。';
  const amount = mtgColumnIndex_(headers, 'amount');
  const col = weighted + 2;   // 挿入する列（期待値の列の右）
  sheet.insertColumnAfter(weighted + 1);
  // 見出し：期待値の列の見出しの書式で「粗利（百万）」
  const head = sheet.getRange(headerRow, col);
  sheet.getRange(headerRow, weighted + 1).copyTo(head, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  head.setValue(label);
  // 見出しより上の行（シートの名前の行など）・下の行：想定売上（手入力）の列の書式・入力規則（無ければ期待値の列の書式）
  const source = amount >= 0 ? (amount < col - 1 ? amount + 1 : amount + 2) : weighted + 1;
  if (maxRows > headerRow) {
    const from = sheet.getRange(headerRow + 1, source, maxRows - headerRow, 1);
    const to = sheet.getRange(headerRow + 1, col, maxRows - headerRow, 1);
    from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    from.copyTo(to, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  }
  if (typeof sheet.getColumnWidth === 'function') sheet.setColumnWidth(col, sheet.getColumnWidth(source));
  const note = rebuild();
  return mtgColumnLetter_(col) + '列に「' + label + '」の列を足しました' + (note ? '（' + note + '）' : '') + '。';
}

/** 列の文字（AG）→ 番号（33） */
function mtgColumnNumber_(letters) {
  return String(letters).toUpperCase().split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
}

/** 列の番号（33）→ 文字（AG） */
function mtgColumnLetter_(n) {
  let out = '';
  for (let v = n; v > 0; v = Math.floor((v - 1) / 26)) out = String.fromCharCode(65 + (v - 1) % 26) + out;
  return out;
}

/* ---------------- 前回の会議の宿題事項 ---------------- */

/**
 * 前回の会議の宿題事項（MTG_OPTIONS.homework のシートから読む。読むだけ）。meeting は今の会議日（yyyy/MM/dd）。
 * {date: 前回の会議日|null, rows: [{name: サブインダストリー（シートの A列の順。前の名前は今の名前に）, items: [宿題]}], gap: 読めない理由（シート・見出しが無い）}
 */
function mtgHomeworkOf_(ss, name, meeting) {
  const H = MTG_OPTIONS.homework;
  // 読むシート：homework.sheet、無ければ名前が index.sheet（INDEX_会議資料）で始まるシートのうち、「宿題」の列が読めるもの（シートの並びの順）。
  // INDEX_会議資料 が列＝会議日の形（2026/11/19 から）ならそこから読む。行＝会議日の形は「サブインダストリー」の見出しの行が無いので読まずに次へ
  // シートの名前の一覧（Sheets API で読んだ入れ物は持っている一覧。SpreadsheetApp ならシートから。API の呼び出しを増やさない）
  const titles = typeof ss.getSheetNames === 'function' ? ss.getSheetNames() : ss.getSheets().map(sh => sh.getName());
  const names = [H.sheet].concat(titles.filter(t => t !== H.sheet && String(t).indexOf(MTG_OPTIONS.index.sheet) === 0));
  let first = null;
  for (const title of names) {
    const sheet = ss.getSheetByName(title);
    if (!sheet) continue;
    const got = mtgHomeworkRead_(sheet, meeting);
    if (!got.gap) return got;
    if (!first) first = got;
  }
  return first || {date: null, rows: [], gap: '「' + H.sheet + '」シート（または名前が「' + MTG_OPTIONS.index.sheet + '」で始まり、「' + H.column + '」の列があるシート）が無い'};
}

/** 宿題のシート（sheet）を読む（mtgHomeworkOf_）。{date, rows, gap}（見出しの行が無ければ gap） */
function mtgHomeworkRead_(sheet, meeting) {
  const H = MTG_OPTIONS.homework;
  const out = {date: null, rows: [], gap: '', sheet: sheet.getName()};
  const rows = sheet.getLastRow();
  const cols = sheet.getLastColumn();
  if (!rows || !cols) return out;
  const range = sheet.getRange(1, 1, rows, cols);
  const values = range.getValues();
  const shown = range.getDisplayValues();
  const label = r => String(shown[r][0] == null ? '' : shown[r][0]).trim();
  const find = text => shown.findIndex((line, r) => label(r) === text);
  const dateRow = find(H.dateLabel);
  const kindRow = find(H.kindLabel);
  const subRow = find(H.nameLabel);
  if (dateRow < 0 || subRow < 0) {
    return Object.assign(out, {gap: '「' + sheet.getName() + '」シートの A列に「' + H.dateLabel + '」「' + H.nameLabel + '」の見出しが無い'});
  }
  // 列ごとの会議日・会議名（結合したセルは左の列だけに値があるので、右へ引き継ぐ）
  const kinds = mtgIndexKinds_(MTG_OPTIONS.index.kind);
  let date = '';
  let kind = '';
  let best = null;
  for (let c = 1; c < cols; c++) {
    const d = mtgIndexDate_(values[dateRow][c]);
    if (d) {
      date = d;
      kind = '';
    }
    const k = kindRow >= 0 ? String(shown[kindRow][c] || '').trim() : '';
    if (k) kind = k;
    const sub = String(shown[subRow][c] || '').trim();
    if (sub !== H.column || !date || date >= meeting) continue;
    if (kindRow >= 0 && kind && kinds.indexOf(kind) < 0) continue;   // RX Service Meeting などの宿題は使わない
    if (!best || date > best.date) best = {date, col: c};
  }
  if (!best) return out;
  out.date = best.date;
  const resolve = diffSheetNameResolver_();
  // 宿題のセルは改行で1件ずつ（先頭の「・」「①」などは取る。資料では ①② と番号を振る）
  const items = text => String(text == null ? '' : text).split(/\r?\n/)
    .map(line => line.replace(/^\s*(?:[・●○■□\-－*＊]|[\u2460-\u2473]|\(?\d+[).．、）])\s*/, '').trim()).filter(Boolean);
  for (let r = subRow + 1; r < rows; r++) {
    if (!label(r)) continue;
    out.rows.push({name: resolve(label(r)), items: items(shown[r][best.col])});
  }
  return out;
}

/**
 * 前回の宿題事項のスライド（報告案件版。表紙のあと・サマリーの前）：この資料のサブインダストリーの宿題だけを、ページの幅いっぱいの1つの表に
 * （「No.」「指摘事項」。件数が少ないので、字は読みやすい大きさ（リード文と同じ 10.5pt）。1枚に入らなければ 8pt まで小さくし、それでも入らなければ
 * 続きのページに分けて全件を出す）。シートが無ければ「データなし」、宿題が無ければ（シートにこのサブインダストリーの行が無いときも）「該当なし」
 */
function mtgHomeworkSlides_(s) {
  const S = MTG_SLIDE;
  const c = MTG_OPTIONS.colors;
  const H = MTG_OPTIONS.homework;
  const h = s.homework || {date: null, rows: [], gap: ''};
  const title = MTG_TITLES.homework;
  const columns = mtgColumns_([48, S.w - 48], 1);
  const labels = ['No.', H.itemHead];
  const when = h.date ? '前回会議（' + mtgShortDate_(h.date) + '）' : '前回会議';
  if (h.gap) {
    return [{title, lead: '前回の会議の宿題事項は' + MTG_OPTIONS.gapText + '（' + h.gap + '）。', elements: mtgEmptyTable_(columns, mtgHeadRow_(columns, labels), 'gap', h.gap)}];
  }
  const own = h.rows.filter(r => r.name === s.name);
  const items = own.reduce((list, r) => list.concat(r.items), []);
  if (!items.length) {
    const none = !h.date ? '前の RX Business Meeting の宿題の列が無い'
      : !own.length ? '「' + (h.sheet || H.sheet) + '」シートに「' + s.name + '」の行が無い' : when + 'の宿題は登録されていない';
    return [{title, lead: none + '。', elements: mtgEmptyTable_(columns, mtgHeadRow_(columns, labels), 'none', none)}];
  }
  const lead = when + 'で出た宿題 ' + items.length + '件。';
  // 指摘事項のセルには、見積もりで折り返した改行を入れず、シートの文をそのまま入れる（スライド・PDF からコピーして貼り付けたときに、文の途中で改行しない。
  // 折り返しは Google スライドに任せる。行の高さは見積もりの行の数で決める（見積もりは本当の幅より早めに折り返すので、高さは足りる））
  const build = size => items.map((text, i) => {
    const row = mtgRow_(columns, [
      {text: String(i + 1), size: size + 1.5, bold: true, color: c.greenDark, fill: c.greenSoft, align: 'CENTER'},
      {text, size, lines: 6, fill: c.white}
    ], Math.round(size * 3));
    row.cells[1] = Object.assign({}, row.cells[1], {text});
    return row;
  });
  // 1枚に入るいちばん大きい字（10.5pt から 0.5pt ずつ 8pt まで）
  for (let size = S.leadSize; size >= 8 - 1e-9; size -= 0.5) {
    const head = mtgHeadRow_(columns, labels);
    const rows = build(size);
    if (S.top + head.h + rows.reduce((n, r) => n + r.h, 0) <= S.bottom) {
      return [{title, lead, elements: [{type: 'table', x: S.x, y: S.top, columns, rows: [head].concat(rows)}]}];
    }
  }
  return mtgTablePages_(mtgHeadRow_(columns, labels), build(8)).map((p, n) => ({title: title + (n ? '（続き）' : ''), lead,
    elements: [{type: 'table', x: S.x, y: S.top, columns, rows: p.rows}]}));
}

/* ---------------- ふりかえり（2026/12/16） ---------------- */

/**
 * ふりかえり（MTG_OPTIONS.review のシートから読む。読むだけ）。name はこの資料のサブインダストリー。
 * {sheet, items: [{head: 項目の見出し（B列から順）, text: 中身}], found: このサブインダストリーの行があるか, gap: 読めない理由（シート・見出しが無い）}
 */
function mtgReviewOf_(ss, name) {
  const V = MTG_OPTIONS.review;
  const out = {sheet: V.sheet, items: [], found: false, gap: ''};
  const sheet = ss.getSheetByName(V.sheet);
  if (!sheet) return Object.assign(out, {gap: '「' + V.sheet + '」シートが無い'});
  const rows = sheet.getLastRow();
  const cols = sheet.getLastColumn();
  const shown = rows && cols ? sheet.getRange(1, 1, rows, cols).getDisplayValues() : [];
  const cell = (r, c) => String(shown[r][c] == null ? '' : shown[r][c]).trim();
  const nameRow = shown.findIndex((line, r) => cell(r, 0) === V.nameLabel);
  if (nameRow < 1) return Object.assign(out, {gap: '「' + V.sheet + '」シートの A列に「' + V.nameLabel + '」の見出しが無い'});
  // 項目の見出し：nameLabel の行の1つ上の行の B列から右（見出しの空の列は使わない）
  const heads = [];
  for (let c = 1; c < cols; c++) if (cell(nameRow - 1, c)) heads.push({col: c, head: cell(nameRow - 1, c)});
  if (!heads.length) return Object.assign(out, {gap: '「' + V.sheet + '」シートに項目の見出しが無い'});
  // サブインダストリーの行（前の名前は今の名前に）。A列に補足を足しても読む（「百貨店\n（先行5社：…）」「百貨店（先行5社…）」など。
  // 1行目の、括弧の前までを名前とみなす。2026/12/17）
  const resolve = diffSheetNameResolver_();
  const isOwn = text => [text, text.split(/\r?\n/)[0], text.split(/\r?\n/)[0].replace(/\s*[（(].*$/, '')]
    .map(t => t.trim()).filter(Boolean).some(t => resolve(t) === name);
  for (let r = nameRow + 1; r < rows; r++) {
    if (!cell(r, 0) || !isOwn(cell(r, 0))) continue;
    out.found = true;
    out.items = heads.map(h => ({head: h.head, text: String(shown[r][h.col] == null ? '' : shown[r][h.col]).trim()}));
    break;
  }
  if (!out.found) out.items = heads.map(h => ({head: h.head, text: ''}));
  return out;
}

/**
 * ふりかえりのスライド（報告案件版。報告案件のあと・前回から変化のある案件の前）：シートの項目（B列から順）を縦に並べた表（左に項目の見出し、右に中身）。
 * 字は読みやすい大きさ（10.5pt）から、1枚に入るまで 8pt まで小さくする（省略しない）。空の項目は「未入力」。
 * シートが無ければ「データなし」、このサブインダストリーの行が無ければ、項目だけ並べて「未入力」
 */
function mtgReviewSlides_(s) {
  const S = MTG_SLIDE;
  const c = MTG_OPTIONS.colors;
  const V = MTG_OPTIONS.review;
  const r = s.review || {items: [], gap: ''};
  const title = MTG_TITLES.review;
  // 見出しの列は、いちばん長い見出しが1行に入る幅（10.5pt の太字。広くても 130pt）
  const headW = Math.min(130, Math.max(60, Math.ceil(Math.max.apply(null, (r.items || []).map(it => mtgTextWidth_(it.head, S.leadSize)).concat([0])) * 1.1 + S.cellPadX)));
  const columns = mtgColumns_([headW, S.w - headW], 1);
  if (r.gap) {
    return [{title, lead: 'ふりかえりは' + MTG_OPTIONS.gapText + '（' + r.gap + '）。',
      elements: mtgEmptyTable_(columns, mtgHeadRow_(columns, ['項目', '内容']), 'gap', r.gap)}];
  }
  // リード文は無し（項目の見出しが表にあるので）。行が無いときだけ、そう書く
  const lead = r.found ? '' : '「' + (r.sheet || V.sheet) + '」シートに「' + s.name + '」の行が無い。';
  const top = lead ? S.top : S.summaryTop;
  const build = size => r.items.map(it => {
    const blank = !it.text;
    const row = mtgRow_(columns, [
      {text: it.head, size, bold: true, color: c.ink, fill: c.greenSoft, lines: 3},
      Object.assign({text: blank ? MTG_OPTIONS.blankText : it.text, size, lines: 8, fill: c.white}, blank ? {color: c.faint} : {})
    ], Math.round(size * 3));
    // 本文は見積もりの改行を入れず、シートの文をそのまま（折り返しは Google スライドに任せる。前回の宿題事項と同じ）
    // 見出し・本文とも上下の中央に（行の高さを下まで広げても、見出しと本文の高さがそろうように）
    row.cells[0] = Object.assign({}, row.cells[0], {valign: 'MIDDLE'});
    row.cells[1] = Object.assign({}, row.cells[1], {text: blank ? MTG_OPTIONS.blankText : it.text, valign: 'MIDDLE'});
    return row;
  });
  // 1枚に入るいちばん大きい字（10.5pt から 0.5pt ずつ 8pt まで）。下にあいた分は行に分けて高くする（ページの下が空かないように）
  let rows = build(8);
  for (let size = S.leadSize; size >= 8 - 1e-9; size -= 0.5) {
    const tried = build(size);
    if (top + tried.reduce((n, row) => n + row.h, 0) <= S.bottom) { rows = tried; break; }
  }
  const room = S.bottom - top - rows.reduce((n, row) => n + row.h, 0);
  if (room > 0 && rows.length) rows = rows.map(row => Object.assign({}, row, {h: row.h + Math.min(room / rows.length, 40)}));
  return [{title, lead, elements: [{type: 'table', x: S.x, y: top, columns, rows}]}];
}

/** 作る前の確かめ（資料を作る画面）の、報告案件版の説明（MeetingSchedule.gs の checkMeetingRun が、会議サマリの確かめの前に付ける） */
function mtgReportCheckText_() {
  const o = MTG_OPTIONS;
  return '【報告案件版】数字のページ（サマリー〜RXシナリオ）のあとに、シートの「' + o.columns.reportFlag + '」にチェックを入れた案件を1件1枚で載せ、' +
    'そのあとに「' + MTG_TITLES.progress + '」（報告案件を除く全件）を載せます（期待値上位案件・Appendix は入れません）。ファイル名の後ろに「' + o.report.fileSuffix + '」が付きます。';
}

/**
 * 報告案件版のスライドの並び：表紙 → 前回の宿題事項 → 数字のページ（mtgSlides_ と同じ部品）→ 報告案件（1件1枚。無ければ「報告案件なし」の1枚）
 * → 前回から変化のある案件（会議サマリと同じ表を全件。入らなければ「（続き）」のページ）。Appendix は入れない
 */
function mtgReportSlides_(s, start) {
  const o = MTG_OPTIONS;
  // サマリーは「現在の状態（進行中案件）」（受注月超過・停滞・商談記録未登録）の表を出さない（報告案件版は Appendix の確認事項も無いため）。
  // 表の金額の列は期待値、4つ目の数字はシナリオ見込額（mtgSummarySlide_ の options）
  const main = [mtgSummarySlide_(s, {states: false, weighted: true, scenarioTile: true})].concat(o.plan.enabled ? mtgReportPlanSlides_(s) : [], [mtgBridgeSlide_(s)],
    o.portfolio.enabled ? mtgPortfolioSlides_(s.portfolio) : []);
  const reported = s.reported || [];
  const reports = reported.length ? reported.map((item, i) => mtgReportSlide_(s, item, i + 1)) : [mtgReportEmptySlide_(s)];
  // 報告案件のあとに、前回から変化のある案件（Appendix ① が無いので全件を載せ、「全件は Appendix ① を参照」と書かない）。
  // 報告フラグのある案件は、それぞれのページがあるので表に載せない（2026/11/11）
  const moves = mtgMovesSlide_(s, false, {all: true, exclude: new Set(reported.map(item => item.key))});
  // 表紙のあと、サマリーの前に前回の会議の宿題事項。ふりかえり（2026/12/16）は、報告案件と前回から変化のある案件の間（2026/12/17）
  // start：前に入るページの数（統合版の報告案件版。ページ番号を資料全体の通し番号にする）
  return mtgNumberSlides_(mtgSheetFrame_(s), [mtgCoverSlide_(s)].concat(mtgHomeworkSlides_(s), main, reports, mtgReviewSlides_(s), moves), start || 0);
}

/**
 * 報告案件の中身（mtgSummarize_ の reported）：報告フラグにチェックがある案件（シートの順）に、前回の値（前回からの変化 changed の base。
 * 変化が無ければ今の値と同じ。前回に無かった案件は isNew）を付けたもの
 */
function mtgReportItems_(table, changed) {
  if (!table.has.reportFlag) return [];
  return table.deals.filter(d => d.reportFlag).map(d => {
    const ch = changed.get(d.key);
    const base = ch ? ch.base : {status: d.status, weighted: d.weighted, monthText: d.orderMonthText, activity: d.activity, issue: d.issue,
      nextAction: d.nextAction};
    // 課題・活動状況・次回アクションの前回：記録（スナップショット・時点コピー・変更の記録）に無ければ undefined（帯は「データなし」）
    const text = key => (base && base[key] != null ? String(base[key]) : undefined);
    return Object.assign({}, d, {hasOwner: !!table.has.owner, hasBx: !!table.has.bx, hasGrossProfit: !!table.has.grossProfit, isNew: !base, prevStatus: base ? base.status || '' : '', prevWeighted: base ? base.weighted : null,
      prevMonthText: base ? base.monthText || '' : '', prevActivity: text('activity'), prevIssue: text('issue'), prevNextAction: text('nextAction')});
  });
}

/**
 * 報告案件版の計画に対する積み上げ（2026/11/20 から2枚）：① 計画に対する積み上げ（FY26売上）：案件の今年度の売上（前半期＋後半期の列）を
 * 受注月の月に置いて積み上げ、計画（目標）と比べる（統合版（報告用）と同じ mtgSalesPlanByMonthOf_）。② 期待値の積み上げ：期待値を受注月で
 * 積み上げる（計画は入れない。noPlan）。前の版（mtgSlides_）は期待値と計画を比べる1枚のまま
 */
function mtgReportPlanSlides_(s) {
  const fy = 'FY' + mtgFiscalYearKey_(s.now);
  const measure = fy + '売上';
  const sales = s.planSalesByMonth || mtgSalesPlanByMonthOf_([], s.name, s.now, {});
  // 2026/12/03：FY26売上のページは隠し（report.salesPlanPage。true で出す）、期待値のページは計画を入れた「計画に対する積み上げ」に戻す
  // （report.weightedNoPlan を true にすると、計画を入れない「期待値の積み上げ」）
  const R = MTG_OPTIONS.report;
  return (R.salesPlanPage ? [mtgPlanSlide_(sales, s.now, null, {measure, title: MTG_TITLES.plan + '（' + measure + '）'})] : [])
    .concat([R.weightedNoPlan ? mtgPlanSlide_(s.plan, s.now, null, {noPlan: true, title: R.weightedPlanTitle}) : mtgPlanSlide_(s.plan, s.now)]);
}

/** 報告フラグのセルの値がチェック（TRUE）か（チェックボックスの true・文字の「TRUE」） */
function mtgReportFlag_(value, text) {
  return value === true || /^true$/i.test(String(text == null ? '' : text).trim());
}

/** ステータスの確度（「A-受注済み(100%)」→ A・「創注-仮検討(10%)」→ 創注。分からなければ空） */
function mtgReportRank_(status) {
  const m = /^\s*(創注|[A-D])/.exec(String(status || '').normalize('NFKC'));
  return m ? m[1] : '';
}

/** 報告案件のスライドの位置（pt。720 × 405）。左の列に数字の4つの枠、右の列に RXシナリオの帯と文章の枠（戦略・価値創出・下に3つ） */
function mtgReportLayout_() {
  const S = MTG_SLIDE;
  const top = 48;
  const bottom = S.bottom - 1;
  const gap = 6;
  const left = {x: S.x, w: 150};   // 左の列（数字）は狭く、右の列（文章）を広く
  const right = {x: S.x + left.w + 8, w: S.w - left.w - 8};
  const strategyH = 100;
  const valueH = 56;
  const rowY = top + strategyH + gap + valueH + gap;
  // 左の4つの枠の高さは右の列の段にそろえる：案件・得意先情報 = RXシナリオの帯＋戦略の枠、ステータス = 価値創出の枠、
  // 期待値・受注月（右半分は売上）= 下の段（課題・活動状況・次回アクション）を2つに分けた高さ（2026/11/20 まではシナリオ見込金額の枠もあり3つ）
  const lowH = (bottom - rowY - gap) / 2;
  const leftH = [strategyH, valueH, lowH, lowH];
  return {top, bottom, gap, left, right, leftH, strategyH, valueH, rowY, rowH: bottom - rowY, rowW: (right.w - 2 * gap) / 3,
    head: 12 + MTG_OPTIONS.report.headTop,    // head：枠の見出しの分（枠の上端から本文の箱の上端まで。見出しの上の余白 headTop を含む）
    prevH: 58};  // prevH：活動状況・次回アクションの枠の下の、前回の内容の帯の分（帯の上下のすき間を含む）
}

/** 報告案件の1枚（item は mtgReportItems_ の1件、no は番号（1 から））。ふつうの見出し・リード文の代わりに「RXシナリオ進捗における報告案件①」（mtgReportHeader_） */
function mtgReportSlide_(s, item, no) {
  const o = MTG_OPTIONS;
  const c = o.colors;
  const R = o.report;
  const L = mtgReportLayout_();
  const el = mtgReportHeader_(item, mtgReportStaff_(item), no);
  const blank = o.blankText;
  // 右の列：文章の枠（字の大きさは枠ごとに、入るいちばん大きい字。見出しより大きくしない）
  // 右の列のいちばん上：RXシナリオの帯（見込金額と、選んだシナリオを番号と名前の全文で。2026/11/20）。その分、戦略の枠を低くする
  // （左の案件・得意先情報の枠は、RXシナリオと戦略の枠を合わせた高さのまま）
  const band = mtgReportScenarioBand_({x: L.right.x, y: L.top, w: L.right.w}, item, s.scenarioColumn);
  el.push.apply(el, band.elements);
  const strategyY = L.top + band.h + L.gap;
  const texts = [
    {key: 'strategy', label: o.columns.strategy, x: L.right.x, y: strategyY, w: L.right.w, h: L.top + L.strategyH - strategyY, fill: c.greenSoft, line: null},
    {key: 'valueCase', label: o.columns.valueCase, x: L.right.x, y: L.top + L.strategyH + L.gap, w: L.right.w, h: L.valueH},
    // 下の段は 活動における課題 → 活動状況 → 次回アクション（活動状況と次回アクションを隣に並べる）
    {key: 'issue', label: o.columns.issue, x: L.right.x, y: L.rowY, w: L.rowW, h: L.rowH},
    {key: 'activity', label: o.columns.activity, x: L.right.x + L.rowW + L.gap, y: L.rowY, w: L.rowW, h: L.rowH},
    {key: 'nextAction', label: o.columns.nextAction, x: L.right.x + 2 * (L.rowW + L.gap), y: L.rowY, w: L.rowW, h: L.rowH}
  ].map(b => Object.assign(b, {text: String(item[b.key] || '').trim()}));
  // 課題・活動状況・次回アクションは、枠の下に前回の内容を灰色の帯で並べる（今回の文はその上。mtgReportPrevious_）
  const withPrev = {issue: 'prevIssue', activity: 'prevActivity', nextAction: 'prevNextAction'};
  texts.forEach(b => { b.bodyH = b.h - L.head - (withPrev[b.key] ? L.prevH : 0); });
  const fit = mtgReportFit_(texts.map(b => ({text: b.text, w: b.w, h: b.bodyH})));
  texts.forEach((b, i) => {
    el.push(mtgReportFrame_(b.x, b.y, b.w, b.h, String(b.label).replace(/\s+/g, ''), {fill: b.fill, line: b.line}));
    el.push(mtgBox_(b.x, b.y + L.head, b.w, b.bodyH, b.text ? fit.texts[i] : blank,
      {size: fit.sizes[i], color: b.text ? c.ink : c.faint, valign: 'TOP', role: 'report-text'}));
    if (withPrev[b.key]) el.push.apply(el, mtgReportPrevious_(b, item, item[withPrev[b.key]], fit.sizes[i], mtgReportPrevLabel_(s)));
  });
  // 左の列：先方・ステータス・期待値・受注月（シナリオ見込金額は右上の RXシナリオの帯）
  const box = k => ({x: L.left.x, y: L.top + L.leftH.slice(0, k).reduce((sum, h) => sum + h + L.gap, 0), w: L.left.w, h: L.leftH[k]});
  el.push.apply(el, mtgReportClient_(box(0), item));
  el.push.apply(el, mtgReportStatus_(box(1), item));
  el.push.apply(el, mtgReportValue_(box(2), item));
  // 受注月の枠は左右に分け、右に年度別売上（FY26〜28。2026/11/11）。右の枠は、見出し（「年度別売上（百万）」）が1行に入る幅（半分より狭くしない）
  const month = box(3);
  const salesW = Math.min(month.w - L.gap - 50, Math.max((month.w - L.gap) / 2, mtgReportHeadWidth_(o.report.salesLabel) + MTG_SLIDE.padX + 2));
  const monthW = month.w - L.gap - salesW;
  el.push.apply(el, mtgReportMonth_(Object.assign({}, month, {w: monthW}), item));
  el.push.apply(el, mtgReportSales_(Object.assign({}, month, {x: month.x + monthW + L.gap, w: salesW}), item, s));
  // 出典の行は省略しない：1行に入る大きさまで小さくする（footSize から 0.5pt ずつ minSize まで）
  const footRight = mtgReportRecord_(item.record, s.recordColumn, item.recordLinks);
  const source = mtgReportSource_(s, item);
  const sourceW = MTG_SLIDE.w - 60 - footRight.w;
  let footSize = R.footSize;
  while (footSize > R.minSize && mtgWrap_(source, sourceW, footSize, 2).length > 1) footSize -= 0.5;
  return {title: mtgReportTitle_(mtgDealLabel_(item), no), noTitle: true, source, footSize, footRight, cut: fit.cut, elements: el};
}

/** 「前回」の帯の見出し：前回の会議の資料と比べるなら「前回（10/30 会議）」、ほか（初回・選んだ時点・基準）は「前回」（いつかは出典の行と表紙） */
function mtgReportPrevLabel_(s) {
  const p = s.previous;
  return p && p.date && !p.chosen && !p.baseline ? '前回（' + mtgShortDate_(p.date) + ' 会議）' : '前回';
}

/**
 * 課題・活動状況・次回アクションの枠の下の「前回」の帯（灰色の地に、前回の内容を灰色の字で）。b は枠 {x, y, w, h, text: 今回の文}、prev は前回の文
 * （undefined なら分からない）。今回と同じなら、帯に「前回から更新なし」と書き、枠の右上に「更新なし」の印を付ける。前回に無かった案件は「（新規）」。
 * 字は MTG_OPTIONS.report.prevSize（今回の文より小さく）。省略しない：入らなければ帯に入る大きさまで小さくする（minSize まで）
 */
function mtgReportPrevious_(b, item, prev, size, label) {
  const o = MTG_OPTIONS;
  const c = o.colors;
  const R = o.report;
  const L = mtgReportLayout_();
  const S = MTG_SLIDE;
  const before = prev == null ? null : String(prev).trim();
  const same = !item.isNew && before != null && before !== '' && credNormalize_(before) === credNormalize_(b.text);
  const text = item.isNew ? R.newText.replace(/[（）]/g, '') + 'の案件のため、前回はありません'
    : before == null ? o.gapText : same ? '今回と同じ（前回から更新なし）' : before || o.blankText;
  const muted = item.isNew || before == null || same || !before;
  const band = {x: b.x + 4, y: b.y + b.h - L.prevH + 2, w: b.w - 8, h: L.prevH - 6};
  const room = band.h - 8.5;   // 「前回」の見出しの分を除く
  let small = Math.min(R.prevSize, size);
  while (small > R.minSize && mtgTextHeight_(mtgWrap_(text, band.w, small, 999).length, small) > room + 0.01) small -= 0.5;
  const body = text;
  const el = [
    mtgBox_(band.x, band.y, band.w, band.h, label || '前回', {size: 7, bold: true, color: c.muted, fill: c.graySoft, shape: 'RECTANGLE', valign: 'TOP', role: 'report-prev-frame'}),
    mtgBox_(band.x, band.y + 8.5, band.w, band.h - 8.5, body, {size: small, color: muted ? c.faint : c.sub, valign: 'TOP', role: 'report-prev'})
  ];
  if (same) {
    const badge = mtgReportBadge_(0, b.y + 8.5, '更新なし', 'stale', 'report-stale', 7);
    el.push(Object.assign(badge, {x: b.x + b.w - badge.w - 4}));
  }
  return el;
}

/**
 * 報告案件の出典の行：どのシートの何行目の値を、いつ読んだか（資料を作った時刻）だけ。
 * 例：「出典：「スーパー・GMS」シート 12行目（2026/11/06 10:00 時点）」。試作の印・前回の時点は書かない（前回の時点は表紙と、枠の「前回（10/30 会議）」にある）。
 * ダミーの記録を使ったときだけ、先頭に【ダミーデータを含む】（配る資料に紛れないように）
 */
function mtgReportSource_(s, item) {
  const at = Utilities.formatDate(s.now, Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm');
  return (s.dummy ? '【ダミーデータを含む】' : '') + '出典：「' + s.name + '」シート ' + item.row + '行目（' + at + ' 時点）';
}

/** 報告フラグにチェックのある案件が無いとき（列が無いときは「データなし」と理由） */
function mtgReportEmptySlide_(s) {
  const o = MTG_OPTIONS;
  const R = o.report;
  const S = MTG_SLIDE;
  const L = mtgReportLayout_();
  const gap = !s.reportColumn;
  const text = gap ? 'シートに「' + o.columns.reportFlag + '」の列が無い（見出しの行に列を足し、チェックボックスにしてください）'
    : R.noneText;
  return {title: R.title, noTitle: true, empty: gap ? 'gap' : 'none',
    elements: mtgReportHeader_(null).concat([mtgEmptyBox_(S.x, L.top + 40, S.w, 80, gap ? 'gap' : 'none', text)])};
}

/**
 * いちばん上の見出し「RXシナリオ進捗における報告案件①」（MTG_OPTIONS.report.title と番号。案件名・得意先名は左上の案件・得意先情報の枠に書くので、
 * 見出しには入れない）。字の大きさはほかのスライドの見出しと同じ（MTG_SLIDE.titleSize。入らなければ小さくする。省略はしない）。
 * item が無ければ番号なし（報告案件が無いときの1枚）。no は報告案件の番号（1 から）。
 * staff（担当営業・BX担当の2行の文）があれば右上に2行（見出しの半分の大きさで、2行の高さが見出しの行と同じ。灰色の右寄せ）で書き、その分だけ見出しの幅を狭める
 */
function mtgReportHeader_(item, staff, no) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const S = MTG_SLIDE;
  const small = S.titleSize / 2;   // 2行（行の送り 1.2）の高さ = 見出し1行の高さ
  const staffLines = item && staff ? String(staff).split('\n') : [];
  // 右上の担当は省略しない：幅（staffWidth まで）に入らなければ字を小さくする
  const need = size => Math.ceil(Math.max.apply(null, staffLines.map(t => mtgTextWidth_(t, size))) / S.fit + S.padX + 2);
  let staffSize = small;
  while (staffLines.length && staffSize > R.minSize && need(staffSize) > R.staffWidth) staffSize -= 0.5;
  const staffW = staffLines.length ? Math.min(R.staffWidth, need(staffSize)) : 0;
  // 案件名は左上の案件・得意先情報の枠に書く（見出しに入れると長い案件名が入らないため）
  const full = item ? mtgReportTitle_('', no).replace(/：$/, '') : R.title;
  const w = S.w - staffW;
  let size = S.titleSize;
  while (size > 10 && mtgWrap_(full, w, size, 2).length > 1) size -= 1;
  const el = [mtgBox_(S.x, S.titleY, w, 30, full, {size, bold: true, color: c.ink, role: 'report-title'})];
  if (staffLines.length) {
    el.push(mtgBox_(S.x + w, S.titleY, staffW, 30, staffLines.join('\n'), {size: staffSize, color: c.muted, align: 'END', role: 'report-staff'}));
  }
  return el;
}

/**
 * 報告案件の見出し「RXシナリオ進捗における報告案件①：得意先／案件名」（スライドの名前。前の部分は MTG_OPTIONS.report.title。label が空なら「…報告案件①：」。
 * 番号は ①〜⑳、21 からは「(21)」。no が無ければ「…報告案件：」）
 */
function mtgReportTitle_(label, no) {
  const R = MTG_OPTIONS.report;
  const mark = !no ? '' : no <= 20 ? String.fromCharCode(0x2460 + no - 1) : '(' + no + ')';
  return R.title + mark + '：' + label;
}

/** 右上の担当：1行目「担当営業：佐藤」・2行目「BX担当：田中」（改行でつなぐ。空なら「未入力」。列が無い項目は出さない） */
function mtgReportStaff_(item) {
  const o = MTG_OPTIONS;
  const parts = [];
  if (item.hasOwner !== false) parts.push('担当営業：' + (item.owner || o.blankText));
  if (item.hasBx !== false) parts.push('BX担当：' + (item.bx || o.blankText));
  return parts.join('\n');
}

/** 枠（四角）と、その左上の見出し（緑の太字）。opt = {fill, line}（line: null なら枠の線なし） */
function mtgReportFrame_(x, y, w, h, heading, opt) {
  const c = MTG_OPTIONS.colors;
  const o = opt || {};
  const line = 'line' in o && o.line === null ? null : o.line || c.line;
  // 見出しの（）書き（「期待値（百万円）」の「（百万円）」など）は小さく（report.headNoteSize）
  const note = String(heading || '').indexOf('（');
  return mtgBox_(x, y, w, h, heading, Object.assign({size: 8, bold: true, color: c.greenDark, fill: o.fill || c.white,
    line, lineWeight: 0.75, shape: 'RECTANGLE', valign: 'TOP', spaceAbove: MTG_OPTIONS.report.headTop, role: 'report-frame'},
    note > 0 ? {spans: [{start: note, end: String(heading).length, size: MTG_OPTIONS.report.headNoteSize}]} : {}));
}

/** 枠の見出しの幅（pt。（）書きは report.headNoteSize の大きさで数える。mtgReportFrame_ と同じ） */
function mtgReportHeadWidth_(heading) {
  const text = String(heading || '');
  const note = text.indexOf('（');
  return note > 0 ? mtgTextWidth_(text.slice(0, note), 8) + mtgTextWidth_(text.slice(note), MTG_OPTIONS.report.headNoteSize) : mtgTextWidth_(text, 8);
}

/**
 * 文章の枠の字の大きさ：どの枠にも収まるいちばん大きい大きさ（MTG_OPTIONS.report の maxSize から 0.5pt ずつ minSize まで）。省略はしない
 * （minSize でも入らなければ minSize のまま全文を入れる。cut: true で知らせる）。boxes = [{text, w, h: 本文の箱の高さ}]。{size, texts: 箱に入れる文（全文）, cut}
 */
function mtgReportFit_(boxes) {
  const R = MTG_OPTIONS.report;
  const lines = (b, size) => mtgWrap_(b.text, b.w, size, 999).length;
  const fits = (b, size) => !b.text || mtgTextHeight_(lines(b, size), size) <= b.h;
  // 枠ごとに、入るいちばん大きい字（maxSize = 見出しの大きさから 0.5pt ずつ。2026/11/11 から。前の版はスライドの中で同じ大きさにしていたので、
  // 文の多い枠に合わせて、大きな枠（戦略など）の字まで小さくなっていた）
  const sizes = boxes.map(b => {
    for (let size = R.maxSize; size >= R.minSize - 1e-9; size -= 0.5) if (fits(b, size)) return size;
    return R.minSize;
  });
  const cut = boxes.some((b, i) => !fits(b, sizes[i]));
  return {size: Math.min.apply(null, sizes.concat([R.maxSize])), sizes, texts: boxes.map(b => b.text), cut};
}

/**
 * 字を小さくして箱に収める倍率（1 から 0.05 ずつ。いちばん大きい字が MTG_OPTIONS.report.minSize になるまで）。
 * lines = [{text, size}]、w・h は箱の幅と高さ（上下左右の余白を含む）。省略しないための、左の列の枠の中身用
 */
function mtgReportShrink_(lines, w, h) {
  const S = MTG_SLIDE;
  const R = MTG_OPTIONS.report;
  // 高さは上の余白だけを数える（下の余白には文字がかかってもよい。箱の下の線・確度の段とは重ならない）
  const height = k => lines.reduce((sum, l) => sum + mtgWrap_(l.text, w, l.size * k, 999).length * l.size * k * S.lineFactor, 0) + S.padY / 2;
  const min = Math.min(1, R.minSize / Math.max.apply(null, lines.map(l => l.size).concat([1])));
  for (let k = 1; k >= min - 1e-9; k -= 0.05) {
    if (height(k) <= h + 0.01) return k;
  }
  return min;
}

/**
 * 本文の箱（枠の見出しのすぐ下から。左の列の枠の中身）。lines = [{text, size, bold, color}]（空の行は除く）。
 * 省略しない：全文を入れ、箱（下に bottomSpace をあける）に入らなければ、すべての行の字を同じ割合で小さくする（mtgReportShrink_）。戻り値の scale はその倍率
 */
function mtgReportBody_(b, lines, bottomSpace) {
  const L = mtgReportLayout_();
  const list = lines.filter(line => line && line.text);
  const h = b.h - L.head - (bottomSpace || 0);
  const k = mtgReportShrink_(list, b.w, h);
  const size = v => Math.round(v * k * 10) / 10;
  const text = list.map(line => line.text).join('\n');
  let at = 0;
  const spans = list.map(line => {
    const span = {start: at, end: at + line.text.length, size: size(line.size), bold: !!line.bold, color: line.color};
    at += line.text.length + 1;
    return span;
  });
  return Object.assign(mtgBox_(b.x, b.y + L.head, b.w, h, text, {size: list.length ? size(list[0].size) : MTG_OPTIONS.report.boxSize,
    color: MTG_OPTIONS.colors.ink, spans, valign: 'TOP', role: 'report-value'}), {scale: k});
}

/**
 * 左の列の1つ目：案件・得意先情報（案件名（太字）、1行あけて得意先名・先方部門／先方担当役職。どれも全文を書く（省略しない。
 * 枠に入らなければ字を小さくする）。名前（先方担当氏名）は出さない。空の項目は灰色の「未入力」）
 */
function mtgReportClient_(b, item) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const blank = MTG_OPTIONS.blankText;
  const dept = [item.clientDept, item.clientTitle].filter(Boolean).join('／');
  const line = (text, bold) => ({text: text || blank, size: R.boxSize, bold: !!bold && !!text, color: text ? c.ink : c.faint});
  return [mtgReportFrame_(b.x, b.y, b.w, b.h, R.clientLabel), mtgReportBody_(b, [
    line(item.project, true),
    {text: ' ', size: 4},   // 案件名と得意先の情報の間をあける
    line(item.customer),
    line(dept)
  ])];
}

/**
 * 受注月の枠の右半分：売上（年度別の売上の列。今年度から report.salesYears 年度分を、年度ごとに前半期＋後半期で。FY26・FY27・FY28 を縦に並べ、
 * 左に年度・右に値）。空は「−」、シートに今年度の列が無ければ「データなし」
 */
function mtgReportSales_(b, item, s) {
  const o = MTG_OPTIONS;
  const c = o.colors;
  const R = o.report;
  const S = MTG_SLIDE;
  const L = mtgReportLayout_();
  const year = mtgFiscalYearKey_(s.now);
  const years = Array.from({length: R.salesYears}, (_, k) => ('0' + ((Number(year) + k) % 100)).slice(-2));
  const el = [mtgReportFrame_(b.x, b.y, b.w, b.h, R.salesLabel)];
  const has = (s.salesYears || []).indexOf(year) >= 0;
  if (!has) {
    el.push(mtgBox_(b.x, b.y + L.head, b.w, b.h - L.head, o.gapText, {size: R.subSize, color: c.faint, valign: 'MIDDLE', role: 'report-sales'}));
    return el;
  }
  // 年度ごとの行（左に「FY26」、右に値）。見出しの下を年度の数で等分する（行の高さは 12pt まで）
  // 1行目は枠の見出しから少し離す（見出しの字の下端は枠の上から約 19pt。スライドの箱の上の余白 7.2pt と spaceAbove の分）
  const top = b.y + L.head + 3.5;
  const rowH = Math.min(12, (b.y + b.h - 1 - top) / years.length);
  years.forEach((y, k) => {
    const v = (item.sales || {})[y];
    const ry = top + rowH * k;
    el.push(mtgBox_(b.x, ry, b.w / 2, rowH, 'FY' + y, {size: R.subSize, color: c.muted, valign: 'MIDDLE', role: 'report-sales-head'}));
    el.push(mtgBox_(b.x + b.w / 2 - S.padX, ry, b.w / 2 + S.padX, rowH, v == null ? '−' : mtgAmount_(v),
      {size: R.boxSize, bold: v != null, color: v == null ? c.faint : c.ink, align: 'END', valign: 'MIDDLE', role: 'report-sales'}));
  });
  return el;
}

/** 左の列の2つ目：ステータス（今のステータス・前回・確度の段（創注・D・C・B・A。今は緑・前回は薄い緑）） */
function mtgReportStatus_(b, item) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const blank = MTG_OPTIONS.blankText;
  const prev = item.isNew ? R.newText : item.prevStatus || blank;
  const stepH = 10;
  const el = [mtgReportFrame_(b.x, b.y, b.w, b.h, 'ステータス'),
    mtgReportBody_(b, [{text: item.status || blank, size: R.boxSize, bold: true, color: item.status ? c.ink : c.faint},
      {text: '前回：' + prev, size: R.subSize, color: c.muted}], stepH + 4)];
  const now = mtgReportRank_(item.status);
  const before = item.isNew ? '' : mtgReportRank_(item.prevStatus);
  const steps = R.steps;
  // 段の幅は文字の幅に合わせる（「創注」は2文字なので広く。箱の左右の余白 MTG_SLIDE.padX の分も要る）
  const weight = step => Math.max(1, mtgTextWidth_(step, 7) / 6);
  const total = steps.reduce((sum, step) => sum + weight(step), 0);
  const unit = (b.w - 8 - (steps.length - 1) * 2) / total;
  let x = b.x + 4;
  steps.forEach(step => {
    const on = step === now;
    const was = !on && step === before;
    const sw = unit * weight(step);
    const at = x;
    x += sw + 2;
    el.push(mtgBox_(at, b.y + b.h - stepH - 4, sw, stepH, step, {size: 7, bold: on, align: 'CENTER', shape: 'RECTANGLE',
      fill: on ? c.green : was ? c.greenSoft : c.graySoft, color: on ? c.white : was ? c.greenDark : c.faint, role: 'report-step'}));
  });
  return el;
}

/**
 * 左の列の3つ目：期待値（百万円）。1行目に今の値と、その右に前回からの増減（色付きの字）、2行目に前回の値、3行目に想定売上と粗利
 * （2026/12/10 に粗利を足した。シートに粗利の列が無ければ想定売上だけ。粗利が空なら「未入力」）
 */
function mtgReportValue_(b, item) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const L = mtgReportLayout_();
  const now = item.weighted == null ? MTG_OPTIONS.blankText : mtgAmount_(item.weighted);
  const delta = item.isNew || item.weighted == null || item.prevWeighted == null ? null : item.weighted - item.prevWeighted;
  const rounded = delta == null ? null : Math.round(delta * 10) / 10;
  const prev = '前回：' + (item.isNew ? R.newText : mtgAmount_(item.prevWeighted));
  const amounts = '想定売上：' + mtgAmount_(item.amount) +
    // 粗利は「想定粗利」と書く（期待値の枠の中なので、期待値をかけた粗利に見えないように。想定売上と対で書く。2026/12/16）
    (item.hasGrossProfit ? '　／　想定粗利：' + (item.grossProfit == null ? MTG_OPTIONS.blankText : mtgAmount_(item.grossProfit)) : '');
  // 行ごとに高さを決めた箱に分け、上下の中央に置く（数字の行と、その下の「前回」の行・想定売上と粗利の行）
  const rowH = 13;
  const y1 = b.y + L.head + 5;   // 枠の見出し（下端は枠の上から約 17pt）にバッジがかからないように下げる
  const y2 = y1 + rowH;
  const y3 = y2 + rowH - 1;
  let sub = R.subSize;   // 省略しない：1行に入らなければ小さくする（2行目・3行目は同じ大きさ）
  while (sub > R.minSize && [prev, amounts].some(t => mtgWrap_(t, b.w, sub, 2).length > 1)) sub -= 0.5;
  // 前回からの増減は、数字の右に色付きの字で（増 = 青「+20」・減 = 赤「▲12」・同じ = 灰色「±0」。数字と同じ大きさ）
  const deltaText = rounded == null ? '' : '　' + mtgSigned_(rounded);
  const first = now + deltaText;
  const spans = [{start: 0, end: now.length, bold: true, color: item.weighted == null ? c.faint : c.ink}];
  if (deltaText) spans.push({start: now.length, end: first.length, bold: true, color: rounded > 0 ? c.plus : rounded < 0 ? c.minus : c.faint});
  // 粗利の数字は想定売上と同じ字（未入力は薄い字）
  const grossAt = amounts.indexOf('想定粗利：');
  const amountSpans = grossAt >= 0 && item.grossProfit == null ? [{start: grossAt + 5, end: amounts.length, color: c.faint}] : undefined;
  return [mtgReportFrame_(b.x, b.y, b.w, b.h, '期待値（百万円）'),
    mtgBox_(b.x, y1, b.w, rowH, first, {size: R.boxSize, color: c.ink, spans, valign: 'MIDDLE', role: 'report-value'}),
    mtgBox_(b.x, y2, b.w, rowH, prev, {size: sub, color: c.muted, valign: 'MIDDLE', role: 'report-value'}),
    mtgBox_(b.x, y3, b.w, rowH, amounts, {size: sub, color: c.muted, valign: 'MIDDLE', role: 'report-value', spans: amountSpans})];
}

/**
 * 平らなバッジ（角の無い四角・枠の線なし・薄い地に色の字。確度の段と同じつくり。「更新なし」の印など）。x は左端、cy は上下の中央、
 * tone：'up' 緑・'down' 濃いグレー・'flat' 灰色・'stale' 黄色（更新なし）・'chip' 緑（シナリオの番号）。size は字の大きさ（省けば MTG_OPTIONS.report.subSize）、height は高さ（省けば字の大きさ + 4）
 */
function mtgReportBadge_(x, cy, text, tone, role, size, height) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const pt = size || R.subSize;
  const h = height || pt + 4;
  const w = Math.ceil(mtgTextWidth_(text, pt) / 0.92 + MTG_SLIDE.padX + 2);
  const tones = {
    up: {fill: c.greenSoft, color: c.greenDark},
    down: {fill: c.graySoft, color: c.dark},
    flat: {fill: c.graySoft, color: c.faint},
    stale: {fill: R.staleFill, color: c.ink},
    chip: {fill: c.greenSoft, color: c.greenDark}
  };
  return mtgBox_(x, cy - h / 2, w, h, text, Object.assign({size: pt, bold: tone !== 'chip', align: 'CENTER', valign: 'MIDDLE', shape: 'RECTANGLE', role},
    tones[tone] || tones.flat));
}

/** 左の列の4つ目：受注月（今の月・前回の月（遅くなったら「（延期）」・早くなったら「（前倒し）」）） */
function mtgReportMonth_(b, item) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const now = mtgMonth_(item.orderMonthText);
  const before = item.isNew ? null : mtgMonth_(item.prevMonthText);
  const move = now && before ? mtgMonthIndex_(now) - mtgMonthIndex_(before) : 0;
  const label = m => m.y + '/' + String(m.m).padStart(2, '0');
  const nowText = now ? label(now) : String(item.orderMonthText || '').trim() || MTG_OPTIONS.blankText;
  const prevText = item.isNew ? R.newText : before ? label(before) : String(item.prevMonthText || '').trim() || MTG_OPTIONS.blankText;
  return [mtgReportFrame_(b.x, b.y, b.w, b.h, '受注月'), mtgReportBody_(b, [
    {text: nowText, size: R.boxSize, bold: true, color: now || item.orderMonthText ? c.ink : c.faint},
    {text: '前回：' + prevText + (move > 0 ? '（延期）' : move < 0 ? '（前倒し）' : ''), size: R.subSize, color: c.muted}
  ])];
}

/**
 * 右の列のいちばん上の RXシナリオの帯（2026/11/20）：見出し「RXシナリオ」・見込金額（「見込金額 80百万円」）・区切りの縦線の右に、選んだシナリオを
 * 「番号のバッジ＋名前（全文）」で横に並べる（「01-04.顧客情報活用パッケージ」→［01-04］顧客情報活用パッケージ。番号が無ければ名前だけ）。
 * 帯は低く保つ（戦略の枠を狭めないように）：見出しは枠の上ではなく左に置く。1行（約 19pt）に入らなければ、まず字を subSize まで小さくし、
 * それでも入らなければ見出しと見込金額を左に2段に積んで（シナリオに使える幅を広げて）2行（約 30pt）にする（字は scenarioMinSize まで）。
 * それでも入らないほど多いときだけ、下限の字のまま行を増やす（省略しない）。b = {x, y, w}。{elements, h}（帯の高さ）。
 * 列が無ければ「データなし」、選んでいなければ「未入力」
 */
function mtgReportScenarioBand_(b, item, hasColumn) {
  const o = MTG_OPTIONS;
  const c = o.colors;
  const R = o.report;
  const S = MTG_SLIDE;
  const head = 'RXシナリオ';
  const padV = 3;    // 帯の上下の余白
  const gap = 2;     // シナリオの行の間
  const lineH = 12;  // 左に2段に積むときの、見出し・見込金額の1段の高さ
  const items = (item.scenarios || []).map(mtgCompactScenarioItem_);
  const fitW = (t, size) => Math.ceil(mtgTextWidth_(t, size) / 0.92 + S.padX + 2);   // 箱の左右の余白の分も（足りないと折り返す）
  // 見出しと見込金額（字の大きさは変えない）
  const headW = fitW(head, 8);
  const blankAmount = item.scenarioAmount == null;
  const amountLabel = '見込金額 ';
  const amountValue = blankAmount ? o.blankText : mtgAmount_(item.scenarioAmount) + '百万円';
  const amountText = amountLabel + amountValue;
  const amountW = Math.ceil((mtgTextWidth_(amountLabel, R.subSize) + mtgTextWidth_(amountValue, R.boxSize)) / 0.92 + S.padX + 2);
  // 区切りの縦線の位置：横に並べる（inline）なら見出し・見込金額の右、2段に積むなら広いほうの右
  const divOf = stacked => (stacked ? b.x + Math.max(headW, amountW) : b.x + headW - S.padX / 2 + 2 + amountW) - S.padX / 2 + 6;
  const right = b.x + b.w - 6;
  // size の字で並べたときの置き場所：表のように列をそろえる（2026/11/20）。番号のバッジの幅はすべて同じ（いちばん広い番号に合わせる）にして
  // 名前の左端もそろえ、列の幅はその列のいちばん広いシナリオに合わせる。列の数は、幅に入るいちばん多い数（行の数がいちばん少ない）。
  // 列の間は 6pt（名前の箱の右の余白と合わせて約 13pt）
  const layout = (size, stacked) => {
    const x0 = divOf(stacked) + 8;
    const room = right - x0;
    const chipH = size + 4;
    // 番号のバッジ（地の四角）は字の幅＋左右 3pt ずつのコンパクトな幅（字の箱は余白の分だけ広く、地の四角の中央に重ねる）。名前はバッジから 5pt あける
    const nw = Math.max.apply(null, items.map(it => (it.no ? Math.ceil(mtgTextWidth_(it.no, size) / 0.92) + 6 : 0)).concat([0]));
    const lead = nw ? nw + 5 - S.padX / 2 : -S.padX / 2;   // 名前の箱の左端（シナリオの左端から。箱の左の余白の分だけ左に）
    const widthOf = it => lead + fitW(it.name, size);
    const colGap = 6;
    let cols = items.length;
    let widths = [];
    for (; cols >= 1; cols--) {
      widths = Array.from({length: cols}, (_, k) => Math.max.apply(null, items.filter((_, i) => i % cols === k).map(widthOf)));
      if (widths.reduce((sum, w) => sum + w, 0) + colGap * (cols - 1) <= room) break;
    }
    if (cols < 1) {   // 1列でも入らない（とても長い名前）：1列にし、名前は折り返さない範囲で箱いっぱい
      cols = 1;
      widths = [room];
    }
    const lefts = widths.map((_, k) => x0 + widths.slice(0, k).reduce((sum, w) => sum + w + colGap, 0));
    const placed = items.map((it, i) => ({it, x: lefts[i % cols], row: Math.floor(i / cols), nw: it.no ? nw : 0, lead,
      tw: Math.min(fitW(it.name, size), x0 + room - lefts[i % cols] - lead)}));
    return {size, stacked, chipH, placed, rows: Math.ceil(items.length / cols)};
  };
  const search = (from, to, stacked, rows) => {
    for (let size = from; size >= to - 1e-9; size -= 0.5) {
      const f = layout(size, stacked);
      if (f.rows <= rows) return f;
    }
    return null;
  };
  let fit = null;
  if (hasColumn && items.length) {
    fit = search(R.maxSize, R.subSize, false, 1) || search(R.maxSize, R.scenarioMinSize, true, 2) || layout(R.scenarioMinSize, true);
  }
  const stacked = !!(fit && fit.stacked);
  const chipsH = fit ? fit.rows * fit.chipH + (fit.rows - 1) * gap : 0;
  const inner = stacked ? Math.max(2 * lineH, chipsH) : Math.max(R.maxSize + 5, chipsH);
  const h = Math.ceil(padV * 2 + inner);
  const mid = b.y + padV + inner / 2;
  // 見出し・見込金額：横に並べるなら帯の中央の1行、2段に積むなら上下に
  const headY = stacked ? mid - lineH : mid - 7;
  const amountX = stacked ? b.x : b.x + headW - S.padX / 2 + 2;
  const amountY = stacked ? mid : mid - 7;
  const textH = stacked ? lineH : 14;
  const divX = divOf(stacked);
  const x0 = divX + 8;
  const el = [
    {type: 'box', x: b.x, y: b.y, w: b.w, h, fill: c.white, line: c.line, lineWeight: 0.75, shape: 'RECTANGLE', role: 'report-band'},
    mtgBox_(b.x, headY, headW, textH, head, {size: 8, bold: true, color: c.greenDark, valign: 'MIDDLE', role: 'report-band-head'}),
    mtgBox_(amountX, amountY, amountW, textH, amountText, {size: R.boxSize, color: c.ink, valign: 'MIDDLE', role: 'report-amount',
      spans: [{start: 0, end: amountLabel.length, size: R.subSize, color: c.muted},
        {start: amountLabel.length, end: amountText.length, bold: !blankAmount, color: blankAmount ? c.faint : c.ink}]}),
    {type: 'box', x: divX, y: b.y + padV, w: 0.75, h: h - padV * 2, fill: c.line, shape: 'RECTANGLE', role: 'report-band-divider'}
  ];
  if (!fit) {
    el.push(mtgBox_(x0 - S.padX / 2, mid - 7, right - x0 + S.padX / 2, 14, hasColumn ? o.blankText : o.gapText,
      {size: R.subSize, color: c.faint, valign: 'MIDDLE', role: 'report-scenario'}));
    return {h, elements: el};
  }
  const top0 = mid - chipsH / 2;
  fit.placed.forEach(p => {
    const top = top0 + p.row * (fit.chipH + gap);
    if (p.it.no) {
      el.push({type: 'box', x: p.x, y: top, w: p.nw, h: fit.chipH, fill: c.greenSoft, shape: 'RECTANGLE', role: 'report-chip-fill'});
      el.push(mtgBox_(p.x - S.padX / 2, top, p.nw + S.padX, fit.chipH, p.it.no, {size: fit.size, bold: true, align: 'CENTER', valign: 'MIDDLE',
        color: c.greenDark, role: 'report-chip'}));
    }
    // 名前の箱は、左の余白（padX の半分）の分だけバッジに寄せる（字がバッジから 2pt あくように。番号の無いシナリオも同じ列の名前の左端にそろえる）
    el.push(mtgBox_(p.x + p.lead, top, p.tw, fit.chipH, p.it.name,
      {size: fit.size, color: c.ink, valign: 'MIDDLE', role: 'report-scenario'}));
  });
  return {h, elements: el};
}

/**
 * 右下の「商談記録：格納先リンク」（「格納先リンク」を商談記録のセルのリンクへのハイパーリンクに。URL が2つ以上なら「格納先リンク①　②」と
 * すべて）。セルにリンクが無く文字だけなら、その文字（リンクなし）。空なら「未入力」、列が無ければ「データなし」。
 * mtgFrame_ が出典の行の右に置く
 */
function mtgReportRecord_(record, hasColumn, links) {
  const c = MTG_OPTIONS.colors;
  const R = MTG_OPTIONS.report;
  const head = '商談記録：';
  const value = String(record || '').trim();
  const urls = links || [];
  // 幅は文字に合わせる（R.recordWidth まで。残りは出典の行に使う）。省略しない：入らなければ字を小さくする
  const box = (text, spans) => {
    const need = size => Math.ceil(mtgTextWidth_(text, size) / MTG_SLIDE.fit + MTG_SLIDE.padX + 2);
    let size = R.footSize;
    while (size > R.minSize && need(size) > R.recordWidth) size -= 0.5;
    return {w: Math.min(R.recordWidth, need(size)), text, size, color: c.faint, spans: spans || []};
  };
  if (!hasColumn || (!value && !urls.length)) return box(head + (hasColumn ? MTG_OPTIONS.blankText : MTG_OPTIONS.gapText));
  if (!urls.length) return box(head + value);
  let text = head;
  const spans = [];
  urls.forEach((url, i) => {
    const label = R.linkLabel + (urls.length > 1 ? (i < 20 ? String.fromCharCode(0x2460 + i) : '(' + (i + 1) + ')') : '');
    if (i) text += '　';
    spans.push({start: text.length, end: text.length + label.length, url, color: c.link, underline: true});
    text += label;
  });
  return box(text, spans);
}

/**
 * シナリオ見込額（サービスパッケージ合算の列。報告案件版のサマリーの4つ目の数字）の前回比を、行ごとに確かめる（エディタから実行する。読むだけ）。
 * シートと会議日を選ぶと、その会議日の資料が比べる「前回の時点コピー」と今のシートのシナリオ見込額を、案件（得意先＋案件名）ごとに突き合わせ、
 * 合計（失注除く）・違う案件の行と値（数値でない値は表示の文字のまま）・列が数式か（今のシート・時点コピー）を出す。得意先名・案件名は出さない（行番号だけ）
 */
function diagnoseBusinessMtgScenarioAmount() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = mtgUi_();
  const names = mtgAskSheets_(ss, ui, 'シナリオ見込額の前回比を、前回の時点コピーと行ごとに突き合わせます（読むだけ）。');
  if (!names) return;
  const response = ui.prompt(CRED_OPTIONS.menuTitle, '資料の会議日を入力してください（例：11/20）。その会議日の資料が比べる「前回」と突き合わせます。', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const text = String(response.getResponseText() || '').trim();
  const meeting = text && mtgParseDate_(text, new Date());
  if (!meeting) throw new Error('「' + text + '」を会議日として読めません。11/20 か 2026/11/20 のように入力してください。');
  const lines = mtgScenarioAmountLines_(ss, names, meeting);
  console.log(lines.join('\n'));
  ui.alert(CRED_OPTIONS.menuTitle, lines.join('\n'), ui.ButtonSet.OK);
}

/** diagnoseBusinessMtgScenarioAmount の中身（テストできるように分ける）。lines の配列 */
function mtgScenarioAmountLines_(ss, names, meeting) {
  const o = MTG_OPTIONS;
  const props = PropertiesService.getDocumentProperties();
  const scheduled = mtgScheduledPrevious_(meeting);
  // 1シートずつ、値と数式だけを読む（全シートを書式・リンクまで一度に読むと「メモリ不足」で止まった。2026/11/11）
  const api = o.run.readMode === 'api' && mtgApiAvailable_();
  const bookOf = name => (api ? mtgApiBook_(ss, [name], {records: false, light: true, status: false}) : ss);
  const lines = ['シナリオ見込額（' + String(o.columns.scenarioAmount).replace(/\s+/g, '') + '）の前回比の突き合わせ（会議日 ' + meeting + ' の資料）', ''];
  const show = v => (v == null ? '空' : mtgAmount_(v));
  names.forEach(name => {
    lines.push('■ ' + name);
    const prev = mtgPreviousOf_(props, name, meeting, scheduled).previous;
    if (!prev || !prev.copy) {
      lines.push('　前回（' + (prev ? mtgShortDate_(prev.date) : 'なし') + '）は時点コピーと比べないので、シナリオ見込額の前回比は出ません（「データなし」）。', '');
      return;
    }
    const copy = mtgOpenCopy_(prev.copy, name);
    if (copy.error) {
      lines.push('　' + copy.error, '');
      return;
    }
    const sheet = bookOf(name).getSheetByName(name);
    const now = mtgReadDeals_(sheet, DIFF_RULES[name]);
    const head = mtgCanonicalLabel_(o.columns.scenarioAmount);
    const col = mtgColumnIndex_(now.headers, 'scenarioAmount');
    if (col < 0) {
      lines.push('　今のシートに「' + o.columns.scenarioAmount + '」の列がありません。', '');
      return;
    }
    const kept = list => list.filter(d => !mtgExcludedStatus_(d.status));
    const end = mtgSum_(kept(now.deals), 'scenarioAmount');
    const start = mtgSum_(kept(copy.table.deals), 'scenarioAmount');
    lines.push('　前回：' + mtgShortDate_(prev.date) + ' の時点コピー「' + copy.title + '」',
      '　合計（失注除く）：前回 ' + mtgAmount_(start) + ' → 今 ' + mtgAmount_(end) + '（' + mtgSigned_(end - start) + '）');
    // 列が数式か（今のシート・時点コピー）。時点コピーの数式は、コピーの中で計算し直された値（本番の資料を作る仕事が、元の値に直す前に止まった・やめた など）
    const formulaCount = (sh, headers) => {
      const c = mtgColumnIndex_(headers, 'scenarioAmount');
      const rows = sh.getLastRow() - DIFF_RULES[name].headerRow;
      if (c < 0 || rows < 1) return 0;
      return sh.getRange(DIFF_RULES[name].headerRow + 1, c + 1, rows, 1).getFormulas().filter(line => String(line[0] || '').trim()).length;
    };
    let copyFormulas = 0;
    try {
      const copySheet = SpreadsheetApp.openById(prev.copy.id).getSheetByName(prev.copy.sheet || name);
      copyFormulas = formulaCount(copySheet, copy.table.headers);
    } catch (_) { /* 数えられなければ 0 のまま */ }
    lines.push('　列の中身：今のシート ' + diffColumnLetter_(col + 1) + '列は数式 ' + formulaCount(sheet, now.headers) + '行・時点コピーは数式 ' + copyFormulas + '行' +
      (copyFormulas ? '（時点コピーの数式は、コピーの中で計算し直された値です。元のシートの値に直されていません）' : ''));
    // 案件ごと（得意先＋案件名）。失注は除く
    const byKey = list => {
      const map = new Map();
      kept(list).forEach(d => { if (!map.has(d.key)) map.set(d.key, d); });
      return map;
    };
    const a = byKey(copy.table.deals);
    const b = byKey(now.deals);
    const diffs = [];
    // 数値でない値（文字・エラー。合計に入らない）は、表示の文字のまま出す（値が同じでも、どちらかが数値でなければ出す）
    const textOf = d => (d && d.scenarioAmount == null && d.cells && d.cells[head] ? d.cells[head] : '');
    const valueText = d => (textOf(d) ? '「' + textOf(d) + '」（数値でない）' : show(d.scenarioAmount));
    b.forEach((d, key) => {
      const p = a.get(key);
      if (p && (p.scenarioAmount || 0) === (d.scenarioAmount || 0) && !textOf(p) && !textOf(d)) return;
      diffs.push((p ? '前回 ' + p.row + '行目 ' + valueText(p) : '前回なし（または失注）') + ' → 今 ' + d.row + '行目 ' + valueText(d));
    });
    a.forEach((p, key) => {
      if (!b.has(key)) diffs.push('前回 ' + p.row + '行目 ' + valueText(p) + ' → 今なし（削除・失注・名前の変更）');
    });
    lines.push(diffs.length ? '　違う案件（' + diffs.length + '件）：' : '　違う案件：なし');
    diffs.slice(0, 30).forEach(t => lines.push('　　' + t));
    if (diffs.length > 30) lines.push('　　ほか ' + (diffs.length - 30) + '件');
    lines.push('');
  });
  return lines;
}
