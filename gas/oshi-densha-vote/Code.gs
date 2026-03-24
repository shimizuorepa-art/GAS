// ============================================================
// 花の推し電 人気投票 - Google Apps Script
// ============================================================
// セットアップ手順:
// 1. 下記スプレッドシートを開く
//    https://docs.google.com/spreadsheets/d/1NL172MSypIqv6_ziIjCm1FTjsynx4QrfVOnTD-utBbI/edit
// 2. 拡張機能 > Apps Script を開く
// 3. このコードを Code.gs に貼り付ける
// 4. Form.html・Results.html を HTMLファイルとして追加
// 5. デプロイ > 新しいデプロイ > ウェブアプリ
//    実行ユーザー: 自分 / アクセス: 全員
// ============================================================

// バインドされたスプレッドシートを使用（openById不要）
const SHEET_NAME = '投票';

// 編成データ
const TRAINS = [
  { id: '1807', number: '1807号', flower: '菜の花',    color: '#F9C013', bg: '#FFFDE7', emoji: '🌼', tag: '今のイチオシ！',  tagColor: '#e53935' },
  { id: '1806', number: '1806号', flower: 'しでこぶし', color: '#AB47BC', bg: '#F3E5F5', emoji: '🌸', tag: '今のイチオシ！',  tagColor: '#e53935' },
  { id: '1809', number: '1809号', flower: '桜',        color: '#F06292', bg: '#FCE4EC', emoji: '🌸', tag: 'もうすぐ見頃！', tagColor: '#f57c00' },
  { id: '1810', number: '1810号', flower: '菊',        color: '#FF8F00', bg: '#FFF3E0', emoji: '🏵️', tag: '渥美半島の魂',  tagColor: '#1565c0' },
  { id: '1801', number: '1801号', flower: 'ばら',      color: '#E53935', bg: '#FFEBEE', emoji: '🌹', tag: '花の女王',      tagColor: '#1565c0' },
  { id: '1803', number: '1803号', flower: 'つつじ',    color: '#EC407A', bg: '#FCE4EC', emoji: '🌷', tag: '街を彩る花',    tagColor: '#1565c0' },
  { id: '1804', number: '1804号', flower: 'ひまわり',  color: '#FFC107', bg: '#FFFDE7', emoji: '🌻', tag: '夏の主役',      tagColor: '#1565c0' },
  { id: '1802', number: '1802号', flower: 'はまぼう',  color: '#8D6E63', bg: '#EFEBE9', emoji: '🌼', tag: '夏の海岸の花',  tagColor: '#1565c0' },
  { id: '1805', number: '1805号', flower: '菖蒲',      color: '#7B1FA2', bg: '#F3E5F5', emoji: '💜', tag: '初夏の彩り',    tagColor: '#1565c0' },
  { id: '1808', number: '1808号', flower: '椿',        color: '#388E3C', bg: '#E8F5E9', emoji: '🌿', tag: '冬の癒やし',    tagColor: '#1565c0' },
];

// ページルーティング
function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : 'form';

  let template;
  if (page === 'results') {
    template = HtmlService.createTemplateFromFile('Results');
    template.trains = TRAINS;
    template.formUrl = ScriptApp.getService().getUrl();
    return template.evaluate()
      .setTitle('🌸 花の推し電 人気投票 結果発表！')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  template = HtmlService.createTemplateFromFile('Form');
  template.trains = TRAINS;
  template.resultsUrl = ScriptApp.getService().getUrl() + '?page=results';
  return template.evaluate()
    .setTitle('🚃 花の推し電 人気投票！')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 投票を記録する
function submitVote(trainId) {
  try {
    const sheet = getOrCreateSheet();
    const train = TRAINS.find(t => t.id === trainId);
    if (!train) throw new Error('不正な編成IDです');

    sheet.appendRow([
      new Date(),
      trainId,
      train.number,
      train.flower,
    ]);

    return { success: true, message: '投票ありがとうございました！' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// 投票結果を取得する
function getVoteResults() {
  try {
    const sheet = getOrCreateSheet();
    const data = sheet.getDataRange().getValues();

    // カウント初期化
    const counts = {};
    TRAINS.forEach(t => { counts[t.id] = 0; });

    // 集計（1行目はヘッダー）
    for (let i = 1; i < data.length; i++) {
      const id = String(data[i][1]);
      if (counts[id] !== undefined) counts[id]++;
    }

    const total = Object.values(counts).reduce((a, b) => a + b, 0);
    const max = Math.max(...Object.values(counts));

    // 結果配列を作成（票数降順）
    const results = TRAINS.map(t => ({
      ...t,
      votes: counts[t.id],
      percent: total > 0 ? Math.round((counts[t.id] / total) * 100) : 0,
      barWidth: max > 0 ? Math.round((counts[t.id] / max) * 100) : 0,
    }));

    results.sort((a, b) => b.votes - a.votes);

    return { success: true, results, total };
  } catch (err) {
    return { success: false, message: err.message, results: [], total: 0 };
  }
}

// シートを取得または作成
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['投票日時', '編成ID', '編成名', '花の名前']);
    sheet.setFrozenRows(1);
    // ヘッダー書式
    sheet.getRange(1, 1, 1, 4)
      .setBackground('#3B82F6')
      .setFontColor('#fff')
      .setFontWeight('bold');
  }
  return sheet;
}
