/**
 * 小さな社長のリアル経営バトル！
 * Googleスプレッドシート自動記録 ＆ ご夫婦向けメールレポートスクリプト
 *
 * 【セットアップ手順（約5分）】
 * 1. Googleドライブで新しいスプレッドシートを作成（例：「小さな社長 けいえい傾向レポート」）
 * 2. メニューの「拡張機能」→「Apps Script」を開く
 * 3. もともと入っているコードをすべて消して、このファイルの中身をそのまま貼り付ける
 * 4. 下の RECIPIENT_EMAILS にパパ・ママのメールアドレスを記入して保存（Ctrl+S / Cmd+S）
 * 5. 上部の関数プルダウンから「setupDailyTrigger」を選んで「実行」（初回のみGoogleの権限許可が必要）
 * 6. 右上の「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *    - 実行するユーザー：自分
 *    - アクセスできるユーザー：全員
 *    →「デプロイ」を押して表示された「ウェブアプリのURL（https://script.google.com/macros/s/.../exec）」をコピー
 * 7. iPadでゲームを開き、タイトル画面下部の「保護者の方へ」→ URLを貼り付けて「URLを保存」→「今すぐシート保存＆テスト送信」で完了！
 */

// ★ここにご夫婦それぞれのメールアドレスを入力してください
const RECIPIENT_EMAILS = [
  'papa@example.com',
  'mama@example.com'
];

// メール送信タイミング：
// 'daily'      = 毎日21時ごろに「今日遊んだ分」をまとめて1通送信（遊んでいない日は送らない・おすすめ）
// 'every_play' = 1プレイ終わるたびに毎回すぐメール送信
const SEND_MODE = 'daily';

const HISTORY_SHEET_NAME = 'プレイ履歴';
const SUMMARY_SHEET_NAME = '最新傾向サマリー';

/**
 * ゲーム（iPad）からのデータ受信エンドポイント
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nowJst = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
    const todayKey = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');

    // 1. プレイ履歴シートに追記（runデータがある場合）
    if (data.run) {
      const historySheet = getOrCreateHistorySheet_(ss);
      historySheet.appendRow([
        nowJst,
        todayKey,
        data.run.shopName || '',
        data.run.rankName || '',
        data.run.outcome || '',
        data.run.endMoney || 0,
        data.run.targetMoney || 0,
        data.run.daysPlayed || 0,
        data.run.wasteCost || 0,
        data.run.upgradesBought || 0,
        data.run.topMistake || '大きなミスなし'
      ]);
    }

    // 2. 最新傾向サマリーシートを更新
    if (data.summary) {
      updateSummarySheet_(ss, nowJst, data.summary);
    }

    // 3. メール送信（テスト送信 or 毎回送信モードのとき即時送信）
    if (data.eventType === 'manual_report') {
      sendReportEmail_(
        '【小さな社長】けいえい傾向レポート（テスト・最新まとめ）',
        buildReportBody_(ss, nowJst, data.summary, data.run ? [data.run] : [], true)
      );
    } else if (SEND_MODE === 'every_play' && data.run) {
      sendReportEmail_(
        `【小さな社長】プレイ完了レポート（${data.run.shopName}：${data.run.outcome}）`,
        buildReportBody_(ss, nowJst, data.summary, [data.run], false)
      );
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 毎日21時に自動実行される「1日まとめレポート」送信関数
 * （今日1回以上遊んだ日だけご夫婦へ送信します）
 */
function sendDailySummaryEmail() {
  if (SEND_MODE !== 'daily') return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const historySheet = ss.getSheetByName(HISTORY_SHEET_NAME);
  if (!historySheet || historySheet.getLastRow() <= 1) return;

  const todayKey = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
  const nowJst = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const rows = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 11).getValues();

  const todaysRuns = rows
    .filter(r => String(r[1]) === todayKey)
    .map(r => ({
      date: r[0],
      shopName: r[2],
      rankName: r[3],
      outcome: r[4],
      endMoney: r[5],
      targetMoney: r[6],
      daysPlayed: r[7],
      wasteCost: r[8],
      upgradesBought: r[9],
      topMistake: r[10]
    }));

  // 今日遊んでいない日はメールを送らない
  if (todaysRuns.length === 0) return;

  const summary = readSummaryFromSheet_(ss);
  const subject = `【小さな社長】今日のけいえい傾向レポート（${todaysRuns.length}回プレイ）`;
  const body = buildReportBody_(ss, nowJst, summary, todaysRuns, false);
  sendReportEmail_(subject, body);
}

/**
 * 毎日21時（日本時間）に自動メール送信するトリガーを登録する関数
 * ★最初のセットアップ時に1回だけ実行してください
 */
function setupDailyTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'sendDailySummaryEmail') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('sendDailySummaryEmail')
    .timeBased()
    .atHour(21)
    .everyDays(1)
    .inTimezone('Asia/Tokyo')
    .create();
  Logger.log('毎日21時の自動レポートトリガーを設定しました！');
}

// =========================================
// 内部ヘルパー関数
// =========================================
function getOrCreateHistorySheet_(ss) {
  let sheet = ss.getSheetByName(HISTORY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(HISTORY_SHEET_NAME);
    sheet.appendRow([
      '記録日時', '日付キー', 'お店', '社長ランク', '結果',
      '最終資金(円)', '目標資金(円)', '営業日数', '廃棄ロス(円)', '投資数', '主なつまずき'
    ]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#FFF4D2');
  }
  return sheet;
}

function updateSummarySheet_(ss, nowJst, s) {
  let sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SUMMARY_SHEET_NAME);
  }
  sheet.clear();
  const rows = [
    ['項目', '最新の分析結果'],
    ['最終更新日時', nowJst],
    ['累計プレイ回数', `${s.totalPlays || 0} 回（クリア ${s.totalClears || 0} 回）`],
    ['累計営業日数', `${s.totalDaysPlayed || 0} 日`],
    ['獲得王冠数', `${s.crowns || 0} / 9`],
    ['ねだん設定の傾向', `${s.priceType || ''}：${s.priceNote || ''}`],
    ['仕入れのクセ', `${s.stockType || ''}：${s.stockNote || ''}`],
    ['設備投資の活用', s.investNote || ''],
    ['雨の日の調整上手率', s.rainRate || ''],
    ['原価アップ日の黒字率', s.costUpRate || ''],
    ['よくつまずくポイント TOP3', (s.topMistakes && s.topMistakes.length) ? s.topMistakes.join(' / ') : 'まだなし'],
    ['おうち・お店での声かけヒント', (s.talkTips && s.talkTips.length) ? s.talkTips.join('\n') : '']
  ];
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#D8F3DC');
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 560);
  sheet.getRange(1, 1, rows.length, 2).setWrap(true);
}

function readSummaryFromSheet_(ss) {
  const sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 12) return null;
  const vals = sheet.getRange(2, 2, 11, 1).getValues().map(r => r[0]);
  return {
    totalPlaysText: vals[1],
    totalDaysText: vals[2],
    crownsText: vals[3],
    priceText: vals[4],
    stockText: vals[5],
    investText: vals[6],
    rainRate: vals[7],
    costUpRate: vals[8],
    topMistakesText: vals[9],
    talkTipsText: vals[10]
  };
}

function buildReportBody_(ss, nowJst, summary, runs, isManual) {
  const lines = [];
  lines.push('こんにちは！『小さな社長のリアル経営バトル！』からのレポートです。');
  lines.push(`（更新日時：${nowJst}）`);
  lines.push('');

  if (runs && runs.length > 0) {
    lines.push(isManual ? '■ 直近のプレイ結果' : `■ 今日のプレイ結果（${runs.length}回）`);
    runs.forEach((r, idx) => {
      lines.push(
        `  ${idx + 1}. ${r.shopName}（${r.rankName}）→【${r.outcome}】` +
        ` 最終資金 ${Number(r.endMoney).toLocaleString()}円 / 目標 ${Number(r.targetMoney).toLocaleString()}円` +
        `（廃棄ロス ${Number(r.wasteCost).toLocaleString()}円・投資${r.upgradesBought}個・課題：${r.topMistake}）`
      );
    });
    lines.push('');
  }

  if (summary) {
    lines.push('■ 最近の経営スタイル傾向');
    if (summary.totalPlaysText) {
      lines.push(`・累計プレイ：${summary.totalPlaysText} / 営業 ${summary.totalDaysText} / 王冠 ${summary.crownsText}`);
      lines.push(`・ねだん設定：${summary.priceText}`);
      lines.push(`・仕入れのクセ：${summary.stockText}`);
      lines.push(`・設備投資：${summary.investText}`);
      lines.push(`・雨の日の調整上手率：${summary.rainRate}`);
      lines.push(`・原価アップ日の黒字率：${summary.costUpRate}`);
      lines.push(`・よくつまずくポイント：${summary.topMistakesText}`);
      lines.push('');
      lines.push('■ 今日のおうち・お店での声かけヒント');
      lines.push(summary.talkTipsText);
    } else {
      lines.push(`・累計プレイ：${summary.totalPlays}回（クリア ${summary.totalClears}回） / 営業 ${summary.totalDaysPlayed}日 / 王冠 ${summary.crowns}/9`);
      lines.push(`・ねだん設定：${summary.priceType}（${summary.priceNote}）`);
      lines.push(`・仕入れのクセ：${summary.stockType}（${summary.stockNote}）`);
      lines.push(`・設備投資：${summary.investNote}`);
      lines.push(`・雨の日の調整上手率：${summary.rainRate}`);
      lines.push(`・原価アップ日の黒字率：${summary.costUpRate}`);
      lines.push(`・よくつまずくポイント：${(summary.topMistakes && summary.topMistakes.length) ? summary.topMistakes.join(' / ') : 'まだなし'}`);
      lines.push('');
      lines.push('■ 今日のおうち・お店での声かけヒント');
      (summary.talkTips || []).forEach(t => lines.push(t));
    }
    lines.push('');
  }

  lines.push('■ スプレッドシートでくわしく見る');
  lines.push(ss.getUrl());
  return lines.join('\n');
}

function sendReportEmail_(subject, body) {
  const validEmails = RECIPIENT_EMAILS
    .map(e => String(e || '').trim())
    .filter(e => e && e.includes('@') && !e.includes('example.com'));

  if (validEmails.length === 0) {
    Logger.log('RECIPIENT_EMAILS に有効なメールアドレスが設定されていません。');
    return;
  }

  // ご夫婦それぞれに送信
  validEmails.forEach(email => {
    MailApp.sendEmail({
      to: email,
      subject: subject,
      body: body
    });
  });
}
