// スプレッドシートのシート名
const SHEET_NAME = '記録';
const POEMS_SHEET_NAME = '百人一首リスト';

/**
 * WebアプリにアクセスがあったときにHTMLを返す
 */
function doGet(e) {
  try {
    // 記録用シートがなければ作成する
    prepareSheet();
    // 百人一首リストシートがなければ作成を促す
    preparePoemsSheet();

    // テンプレートを使用してHTMLを生成
    const template = HtmlService.createTemplateFromFile('index.html');
    
    // スプレッドシートから歌データを取得してHTMLに渡す
    // データがない場合は、HTML側のフォールバックデータが使われるように空配列を渡す
    try {
      template.poems = getPoemsFromSheet();
    } catch (error) {
      Logger.log(`歌データの取得に失敗: ${error.message}`);
      template.poems = [];
    }

    // ハイスコアを取得してHTMLに渡す
    try {
      template.highScores = getHighScores();
    } catch (error) {
      Logger.log(`ハイスコアの取得に失敗: ${error.message}`);
      template.highScores = { beginner: [], intermediate: [], advanced: [] };
    }

    return template.evaluate() // evaluate()でテンプレートを実行
        .setTitle('百人一首 タイムアタック')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    Logger.log(`doGetで致命的なエラーが発生しました: ${err.toString()}\n${err.stack}`);
    // エラーが発生した場合、真っ白な画面の代わりにエラーメッセージを表示する
    return HtmlService.createHtmlOutput(
      `<h1>アプリケーションエラー</h1><p>ページの読み込み中に問題が発生しました。管理者にご連絡ください。</p><pre>${err.toString()}</pre>`
    ).setTitle('エラー');
  }
}

/**
 * このスクリプトが紐付いているスプレッドシートに記録用シートを準備する。
 * 存在しない場合は新規作成する。
 */
function prepareSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    const message = 'このスクriptはGoogleスプレッドシートに紐付けて実行する必要があります。スタンドアロン環境では動作しません。';
    Logger.log(message);
    throw new Error(message);
  }

  // --- 「記録」シートを取得または新規作成 ---
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (sheet) {
    // シートが既に存在すれば、何もしない
    return;
  }
  
  // シートが存在しない場合は、新しいシートを挿入
  sheet = spreadsheet.insertSheet(SHEET_NAME);
  Logger.log(`「${SHEET_NAME}」シートを新規作成しました。`);

  // --- ヘッダー行を書き込む ---
  // 新規作成したので、ヘッダーを書き込む
  sheet.appendRow(['記録日時', 'クリアタイム(秒)', '名前', '難易度']);
  // A-D列の幅を自動調整して見やすくする
  sheet.autoResizeColumns(1, 4);
  Logger.log(`「${SHEET_NAME}」シートにヘッダーを書き込みました。`);
}

/**
 * 百人一首リストシートが存在するか確認し、なければヘッダーを作成する。
 * ユーザーがデータを入力するのを補助する。
 */
function preparePoemsSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(POEMS_SHEET_NAME);
  if (sheet) {
    return; // 存在すれば何もしない
  }
  
  // シートが存在しない場合は、新しいシートを作成してヘッダーを書き込む
  sheet = spreadsheet.insertSheet(POEMS_SHEET_NAME);
  const headers = ['番号', '上の句', '下の句', '読み'];
  sheet.appendRow(headers);
  sheet.getRange('A1:D1').setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 4);
  Logger.log(`「${POEMS_SHEET_NAME}」シートを新規作成しました。このシートに百人一首のデータを入力してください。`);
}

/**
 * スプレッドシートから百人一首のデータを取得する
 * @returns {Array<Object>} 歌データの配列
 */
function getPoemsFromSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(POEMS_SHEET_NAME);
  if (!sheet) {
    throw new Error(`シート「${POEMS_SHEET_NAME}」が見つかりません。`);
  }
  
  // 2行目から最終行までのデータを取得 (ヘッダーを除く)
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return []; // データ行がなければ空の配列を返す
  }
  const dataRange = sheet.getRange(2, 1, lastRow - 1, 4);
  const values = dataRange.getValues();
  
  const poems = values.map(row => {
    // 行が空、またはIDがない場合はスキップ
    if (!row[0]) {
      return null;
    }
    return {
      id: row[0],         // A列: 番号
      kami_no_ku: row[1], // B列: 上の句
      shimo_no_ku: row[2],// C列: 下の句
      yomi: row[3]        // D列: 読み
    };
  }).filter(p => p !== null); // nullになった要素を除外
  
  return poems;
}

/**
 * 記録シートからハイスコア（トップ5）を取得する
 * @returns {Object} 難易度別のハイスコアオブジェクト
 */
function getHighScores() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) {
      Logger.log(`シート「${SHEET_NAME}」が見つからないため、ハイスコアは取得できませんでした。`);
      return { beginner: [], intermediate: [], advanced: [] };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { beginner: [], intermediate: [], advanced: [] }; // ヘッダーのみの場合はデータなし
    }

    // B列からD列（タイム, 名前, 難易度）のデータを取得
    const data = sheet.getRange(2, 2, lastRow - 1, 3).getValues();

    const allScores = data.map(row => {
      const time = parseFloat(row[0]);
      const name = row[1] || '名無し'; // 名前が空なら「名無し」
      const difficulty = row[2] || 'intermediate'; // 難易度がないデータは中級とみなす
      return { time, name, difficulty };
    }).filter(score => !isNaN(score.time));

    // 難易度ごとにスコアをグループ化
    const groupedScores = allScores.reduce((acc, score) => {
      const diff = score.difficulty;
      if (!acc[diff]) {
        acc[diff] = [];
      }
      acc[diff].push(score);
      return acc;
    }, {});

    const highScores = {
      beginner: [],
      intermediate: [],
      advanced: []
    };

    // 各難易度でソートして上位5件を取得
    for (const diff in highScores) {
      if (groupedScores[diff]) {
        highScores[diff] = groupedScores[diff].sort((a, b) => a.time - b.time).slice(0, 5);
      }
    }

    return highScores;
  } catch (e) {
    Logger.log(`ハイスコアの取得中にエラーが発生しました: ${e.toString()}`);
    return { beginner: [], intermediate: [], advanced: [] }; // エラー時は空のオブジェクトを返す
  }
}

/**
 * 指定されたタイムがハイスコア（上位5位以内）に入るか判定する
 * @param {number} timeInSeconds - クリアタイム（秒）
 * @param {string} difficulty - 難易度
 * @returns {boolean} ハイスコアであればtrue、そうでなければfalse
 */
function checkIfHighScore(timeInSeconds, difficulty) {
  try {
    const highScores = getHighScores();
    const difficultyScores = highScores[difficulty] || [];
    const newTime = parseFloat(timeInSeconds);

    // スコアが5件未満、または新しいタイムが5位のタイムより速ければハイスコア
    return difficultyScores.length < 5 || newTime < difficultyScores[4].time;
  } catch (e) {
    Logger.log(`checkIfHighScoreでエラーが発生しました: ${e.toString()}`);
    return false; // エラー時は安全のためfalseを返す
  }
}

/**
 * クライアントサイドからタイムを受け取り、スプレッドシートに記録する
 * @param {number} timeInSeconds - クリアタイム（秒）
 * @param {string} name - プレイヤー名
 * @param {string} difficulty - 難易度
 * @return {string} 成功メッセージ
 */
function recordTime(timeInSeconds, name, difficulty) {
  try {
    prepareSheet();

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);

    if (!sheet) {
      throw new Error(`シート「${SHEET_NAME}」が見つかりません。prepareSheetが正常に動作しませんでした。`);
    }

    // ハイスコアかどうかを判定
    const highScores = getHighScores();
    const difficultyScores = highScores[difficulty] || [];
    const newTime = parseFloat(timeInSeconds);

    if (difficultyScores.length < 5 || newTime < difficultyScores[4].time) {
      // ハイスコアの場合のみ記録
      const playerName = (typeof name === 'string' && name.trim()) ? name.trim().slice(0, 20) : '名無し';
      const gameDifficulty = ['beginner', 'intermediate', 'advanced'].includes(difficulty) ? difficulty : 'intermediate';
      sheet.appendRow([new Date(), newTime, playerName, gameDifficulty]);
      return `ハイスコア記録成功: ${timeInSeconds}秒`;
    } else {
      // ハイスコア圏外の場合
      return `記録完了: ${timeInSeconds}秒 (ハイスコア圏外)`;
    }
  } catch (e) {
    Logger.log(`記録に失敗しました: ${e.toString()}`);
    throw new Error(`サーバー側で記録に失敗しました: ${e.message}`);
  }
}
