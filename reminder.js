// LINE Developersで取得したチャネルアクセストークンを設定
const LINE_ACCESS_TOKEN = ''; // ここにLINEアクセストークンを貼り付ける

const weatherURL = '';

const WEATHER_CODE_EMOJI_MAP = {
  0: '☀️', // 快晴
  1: '🌤️', // 主に晴れ
  2: '⛅', // 部分的に曇り
  3: '☁️', // 曇り
  45: '🌫️', // 霧
  48: '🌫️', // 霧氷
  51: '🌧️', // 霧雨
  53: '🌧️', // 並雨
  55: '🌧️', // 激しい霧雨
  56: '🌨️', // 着氷性の霧雨
  57: '🌨️', // 激しい着氷性の霧雨
  61: '☔', // 小雨
  63: '🌧️', // 並雨
  65: '⛈️', // 大雨
  66: '🌨️', // 着氷性の雨
  67: '🌨️', // 激しい着氷性の雨
  71: '❄️', // 小雪
  73: '❄️', // 並雪
  75: '❄️', // 大雪
  77: '🌨️', // 細雪
  80: '🌦️', // にわか雨
  81: '🌦️', // にわか雨
  82: '🌧️', // 激しいにわか雨
  85: '🌨️', // にわか雪
  86: '🌨️', // にわか雪
  95: '⛈️', // 雷雨（軽い、または中程度）
  96: '🌩️', // 雷雨（軽い雹を伴う）
  99: '🌩️'  // 雷雨（激しい雹を伴う）
};

/**
 * WMO天気コードを対応する絵文字に変換します。
 * @param {number} code WMO天気コード
 * @returns {string} 天気を表す絵文字
 */
function getWeatherEmoji(code) {
  return WEATHER_CODE_EMOJI_MAP[code] || '❓'; // マッピングがない場合は「？」を返す
}

/**
 * Open-Meteo APIから今日の天気情報を取得します。
 * @returns {object|null} 今日の天気情報 (condition, highTemp, lowTemp) または null
 */
function getTodaysWeather() {
  const url = 'https://api.open-meteo.com/v1/forecast?latitude=35.492457278665164&longitude=133.08646868096125&daily=temperature_2m_max,temperature_2m_min,weather_code&timezone=Asia%2FTokyo';

  try {
    const response = UrlFetchApp.fetch(url);
    const json = JSON.parse(response.getContentText());

    const dailyData = json.daily;
    if (!dailyData || !dailyData.time || dailyData.time.length === 0) {
      Logger.log("天気データが見つかりません。");
      return null;
    }

    const today = new Date();
    // 日付を YYYY-MM-DD 形式にフォーマット
    const todayFormatted = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');

    // 今日の日付がdaily.time配列のどこにあるかを探す
    const todayIndex = dailyData.time.findIndex(dateStr => dateStr === todayFormatted);

    if (todayIndex !== -1) {
      const weatherCode = dailyData.weather_code[todayIndex];
      const maxTemp = dailyData.temperature_2m_max[todayIndex];
      const minTemp = dailyData.temperature_2m_min[todayIndex];

      return {
        condition: getWeatherEmoji(weatherCode),
        highTemp: `${maxTemp}°C`,
        lowTemp: `${minTemp}°C`
      };
    } else {
      Logger.log("今日の天気予報が見つかりませんでした。");
      return null;
    }

  } catch (e) {
    Logger.log("天気情報の取得中にエラーが発生しました: " + e.toString());
    return null;
  }
}


function sendDailyMenu() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheets()[0]; // 最初のシート（献立データがあるシート）を取得
  const today = new Date();
  const year = today.getFullYear();
  const month = (today.getMonth() + 1).toString().padStart(2, '0'); // 月を2桁表示に
  const day = today.getDate().toString().padStart(2, '0'); // 日を2桁表示に
  const todayDateStr = `${year}${month}${day}`; // 'YYYYMMDD'形式

  const data = sheet.getDataRange().getValues();

  // 天気情報の追加
  let menuMessage = `今日の献立です！${weatherInfo.condition}\n${weatherInfo.highTemp}/${weatherInfo.lowTemp}\n\n`;
  let foundMenu = false;



  // ヘッダー行をスキップしてデータを処理
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateInSheet = row[0].toString().replace(/-/g, ''); // スプレッドシートの日付も'YYYYMMDD'形式に変換（もしハイフンが含まれていたら削除）

    if (dateInSheet === todayDateStr) {
      menuMessage += ``;
      // 献立1から最後の献立までをメッセージに追加（日付列以降のデータをすべて献立とみなす）
      for (let j = 1; j < row.length; j++) {
        if (row[j]) { // データが存在する場合のみ追加
          menuMessage += `・${row[j]}\n`;
        }
      }
      foundMenu = true;
      break; // 今日の献立が見つかったらループを終了
    }
  }

  if (foundMenu) {
      // メッセージの最終行に不要な改行があれば削除
      if (menuMessage.endsWith('\n')) {
          menuMessage = menuMessage.slice(0, -1);
      }
      // LINEにメッセージを送信
      pushMessageToLine(menuMessage);
      // console.log(menuMessage)
  }
}

function pushMessageToLine(message) {
  const url = 'https://api.line.me/v2/bot/message/broadcast'; // ブロードキャストAPIを使用
  // または特定ユーザーに送る場合: 'https://api.line.me/v2/bot/message/push'
  // その場合、以下のheadersとpayloadに'to'フィールドを追加する必要あり

  const headers = {
    'Content-Type': 'application/json; charset=UTF-8',
    'Authorization': 'Bearer ' + LINE_ACCESS_TOKEN,
  };

  const postData = {
    'messages': [
      {
        'type': 'text',
        'text': message,
      },
    ],
  };

  const options = {
    'method': 'post',
    'headers': headers,
    'payload': JSON.stringify(postData),
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    Logger.log(response.getContentText());
  } catch (e) {
    Logger.log(e.toString());
  }
}

// 認証テスト用の関数（任意）
function testSendDailyMenu() {
  sendDailyMenu();
}

function sendBentoReminders() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheets()[1]; // 2つ目のシートを取得
  const data = sheet.getDataRange().getValues();
  
  const today = new Date();
  today.setHours(0, 0, 0, 0); // 時刻を無視するために午前0時に設定
  
  const oneDay = 24 * 60 * 60 * 1000; // 1日のミリ秒
  
  let bentoDayFound = false;

  // ヘッダー行がないため、i=0からデータを処理
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const bentoDateStr = row[0]; // お弁当の日の文字列（A列）

    // セルにデータが存在するかチェック
    if (bentoDateStr) {
      // YYYYMMDD形式の文字列をDateオブジェクトに変換
      const year = parseInt(bentoDateStr.toString().substring(0, 4), 10);
      const month = parseInt(bentoDateStr.toString().substring(4, 6), 10) - 1; // 月は0から始まるため-1
      const day = parseInt(bentoDateStr.toString().substring(6, 8), 10);
      
      const bentoDate = new Date(year, month, day);
      bentoDate.setHours(0, 0, 0, 0); // 時刻を無視

      const diffTime = bentoDate.getTime() - today.getTime();
      const diffDays = Math.round(diffTime / oneDay); // 日数の差を計算

      let message = '';

      // 当日かどうかのチェック
      if (diffDays === 0) {
        message = '🍱今日はお弁当の日です！準備お疲れ様でした！🍱';
        pushMessageToLine(message);
        bentoDayFound = true;
        break; // 当日メッセージは一度送ったら終了
      }
      
      // 前日かどうかのチェック
      if (diffDays === 1) {
        message = '🍱明日はお弁当です🍱';
        pushMessageToLine(message);
        bentoDayFound = true;
        break; // 前日メッセージは一度送ったら終了
      }
      
      // 1つ前の週の金曜日のチェック
      // 今日が金曜日(5)であり、かつ来週がお弁当の日かどうか
      // 差分が3日～7日（例: 金曜日から月曜日: 3日, 金曜日から金曜日: 7日）
      if (today.getDay() === 5 && diffDays > 2 && diffDays <= 7) {
        message = '🍱来週はお弁当です🍱';
        pushMessageToLine(message);
        bentoDayFound = true;
        break; // 来週のリマインドは一度送ったら終了
      }
    }
  }
  
  if (!bentoDayFound) {
    Logger.log("今日は送信すべきお弁当のリマインドがありませんでした。");
  }
}

