// ==========================================
// スプレッドシート列番号の設定
// ==========================================
const COL = {
  TIMESTAMP: 1, // A列: タイムスタンプ
  EMAIL: 2,     // B列: メールアドレス（フォームの「確認済み」収集で自動記録）
  ID: 3,        // C列: 放送装置ID（4桁）
  MESSAGE: 4,   // D列: 放送原稿
  TIMING: 5,    // E列: タイミング
  DATE: 6,      // F列: 放送日
  TIME: 7,      // G列: 放送時刻
  STATUS: 8     // H列: ステータス（実行結果＋操作者記録）
};

/**
 * フォーム送信時に実行されるメイン処理
 */
function onFormSubmit(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("フォームの回答 1");
  const row = sheet.getLastRow();
  
  // フォーム入力値の取得
  const submitterEmail = sheet.getRange(row, COL.EMAIL).getDisplayValue().trim().toLowerCase();
  const broadcastId = sheet.getRange(row, COL.ID).getDisplayValue().trim();
  const message = sheet.getRange(row, COL.MESSAGE).getValue().toString();
  const timing = sheet.getRange(row, COL.TIMING).getValue().toString();

  // 1. 許可ユーザーチェック（「許可ユーザー」シートと照合）
  const authorizedUserName = getAuthorizedUserName(ss, submitterEmail);
  if (!authorizedUserName) {
    maskIdCell(sheet, row);
    sheet.getRange(row, COL.STATUS).setValue(`🚫 拒否: 未許可ユーザー (${submitterEmail || "メール未取得"})`);
    return;
  }

  // 操作者ラベル（例: "山田太郎 <taro@example.com>"）
  const operatorLabel = `${authorizedUserName} <${submitterEmail}>`;

  // 2. IDの簡易バリデーション
  const cleanId = broadcastId.replace(/[^0-9*#]/g, "");
  if (!cleanId) {
    sheet.getRange(row, COL.STATUS).setValue(`❌ エラー: ID不正 [操作: ${operatorLabel}]`);
    return;
  }
  
  // 3. 「今すぐ放送する」の場合
  if (timing.includes("今すぐ")) {
    if (isForbiddenTime(new Date())) {
      maskIdCell(sheet, row);
      sheet.getRange(row, COL.STATUS).setValue(`❌ エラー: 02:35〜02:45は放送不可 [操作: ${operatorLabel}]`);
      return;
    }

    sheet.getRange(row, COL.STATUS).setValue(`発信処理中... [操作: ${operatorLabel}]`);
    const success = callTwilio(message, cleanId);
    
    // セキュリティ対策: 発信試行後にシート上のIDを即座にマスク
    maskIdCell(sheet, row);

    const nowStr = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm");
    sheet.getRange(row, COL.STATUS).setValue(
      success
        ? `✅ 即時放送登録完了: ${nowStr} [実行者: ${operatorLabel}]`
        : `❌ 発信失敗: ${nowStr} [実行者: ${operatorLabel}]`
    );
    return;
  }

  // 4. 「日時を設定して放送する」の場合
  const scheduledTime = buildScheduledDate(sheet, row);
  
  if (isForbiddenTime(scheduledTime)) {
    maskIdCell(sheet, row);
    sheet.getRange(row, COL.STATUS).setValue(`❌ 予約不可: 02:35〜02:45は放送禁止時間帯 [操作: ${operatorLabel}]`);
    return;
  }

  const scheduledStr = Utilities.formatDate(scheduledTime, "Asia/Tokyo", "yyyy/MM/dd HH:mm");

  ScriptApp.newTrigger("executeScheduledBroadcast")
    .timeBased()
    .at(scheduledTime)
    .create();

  sheet.getRange(row, COL.STATUS).setValue(`⏰ 予約完了: ${scheduledStr} [予約者: ${operatorLabel}]`);
}

/**
 * 「許可ユーザー」シートからメールアドレスを照合し、許可されていれば氏名（未設定ならメール）を返す
 * 未登録の場合は null を返す
 */
function getAuthorizedUserName(ss, email) {
  if (!email) return null;
  const authSheet = ss.getSheetByName("許可ユーザー");
  if (!authSheet) {
    Logger.log("警告: 「許可ユーザー」シートが見つかりません");
    return null;
  }

  const data = authSheet.getDataRange().getDisplayValues();
  // 1行目は見出しとみなして2行目（i = 1）から検索
  for (let i = 1; i < data.length; i++) {
    const allowedEmail = data[i][0].trim().toLowerCase();
    const userName = data[i][1] ? data[i][1].trim() : "";
    if (allowedEmail && allowedEmail === email) {
      return userName || email;
    }
  }
  return null;
}

/**
 * セキュリティ対策: スプレッドシート上のIDセルをマスク（消去）する関数
 */
function maskIdCell(sheet, row) {
  sheet.getRange(row, COL.ID).setValue("****");
}

/**
 * 放送禁止時間帯（毎日 02:35〜02:45）かどうかを判定する関数
 */
function isForbiddenTime(dateObj) {
  const hours = dateObj.getHours();
  const minutes = dateObj.getMinutes();
  return (hours === 2 && minutes >= 35 && minutes <= 45);
}

/**
 * スプレッドシートの「表示文字列」から直接年月日・時分を安全に組み立てる関数
 */
function buildScheduledDate(sheet, row) {
  const dateStr = sheet.getRange(row, COL.DATE).getDisplayValue().trim();
  const timeStr = sheet.getRange(row, COL.TIME).getDisplayValue().trim();

  const dateParts = dateStr.split(/[\/\-]/);
  const year = parseInt(dateParts[0], 10);
  const month = parseInt(dateParts[1], 10) - 1;
  const day = parseInt(dateParts[2], 10);

  const timeParts = timeStr.split(":");
  const hours = parseInt(timeParts[0], 10);
  const minutes = parseInt(timeParts[1], 10);
  const seconds = timeParts.length > 2 ? parseInt(timeParts[2], 10) : 0;

  return new Date(year, month, day, hours, minutes, seconds);
}

/**
 * 予約時刻になったら呼び出される関数
 */
function executeScheduledBroadcast(e) {
  cleanupCurrentTrigger(e);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("フォームの回答 1");
  const data = sheet.getDataRange().getDisplayValues();
  const now = new Date();
  
  for (let i = 1; i < data.length; i++) {
    const submitterEmail = data[i][COL.EMAIL - 1].trim().toLowerCase();
    const rawId = data[i][COL.ID - 1].trim();
    const text = data[i][COL.MESSAGE - 1];
    const status = data[i][COL.STATUS - 1] ? data[i][COL.STATUS - 1].toString() : "";
    
    if (status.indexOf("⏰ 予約完了") !== -1 && status.indexOf("中止") === -1) {
      const rowNum = i + 1;

      // 予約実行直前にも許可リストを再検証（予約後に権限剥奪されたケース対策）
      const authorizedUserName = getAuthorizedUserName(ss, submitterEmail);
      if (!authorizedUserName) {
        maskIdCell(sheet, rowNum);
        sheet.getRange(rowNum, COL.STATUS).setValue(`🚫 予約実行中止: 許可リストから除外済み (${submitterEmail})`);
        break;
      }

      const operatorLabel = `${authorizedUserName} <${submitterEmail}>`;
      sheet.getRange(rowNum, COL.STATUS).setValue(`発信処理中... [予約者: ${operatorLabel}]`);
      
      const cleanId = rawId.replace(/[^0-9*#]/g, "");
      const success = callTwilio(text, cleanId);
      
      maskIdCell(sheet, rowNum);

      const nowStr = Utilities.formatDate(now, "Asia/Tokyo", "yyyy/MM/dd HH:mm");
      if (success) {
        sheet.getRange(rowNum, COL.STATUS).setValue(`✅ 予約放送完了: ${nowStr} [予約者: ${operatorLabel}]`);
      } else {
        sheet.getRange(rowNum, COL.STATUS).setValue(`❌ 予約発信エラー: ${nowStr} [予約者: ${operatorLabel}]`);
      }
      break;
    }
  }
}

/**
 * 発火済みのトリガー単体を特定して自動削除する
 */
function cleanupCurrentTrigger(e) {
  if (e && e.triggerUid) {
    const triggers = ScriptApp.getProjectTriggers();
    for (const trigger of triggers) {
      if (trigger.getUniqueId() === e.triggerUid) {
        ScriptApp.deleteTrigger(trigger);
        return;
      }
    }
  }
}

/**
 * 小松市地区放送装置（遠隔操作装置）のガイダンス手順に沿って自動操作・録音を行う処理
 */
function callTwilio(text, broadcastId) {
  const props = PropertiesService.getScriptProperties().getProperties();
  const accountSid = props.TWILIO_ACCOUNT_SID;
  const authToken = props.TWILIO_AUTH_TOKEN;
  const fromPhone = props.TWILIO_FROM_PHONE;
  const toPhone = props.BROADCAST_DESTINATION_PHONE;
  const targetId = broadcastId || "9999";

  const url = `https://api.twilio.com/2010-04-01/Accounts/${accountSid}/Calls.json`;
  const safeText = escapeXml(text);

  const twiml = `
    <Response>
      <Pause length="5"/>
      <Play digits="${targetId}"/>
      <Pause length="3"/>
      <Play digits="1"/>
      <Pause length="3"/>
      <Play digits="3"/>
      <Pause length="3"/>
      <Play digits="0"/>
      <Pause length="3"/>
      <Say language="ja-JP" voice="Google.ja-JP-Neural2-B">
        <prosody rate="88%">${safeText}</prosody>
      </Say>
      <Pause length="1"/>
      <Play digits="1wwww1wwww1wwww1wwww1wwww1"/>
      <Pause length="2"/>
      <Hangup/>
    </Response>
  `;

  const payload = {
    "To": toPhone,
    "From": fromPhone,
    "Twiml": twiml,
    "Record": "true" // ← これを追加すると通話全体の録音が残ります
  };  

  const options = {
    "method": "post",
    "headers": {
      "Authorization": "Basic " + Utilities.base64Encode(accountSid + ":" + authToken)
    },
    "payload": payload,
    "muteHttpExceptions": true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    Logger.log("Response Code: " + responseCode);
    return (responseCode === 200 || responseCode === 201);
  } catch (error) {
    Logger.log("Twilio Error: " + error.toString());
    return false;
  }
}

/**
 * TwiML用 特殊文字エスケープ
 */
function escapeXml(unsafe) {
  return unsafe.replace(/[<>&'"]/g, function (c) {
    switch (c) {
      case '<': return '&lt;';
      case '>': return '&gt;';
      case '&': return '&amp;';
      case '\'': return '&apos;';
      case '"': return '&quot;';
    }
  });
}

/**
 * テスト環境（ID: 9999）への直接テスト発信関数
 */
function testDirectCall() {
  const testMessage = "こちらはテスト放送です。自動音声システムの通信テストを行っています。";
  Logger.log("テスト発信を開始します...");
  const result = callTwilio(testMessage, "9999");
  Logger.log(result ? "✅ 発信リクエスト成功" : "❌ 発信リクエスト失敗");
}