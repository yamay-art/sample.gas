//スプレッドシートのデータをGASでKintoneへ登録するサンプルコード

//Kintoneのドメイン・アプリID・APIトークンを設定
const KINTONE_DOMAIN = PropertiesService.getScriptProperties().getProperty('KINTONE_DOMAIN');
const KINTONE_APP_ID = PropertiesService.getScriptProperties().getProperty('KINTONE_APP_ID');
const KINTONE_API_TOKEN = PropertiesService.getScriptProperties().getProperty('KINTONE_API_TOKEN');

//スプレッドシートのIDとシート名を設定
const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
const SHEET_NAME = PropertiesService.getScriptProperties().getProperty('SHEET_NAME');

//Kintoneにデータを一括登録する雛形関数
function postRecords(appId, apiToken, domain, records) {
    const url = `https://${domain}/k/v1/records.json`;
    const params = {
        "app": appId,
        "records": records
    };
    const options = {
        "method": "post",
        "contentType": "application/json",
        "headers": {
            "X-Cybozu-API-Token": apiToken
        },
        "payload": JSON.stringify(params),
        "muteHttpExceptions": true
    };
    try {
        const response = UrlFetchApp.fetch(url, options);
        const responseCode = response.getResponseCode();
        const responseBody = response.getContentText();

        if (responseCode >= 200 && responseCode < 300) {
            Logger.log(`登録成功: ${responseBody}`);
            return JSON.parse(responseBody);
        } else {
            throw new Error(`Kintone APIエラー: HTTP ${responseCode} - ${responseBody}`);
        }
    } catch (e) {
        Logger.log(`postRecordsエラー: ${e.message}`);
        throw e;
    }
}

//スプレッドシートからデータを取得してKintoneに登録する関数
function registerDataToKintone() {
    //スプレッドシートからデータを取得
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);

    if (!sheet) {
        throw new Error(`シートが見つかりません: ${SHEET_NAME}`);
    }

    const data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
        Logger.log('シートにデータ行がありません。');
        return;
    }

    //records配列を作成
    const records = [];
    for (let i = 1; i < data.length; i++) {
        const row = data[i];

        records.push({
            "フィールドコード1": { "value": row[0] },
            "フィールドコード2": { "value": row[1] },
            "フィールドコード3": { "value": row[2] },
            "フィールド日付系": { "value": Utilities.formatDate(row[3], "Asia/Tokyo", "yyyy-MM-dd") }
            //必要に応じてフィールドコードとデータを追加
            //例えばrow[3]は、元セルが空・文字列などの場合変換できずにエラーになるため、変換用の関数を作成も検討
        });
    }
    //recordsが0件の場合は処理を終了
    if (records.length === 0) {
        Logger.log('登録するデータがありません。');
        return;
    }

    //Kintoneに100件ずつ分割登録
    const chunkSize = 100;
    let totalCount = 0;
    for (let i = 0; i < records.length; i += chunkSize) {
        const chunk = records.slice(i, i + chunkSize);
        postRecords(KINTONE_APP_ID, KINTONE_API_TOKEN, KINTONE_DOMAIN, chunk);
        totalCount += chunk.length;
    }
    Logger.log(`合計 ${totalCount} 件のデータが登録されました。`);
}