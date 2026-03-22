//２つのシート内容を比較して、差分を新しいシートに出力するスクリプト

//設定
const sheet_name = "Sheet1"; //比較するシート1の名前
const backup_file_name = "backup_file"; //バックアップファイルの名前
const diff_file_name = "diff_file"; //差分ファイルの名前
const compare_folder_id = "your_folder_id"; //差分シートを保存するGoogle DriveのフォルダID





//メイン処理
function compareSheets() {
    //現在のシート内容を取得
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheet_name);

    if (!sheet) {
        Logger.log("シートが見つかりませんでした。");
        return;
    }

    const sheet_values = sheet.getDataRange().getValues();
    const sheet_values_without_header = sheet_values.slice(1); //ヘッダー行を除いた内容

    const compare_folder = DriveApp.getFolderById(compare_folder_id);

    //バックアップシートの内容を取得
    const backup_files = compare_folder.getFilesByName(backup_file_name);
    let backup_file = null;
    let backup_values = [];
    let backup_values_without_header = [];

    if (backup_files.hasNext()) {
        backup_file = backup_files.next();
        const backup_ss = SpreadsheetApp.open(backup_file);
        const backup_sheet = backup_ss.getActiveSheet();

        backup_values = backup_sheet.getDataRange().getValues();
        backup_values_without_header = backup_values.slice(1); //ヘッダー行を除いた内容
    } else {
        Logger.log("バックアップファイルが見つからなかったため、比較をスキップします。");
    }

    //差分を格納する配列
    const diff = [];
    const backgrounds = [];

    if (backup_values.length > 0) {
        const maxRows = Math.max(sheet_values_without_header.length, backup_values_without_header.length);
        const header = ["シート名", "行ナンバー", "更新種別", ...sheet_values[0]]; //差分シートのヘッダー
        //シート内容を行ごとに比較して、差分があった行にはシート名・行ナンバー・更新種別を追加してdiff配列に格納
        for (let i = 0; i < maxRows; i++) {
            const sheet_row = sheet_values_without_header[i];
            const backup_row = backup_values_without_header[i];

            if (sheet_row && backup_row) {
                if (!isSameRow(sheet_row, backup_row)) {
                    diff.push([sheet_name, i + 2, "上書き", ...sheet_row]);

                    const bgRow = ["white", "white", "white"];
                    for (let j = 0; j < sheet_row.length; j++) {
                        if (String(sheet_row[j]) !== String(backup_row[j])) {
                            bgRow.push("#fff2cc"); // 変更セルだけ薄黄色
                        } else {
                            bgRow.push("white");
                        }
                    }
                    backgrounds.push(bgRow);
                }

            } else if (sheet_row && !backup_row) {
                diff.push([sheet_name, i + 2, "追加", ...sheet_row]);

                const bgRow = ["white", "white", "white"];
                for (let j = 0; j < sheet_row.length; j++) {
                    bgRow.push("#d9ead3"); // 追加行は薄緑色
                }
                backgrounds.push(bgRow);

            } else if (!sheet_row && backup_row) {
                diff.push([sheet_name, i + 2, "削除", ...backup_row]);

                const bgRow = ["white", "white", "white"];
                for (let j = 0; j < backup_row.length; j++) {
                    bgRow.push("#f4cccc");
                }
                backgrounds.push(bgRow);
            }
        }
        outputDiffSheet(compare_folder, header, diff, backgrounds);
    }

    // 現在の内容をバックアップに保存
    saveBackup(compare_folder, backup_file, sheet_values);
}

// 行比較
function isSameRow(row1, row2) {
    if (row1.length !== row2.length) return false;

    for (let i = 0; i < row1.length; i++) {
        if (String(row1[i]) !== String(row2[i])) {
            return false;
        }
    }
    return true;
}

//差分を差分シートに出力
function outputDiffSheet(folder, header, diff, backgrounds) {

    const diff_files = folder.getFilesByName(diff_file_name);
    let diff_ss;
    let diff_sheet;

    if (diff_files.hasNext()) {
        diff_ss = SpreadsheetApp.open(diff_files.next());
        diff_sheet = diff_ss.getActiveSheet();
        diff_sheet.clear();
    } else {
        diff_ss = SpreadsheetApp.create(diff_file_name);
        diff_sheet = diff_ss.getActiveSheet();
        folder.addFile(DriveApp.getFileById(diff_ss.getId()));
    }
    diff_sheet.getRange(1, 1, 1, header.length).setValues([header]);
    if (diff.length > 0) {
        diff_sheet.getRange(2, 1, diff.length, diff[0].length).setValues(diff);
        diff_sheet.getRange(2, 1, backgrounds.length, backgrounds[0].length).setBackgrounds(backgrounds);
    } else {
        Logger.log("差分はありませんでした。");
    }
}

//現在のシート内容をバックアップシートに上書き保存
function saveBackup(folder, backup_file, sheet_values) {
    let backup_ss;
    let backup_sheet;

    if (backup_file) {
        backup_ss = SpreadsheetApp.open(backup_file);
        backup_sheet = backup_ss.getActiveSheet();
        backup_sheet.clear();
    } else {
        backup_ss = SpreadsheetApp.create(backup_file_name);
        backup_sheet = backup_ss.getActiveSheet();
        backup_sheet.setName(sheet_name);
        folder.addFile(DriveApp.getFileById(backup_ss.getId()));
    }
    backup_sheet.getRange(1, 1, sheet_values.length, sheet_values[0].length).setValues(sheet_values);
}

