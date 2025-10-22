function parentFolderInfo() {
  // const parentFolderId = '1CE0LFl_2iNusHHtuUJfxxQaayiQf-rpA';
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("設定情報");
  const parentFolderId = sheet.getRange('B1').getDisplayValue().trim();
  const excludedFolderName = '【経理作業用】';
  return [parentFolderId, excludedFolderName];
}

function getSheetInfo() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("実行ログ");
  if (!sheet) {
    console.log("対象シートが見つかりません。");
    return;
  }

  const lastRow = sheet.getLastRow();
  let bValue = sheet.getRange(lastRow, 2).getValue(); // 対象年月
  let cValue = sheet.getRange(lastRow, 3).getValue(); // 支払い種別
  let dValue = sheet.getRange(lastRow, 4).getValue(); // 実行者

  if (bValue && typeof bValue === 'number') bValue = bValue.toString();
  if (cValue && typeof cValue === 'number') cValue = cValue.toString();
  if (dValue && typeof dValue === 'number') dValue = dValue.toString();

  console.log(`最終行: ${lastRow}`);
  console.log(`B列 (対象年月): ${bValue}`);
  console.log(`C列 (支払い種別): ${cValue}`);
  console.log(`D列 (実行者): ${dValue}`);

  return [bValue, cValue, dValue];
}

/**
 * 親フォルダ直下のサブフォルダから、除外対象を取り除いた「フォルダ名の配列」を返す。
 * 除外対象は以下を合算：
 *  - 引数 excludedFolderName（例: "【経理作業用】"）
 *  - 設定情報!B2 のカンマ区切り一覧（例: "カード決済明細, 社内資料, テスト用"）
 * さらに、フォルダ名に「期」を含むものは探索/対象から除外（パフォーマンス目的）。
 */
function getTargetFolderInfo(parentFolderId, excludedFolderName) {
  const parentFolder = DriveApp.getFolderById(parentFolderId);

  // 「設定情報」シートの B2 から、カンマ区切りの除外フォルダ名一覧を取得
  const settingSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("設定情報");
  const b2Raw = settingSheet.getRange('B2').getDisplayValue().trim();

  // B2 が空の場合は空配列、値があれば分割してトリム
  const extraExcluded = b2Raw
    ? b2Raw.split(",").map(s => s.trim()).filter(s => s !== "")
    : [];

  // 除外対象の最終リスト（重複排除）
  const excludedSet = new Set([excludedFolderName, ...extraExcluded]);

  const folders = parentFolder.getFolders();
  const targetFolder = [];

  while (folders.hasNext()) {
    const folder = folders.next();
    const folderName = folder.getName();

    // 追加: フォルダ名に「期」を含む場合は対象から外す（探索もしない）
    if (folderName.includes('期')) {
      continue;
    }

    // 除外セットに含まれていなければ対象に追加
    if (!excludedSet.has(folderName)) {
      targetFolder.push(folderName);
    }
  }

  return targetFolder; // フォルダ名（string）の配列
}

function getSubFolderByName(parentFolder, folderName) {
  const folders = parentFolder.getFoldersByName(folderName);
  return folders.hasNext() ? folders.next() : null;
}

function getOrCreateSubFolder(parentFolder, folderName) {
  let folder = getSubFolderByName(parentFolder, folderName);
  if (!folder) folder = parentFolder.createFolder(folderName);
  return folder;
}

function getExistingFileNamesMap(destinationFolder) {
  const fileNameMap = new Map();
  const files = destinationFolder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();
    fileNameMap.set(name, true);
    if (name.includes("_【計上済】_")) {
      const normalized = name.replace("_【計上済】_", "_");
      fileNameMap.set(normalized, true);
    }
  }
  return fileNameMap;
}

// 物理ファイル数のみを数える（重複判定のための別名はカウントしない）
function countPhysicalFiles(folder) {
  let count = 0;
  const files = folder.getFiles();
  while (files.hasNext()) {
    files.next();
    count++;
  }
  return count;
}

// yyyymm / 〆済yyyymm フォルダ自体は対象、ただしその中のサブフォルダは探索しない
// フォルダ名に「期」を含むフォルダは探索せずスキップ
function findYyyymmFolders(folder, folderName) {
  const matchingFolders = [];
  const subfolders = folder.getFolders();

  while (subfolders.hasNext()) {
    const subfolder = subfolders.next();
    const name = subfolder.getName();

    // 追加: 「期」を含むフォルダはここで枝刈り
    if (name.includes('期')) {
      continue; // このフォルダ配下は探索しない
    }

    if (name === folderName) {
      // 一致フォルダは対象に追加（ただし配下は探索しない）
      matchingFolders.push(subfolder);
      continue;
    }

    // 一致しない場合のみ再帰探索を継続（ただし「期」は既に枝刈り済み）
    matchingFolders.push(...findYyyymmFolders(subfolder, folderName));
  }

  return matchingFolders;
}
