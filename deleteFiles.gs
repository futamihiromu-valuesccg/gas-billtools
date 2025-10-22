function deleteAllFilesInFolder() {
  const folderId = '1R2Hqbrqg6q3zWgWMPA6klzD9_vT6rdFf'; // あなたのフォルダID
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFiles();
  let deletedCount = 0;

  while (files.hasNext()) {
    const file = files.next();
    try {
      file.setTrashed(true); // ゴミ箱に移動
      Logger.log(`削除済み: ${file.getName()}`);
      deletedCount++;
    } catch (e) {
      Logger.log(`エラー: ${file.getName()} の削除に失敗しました (${e.message})`);
    }
  }

  Logger.log(`削除完了: 合計 ${deletedCount} 件のファイルを削除しました。`);
}
