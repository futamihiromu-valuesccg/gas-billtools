function onChange(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("実行ログ");
  const lastRow = sheet.getLastRow();

  const a = sheet.getRange(lastRow, 1).getValue();
  const b = sheet.getRange(lastRow, 2).getValue();
  const c = sheet.getRange(lastRow, 3).getValue();
  const d = sheet.getRange(lastRow, 4).getValue();
  const eVal = sheet.getRange(lastRow, 5).getValue();

  if (!a || !b || !c || !d) {
    Logger.log("A〜D列すべてが入力されていないため、コピー処理をスキップしました。");
    return;
  }

  if (eVal === "済") {
    Logger.log("すでに「済」マークがあるため、コピー処理をスキップしました。");
    return;
  }

  try {
    Logger.log(`コピー処理を開始します。対象行: ${lastRow}`);
    const yyyymm = b.toString().trim();
    const paymentType = c.toString().trim();
    const executor = d;

    // 親→除外フォルダ（経理作業用）
    const [parentFolderId, excludedFolderName] = parentFolderInfo();
    const parentFolder = DriveApp.getFolderById(parentFolderId);
    const excludedFolder = getSubFolderByName(parentFolder, excludedFolderName);
    if (!excludedFolder) throw new Error(`除外フォルダ '${excludedFolderName}' が見つかりません。`);

    // ★ コピー先構造を「経理作業用/yyyymm/支払種別」に変更
    const destinationMonthFolder = getOrCreateSubFolder(excludedFolder, yyyymm);
    const destinationFolder = getOrCreateSubFolder(destinationMonthFolder, paymentType);
    const destinationFolderUrl = destinationFolder.getUrl();

    // 重複判定と件数（支払種別フォルダ直下のみを対象）
    const existingFileMap = getExistingFileNamesMap(destinationFolder);
    const preCopyCount = countPhysicalFiles(destinationFolder);

    const targetFolders = getTargetFolderInfo(parentFolderId, excludedFolderName);
    const folderCopyCountsNormal = {};
    const folderCopyCountsShime  = {};
    const skippedFilesNormal = {};
    const skippedFilesShime  = {};
    let totalCopiedFiles = 0;
    let totalSkippedFiles = 0;

    // ① 通常 yyyymm を先にコピー
    targetFolders.forEach(targetFolderName => {
      // 追加: フォルダ名に「期」を含む場合はスキップ（保険）
      if (targetFolderName.includes('期')) return;

      const targetFolder = getSubFolderByName(parentFolder, targetFolderName);
      if (!targetFolder) return;
      const yyyymmFolders = findYyyymmFolders(targetFolder, yyyymm);
      if (yyyymmFolders.length === 0) return;

      yyyymmFolders.forEach(yyyymmFolder => {
        const files = yyyymmFolder.getFiles();
        let copiedCount = 0;

        while (files.hasNext()) {
          const file = files.next();
          const fileName = file.getName();
          if (!fileName.startsWith(paymentType)) continue;
          const fileNameNoKeijo = fileName.replace("_【計上済】_", "_");

          if (existingFileMap.has(fileName) || existingFileMap.has(fileNameNoKeijo)) {
            const parentName = yyyymmFolder.getParents().hasNext() ? yyyymmFolder.getParents().next().getName() : "直下";
            const skipKey = `${targetFolderName}:${parentName}`;
            if (!skippedFilesNormal[skipKey]) skippedFilesNormal[skipKey] = [];
            skippedFilesNormal[skipKey].push(fileName);
            totalSkippedFiles++;
            Logger.log(`スキップ（重複/通常）: ${fileName}`);
            continue;
          }

          try {
            file.makeCopy(fileName, destinationFolder);
            copiedCount++;
            totalCopiedFiles++;
            existingFileMap.set(fileName, true);
            existingFileMap.set(fileNameNoKeijo, true);
          } catch (copyError) {
            Logger.log(`コピー失敗: ${fileName} (${copyError.message})`);
            sendSlackMessage(`ファイルコピー失敗: ${fileName}\nエラー: ${copyError.message}`, "", 0, yyyymm, paymentType, executor, "", "");
          }
        }

        const parentName = yyyymmFolder.getParents().hasNext() ? yyyymmFolder.getParents().next().getName() : "直下";
        const copyKey = `${targetFolderName}:${parentName}`;
        folderCopyCountsNormal[copyKey] = (folderCopyCountsNormal[copyKey] || 0) + copiedCount;
      });
    });

    // ② 〆済yyyymm を次にコピー
    targetFolders.forEach(targetFolderName => {
      // 追加: フォルダ名に「期」を含む場合はスキップ（保険）
      if (targetFolderName.includes('期')) return;

      const targetFolder = getSubFolderByName(parentFolder, targetFolderName);
      if (!targetFolder) return;
      const shimeName = `〆済${yyyymm}`;
      const shimeFolders = findYyyymmFolders(targetFolder, shimeName);
      if (shimeFolders.length === 0) return;

      shimeFolders.forEach(shimeFolder => {
        const files = shimeFolder.getFiles();
        let copiedCount = 0;

        while (files.hasNext()) {
          const file = files.next();
          const fileName = file.getName();
          if (!fileName.startsWith(paymentType)) continue;
          const fileNameNoKeijo = fileName.replace("_【計上済】_", "_");

          if (existingFileMap.has(fileName) || existingFileMap.has(fileNameNoKeijo)) {
            const parentName = shimeFolder.getParents().hasNext() ? shimeFolder.getParents().next().getName() : "直下";
            const skipKey = `${targetFolderName}:${parentName}`;
            if (!skippedFilesShime[skipKey]) skippedFilesShime[skipKey] = [];
            skippedFilesShime[skipKey].push(fileName);
            totalSkippedFiles++;
            Logger.log(`スキップ（重複/〆済）: ${fileName}`);
            continue;
          }

          try {
            file.makeCopy(fileName, destinationFolder);
            copiedCount++;
            totalCopiedFiles++;
            existingFileMap.set(fileName, true);
            existingFileMap.set(fileNameNoKeijo, true);
          } catch (copyError) {
            Logger.log(`コピー失敗: ${fileName} (${copyError.message})`);
            sendSlackMessage(`ファイルコピー失敗: ${fileName}\nエラー: ${copyError.message}`, "", 0, yyyymm, paymentType, executor, "", "");
          }
        }

        const parentName = shimeFolder.getParents().hasNext() ? shimeFolder.getParents().next().getName() : "直下";
        const copyKey = `${targetFolderName}:${parentName}`;
        folderCopyCountsShime[copyKey] = (folderCopyCountsShime[copyKey] || 0) + copiedCount;
      });
    });

    const postCopyCount = countPhysicalFiles(destinationFolder);

    // サマリー（表示は従来通り：通常→〆済の順）
    let summary = `（${yyyymm} → ${paymentType}）:\n`;
    Object.keys(folderCopyCountsNormal).forEach(key => {
      const [main, sub] = key.split(":");
      const srcDisplay = (main === sub) ? `${main}/${yyyymm}` : `${main}/${sub}/${yyyymm}`;
      summary += `- ${srcDisplay} から ${yyyymm}/${paymentType} へ: ${folderCopyCountsNormal[key]} 件\n`;
    });

    summary += `\n（〆済 ${yyyymm} → ${paymentType}）:\n`;
    Object.keys(folderCopyCountsShime).forEach(key => {
      const [main, sub] = key.split(":");
      const srcDisplay = (main === sub) ? `${main}/〆済${yyyymm}` : `${main}/${sub}/〆済${yyyymm}`;
      summary += `- ${srcDisplay} から ${yyyymm}/${paymentType} へ: ${folderCopyCountsShime[key]} 件\n`;
    });

    summary_2 = `- コピー前（${yyyymm}/${paymentType}）: ${preCopyCount} 件\n`;
    summary_2 += `- コピー後（${yyyymm}/${paymentType}）: ${postCopyCount} 件\n`;
    summary_2 += `- 重複: ${totalSkippedFiles} 件`;

    // 重複詳細（ソース別に記録）
    let skippedSummary = "";
    if (Object.keys(skippedFilesNormal).length > 0) {
      skippedSummary += `（${yyyymm}）:\n`;
      Object.keys(skippedFilesNormal).forEach(key => {
        const [main, sub] = key.split(":");
        const display = (main === sub) ? `${main}/${yyyymm}` : `${main}/${sub}/${yyyymm}`;
        const names = skippedFilesNormal[key].join("\t");
        skippedSummary += `- ${display}: ${names}\n`;
      });
    }
    if (Object.keys(skippedFilesShime).length > 0) {
      skippedSummary += `\n（〆済 ${yyyymm}）:\n`;
      Object.keys(skippedFilesShime).forEach(key => {
        const [main, sub] = key.split(":");
        const display = (main === sub) ? `${main}/〆済${yyyymm}` : `${main}/${sub}/〆済${yyyymm}`;
        const names = skippedFilesShime[key].join("\t");
        skippedSummary += `- ${display}: ${names}\n`;
      });
    }

    sendSlackMessage(summary, summary_2, totalCopiedFiles, yyyymm, paymentType, executor, destinationFolderUrl, skippedSummary);
    Logger.log(`コピー処理完了: 合計 ${totalCopiedFiles} 件`);
    sheet.getRange(lastRow, 5).setValue("済");

  } catch (error) {
    Logger.log(`処理エラー: ${error.message}`);
    sendSlackMessage(`コピー処理に失敗しました。\nエラー内容: ${error.message}`, "", 0, b, c, d, "", "");
  }
}
