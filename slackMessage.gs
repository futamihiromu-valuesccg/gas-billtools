function sendSlackMessage(summary, summary_2, totalCopiedFiles, yyyymm, paymentType, executor, destinationFolderUrl, skippedSummary) {
  const webhookUrl = "https://hooks.slack.com/triggers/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";
  const message = {
    email: `${executor}`,
    yyyymm: `${yyyymm}`, 
    paymentType: `${paymentType}`,
    destinationFolderUrl: `${destinationFolderUrl}`,
    summary: `${summary}`,
    summary_2: `${summary_2}`,
    totalCopiedFiles: `${totalCopiedFiles}`,
    skippedSummary: `${skippedSummary || ""}`
  };

  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(message)
  };

  try {
    const response = UrlFetchApp.fetch(webhookUrl, options);
    console.log("Slackへメッセージを送信しました: ", response.getContentText());
  } catch (error) {
    console.error("Slackへのメッセージ送信に失敗しました: ", error.message);
  }
}
