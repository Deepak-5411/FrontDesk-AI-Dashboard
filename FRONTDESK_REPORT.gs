const FD_SHEET_ID =
  '1XrKjDGC2PUvy7PihW0X9mH9z38FNdYlnF_qMPMDuLyY';

function setupFrontdesk() {
  const props = PropertiesService.getScriptProperties();

  if (!props.getProperty('FD_WEBHOOK_TOKEN')) {
    props.setProperty(
      'FD_WEBHOOK_TOKEN',
      Utilities.getUuid() + Utilities.getUuid()
    );
  }

  const book = SpreadsheetApp.openById(FD_SHEET_ID);
  let tab = book.getSheetByName('FD_Webhook_Test');

  if (!tab) {
    tab = book.insertSheet('FD_Webhook_Test');
    tab.appendRow(['Received At', 'Content Type', 'Call Payload']);
    tab.setFrozenRows(1);
  }
}

function doPost(e) {
  const expected = PropertiesService.getScriptProperties()
    .getProperty('FD_WEBHOOK_TOKEN');

  if (
    !expected ||
    !e ||
    !e.parameter ||
    e.parameter.hook_token !== expected
  ) {
    throw new Error('Invalid webhook token');
  }

  const raw = e.postData ? e.postData.contents : '';

  if (!raw || raw.length > 45000) {
    throw new Error('Payload missing or too large for test capture');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const tab = SpreadsheetApp.openById(FD_SHEET_ID)
      .getSheetByName('FD_Webhook_Test');

    if (!tab) {
      throw new Error('Run setupFrontdesk first');
    }

    tab.appendRow([
      new Date(),
      "'" + (e.postData.type || ''),
      "'" + raw
    ]);

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  return ContentService.createTextOutput('Received');
}

function testWebhookConnection() {
  const url = ScriptApp.getService().getUrl();
  const token = PropertiesService.getScriptProperties()
    .getProperty('FD_WEBHOOK_TOKEN');

  if (!url) {
    throw new Error('No web app deployment found');
  }

  if (!token) {
    throw new Error('Run setupFrontdesk first');
  }

  const response = UrlFetchApp.fetch(
    url + '?hook_token=' + encodeURIComponent(token),
    {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        test: true,
        message: 'Connection test - not a real call'
      }),
      followRedirects: true,
      muteHttpExceptions: true
    }
  );

  console.log('HTTP status: ' + response.getResponseCode());
  console.log(
    'Response: ' + response.getContentText().slice(0, 300)
  );
}
