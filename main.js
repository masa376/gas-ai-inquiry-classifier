const MODEL = 'gemini-3.5-flash';

function onFormSubmit(e) {
  console.log(JSON.stringify(e.namedValues));
  const values = e.namedValues;
  const name = values['お名前'][0];
  const email = values['メールアドレス'][0];
  const message = values['お問い合わせ内容'][0];

  const ai = classifyInquiry(message);

  writeResultToSheet(e.range, ai);

  const isUrgent = ai.category === 'クレーム';
  const subject = `${isUrgent ? '【至急】': ''}【${ai.category}】新着問い合わせ：${name}様`;
  const body =
    `■ AI分類:${ai.category}\n` +
    `■ AI要約:${ai.summary}\n\n` +
    `--------------\n` + 
    `お名前：${name}\nメール:${email}\n\n${message}`;

  GmailApp.sendEmail(Session.getActiveUser().getEmail(), subject, body);
}

function classifyInquiry(message) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${MODEL}:generateContent`;

  const prompt =
    'あなたは問い合わせ対応の担当者です。次の問い合わせを分類し、要約してください。\n' +
    '分類は「予約」「質問」「クレーム」「その他」のいずれか1つ。\n' +
    '要約は50文字以内。\n' +
    '出力は {"category": "...", "summary": "..."} のJSONのみ。\n\n' +
    `問い合わせ:${message}`;

    const payload = {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { responseMimeType: 'application/json' }
    };

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    if (res.getResponseCode() !== 200) {
      console.error(res.getContentText());
      return { category: '未分類', summary: 'AI分類に失敗しました'};
    }

    const data = JSON.parse(res.getContentText());
    const text = data.candidates[0].content.parts[0].text;
    return JSON.parse(text);
}

function testClassify() {
  const result = classifyInquiry('来週の火曜日に予約を変更したいのですが可能でしょうか？');
  console.log(result);
}

function writeResultToSheet(range, ai) {
  const sheet = range.getSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

  let categoryCol = headers.indexOf('AI分類') + 1;
  if (categoryCol === 0) {
    categoryCol = headers.length + 1;
    sheet.getRange(1, categoryCol, 1, 2).setValues([['AI分類', 'AI要約']]);
  }

  const row = range.getRow();
  sheet.getRange(row, categoryCol, 1, 2).setValues([[ai.category, ai.summary]]);

  if (ai.category === 'クレーム') {
    sheet.getRange(row, 1, 1, categoryCol + 1).setBackground('#fde2e2');
  }
}
