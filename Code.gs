/**** Google Sheets → OpenAI → write B2 and ping Make (diagnostic) ****/

const WEBHOOK_URL = 'https://hook.us2.make.com/j5k96qkmjazi5pmjyfdgbb4zdic4hsel';
const OPENAI_KEY  = 'sk-REPLACE_WITH_YOUR_KEY';

function askOpenAI() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheets()[0];

  // 0) mark start
  sh.getRange('B2').setValue('…start');

  const prompt = String(sh.getRange('A2').getValue() || '').trim();
  if (!prompt) { sh.getRange('B2').setValue('Error: empty prompt.'); return; }

  // 1) quick connectivity sanity test (should be 200)
  try {
    const t = UrlFetchApp.fetch('https://httpbin.org/get', { method: 'get', muteHttpExceptions: true });
    sh.getRange('B2').setValue('connect ok ' + t.getResponseCode());
  } catch (e) {
    sh.getRange('B2').setValue('no internet: ' + e); return;
  }

  // 2) quick OpenAI auth test (should be 200/401/429, but not hang)
  try {
    const m = UrlFetchApp.fetch('https://api.openai.com/v1/models', {
      method: 'get',
      headers: { Authorization: 'Bearer ' + OPENAI_KEY },
      muteHttpExceptions: true
    });
    sh.getRange('B2').setValue('models ' + m.getResponseCode());
    // If 401 here, the key is wrong or in wrong project.
  } catch (e) {
    sh.getRange('B2').setValue('models error: ' + e); return;
  }

  // 3) call Responses API
  sh.getRange('B2').setValue('calling openai…');
  const payload = { model: 'gpt-4o-mini', input: prompt, temperature: 0.4 };

  let res, code;
  try {
    res = UrlFetchApp.fetch('https://api.openai.com/v1/responses', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + OPENAI_KEY },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    code = res.getResponseCode();
  } catch (e) {
    sh.getRange('B2').setValue('fetch error: ' + e); return;
  }

  if (code !== 200) {
    sh.getRange('B2').setValue('HTTP ' + code + ': ' + res.getContentText());
    return;
  }

  let answer = '(no output)';
  try {
    const data = JSON.parse(res.getContentText());
    answer =
      (data && data.output && data.output[0] && data.output[0].content && data.output[0].content[0] && data.output[0].content[0].text) ||
      (data && data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content) ||
      '(parse error)';
  } catch (e) {
    answer = 'Parse error: ' + e;
  }
  sh.getRange('B2').setValue(answer);

  // 4) ping Make
  try {
    const body = { spreadsheetId: ss.getId(), sheetName: sh.getName(), row: 2, prompt: prompt, answer: answer };
    UrlFetchApp.fetch(WEBHOOK_URL, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
  } catch (_) {}
}

/** Auto on A2 edit (install once via installOnEditTrigger) */
function onMyEdit(e) {
  try {
    if (!e || !e.range) return;
    if (e.range.getA1Notation() !== 'A2') return;
    const v = String(e.value || '').trim();
    if (!v) return;
    askOpenAI();
  } catch (_) {}
}

function installOnEditTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onMyEdit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onMyEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();
}