function summarizeToRecentReport() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Reviews');
  const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const cutoff = new Date(new Date().getTime() - 30 * 24 * 60 * 60 * 1000);
  const groups = {};

  for (let r = 2; r <= sh.getLastRow(); r++) {
    const row = values[r - 1];
    const ts = new Date(row[0]);
    if (!ts || ts < cutoff) continue;
    const name = String(row[1] || '').trim();
    const email = String(row[2] || '').trim();
    const key = `${name}|${email}`;
    if (!groups[key]) groups[key] = { name, email, rows: [] };
    groups[key].rows.push({
      rSoc: Number(row[3]), tSoc: String(row[4] || ''),
      rMan: Number(row[5]), tMan: String(row[6] || ''),
      rQua: Number(row[7]), tQua: String(row[8] || '')
    });
  }

  const report = ss.getSheetByName('Recent Report');
  report.clear();
  report.getRange(1, 1, 1, 7).setValues([[
    'Property Name','Property Email','Summarized Review',
    'Rating Social','Rating Management','Rating Quality','Overall Rating'
  ]]);

  let outRow = 2;
  for (const key in groups) {
    const g = groups[key];
    const stats = averages(g.rows);
    const prompt = buildPrompt(g.name, g.rows, stats);
    const summary = callOpenAI(prompt);
    report.getRange(outRow, 1, 1, 7).setValues([[
      g.name, g.email, summary,
      stats.avgSocial, stats.avgManagement, stats.avgQuality, stats.overall
    ]]);
    outRow++;

    const subject = `Review Summary (Last 30 days): ${g.name}`;
    const body = `Hi ${g.name} team,\n\nScores\n• Social: ${stats.avgSocial}\n• Management: ${stats.avgManagement}\n• Quality: ${stats.avgQuality}\n• Overall: ${stats.overall}\n\n${summary}`;
    // MailApp.sendEmail({ to: g.email, subject, body });
    console.log(body);
  }
}

function averages(rows) {
  let sSoc=0,sMan=0,sQua=0,cSoc=0,cMan=0,cQua=0;
  rows.forEach(r => {
    if (r.rSoc) { sSoc+=r.rSoc; cSoc++; }
    if (r.rMan) { sMan+=r.rMan; cMan++; }
    if (r.rQua) { sQua+=r.rQua; cQua++; }
  });
  return {
    avgSocial: cSoc?sSoc/cSoc:0,
    avgManagement: cMan?sMan/cMan:0,
    avgQuality: cQua?sQua/cQua:0,
    overall: ( (cSoc?sSoc/cSoc:0)+(cMan?sMan/cMan:0)+(cQua?sQua/cQua:0) )/3
  };
}

function buildPrompt(name, rows, stats) {
  let txt = `You analyze reviews for "${name}" over the last 30 days.\n` +
            `Provide:\n- What went well (bullet points)\n- What needs to be fixed (bullet points)\n` +
            `Averages: Social ${stats.avgSocial}, Management ${stats.avgManagement}, Quality ${stats.avgQuality}, Overall ${stats.overall}.\nEvidence:\n
            
            Sample response:
            What went well:
            [details below, possibly using bullets]
            
            What needs to be fixed:
            [details below, possibly using bullets]`;
  rows.forEach(r => {
    txt += `Social ${r.rSoc}: ${r.tSoc}\nManagement ${r.rMan}: ${r.tMan}\nQuality ${r.rQua}: ${r.tQua}\n`;
  });
  return txt;
}

function callOpenAI(prompt) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  const url = 'https://api.openai.com/v1/responses';
  const payload = { model: 'gpt-4.1', input: prompt, max_output_tokens: 512, temperature: 0.3 };
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${apiKey}` },
    payload: JSON.stringify(payload)
  });
  const data = JSON.parse(res.getContentText());
  return (data.output[0].content[0].text || '').trim();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Reviews')
    .addItem('Summarize (Last 30 days) → Recent Report', 'summarizeToRecentReport')
    .addToUi();
}
