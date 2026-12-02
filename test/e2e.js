const { chromium } = require('playwright');
const path = require('path');
(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 380, height: 760 } });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  await page.route('**/appsforoffice.microsoft.com/**', r => r.fulfill({ body: '', contentType: 'text/javascript' }));
  await page.addInitScript({ path: path.join(__dirname, 'fake-excel.js') });
  await page.addInitScript(() => localStorage.setItem('anthropic_api_key', 'sk-test'));
  const bodies = [];
  const script = [
    { stop_reason: 'tool_use', content: [
      { type: 'text', text: 'ファイルを取り込みます。' },
      { type: 'tool_use', id: 't1', name: 'get_workbook_info', input: {} },
      { type: 'tool_use', id: 't2', name: 'import_file_data', input: { file_id: 'file1', target_sheet: '売上データ' } } ] },
    { stop_reason: 'tool_use', content: [
      { type: 'tool_use', id: 't3', name: 'write_range', input: { sheet: '売上データ', start_cell: 'A1', values: [['x']] } },
      { type: 'tool_use', id: 't4', name: 'create_table', input: { sheet: '売上データ', address: 'A1:C5' } },
      { type: 'tool_use', id: 't5', name: 'format_range', input: { sheet: '売上データ', address: 'C2:C5', number_format: '#,##0', borders: 'all' } },
      { type: 'tool_use', id: 't6', name: 'create_chart', input: { sheet: '売上データ', data_address: 'B1:C5', chart_type: 'ColumnClustered', title: '商品別売上' } },
      { type: 'tool_use', id: 't7', name: 'read_range', input: { sheet: '売上データ', address: 'USED' } } ] },
    { stop_reason: 'end_turn', content: [{ type: 'text', text: '「売上データ」シートのA1:C5に取り込み、表とグラフを作りました。' }] },
  ];
  await page.route('https://api.anthropic.com/**', async route => {
    const body = JSON.parse(route.request().postData());
    bodies.push({ body, headers: route.request().headers() });
    const s = script[bodies.length - 1];
    await route.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify({ id: 'm' + bodies.length, type: 'message', role: 'assistant', model: body.model, stop_reason: s.stop_reason, stop_sequence: null, content: s.content, usage: { input_tokens: 1, output_tokens: 1 } }) });
  });
  await page.goto('http://localhost:8765/taskpane.html');
  await page.setInputFiles('#file', path.join(__dirname, 'sales_sjis.csv'));
  await page.click('#quick button:first-child');
  await page.click('#send');
  await page.waitForFunction(() => document.querySelector('#send').textContent === '送信' && document.querySelectorAll('.msg').length > 3, null, { timeout: 15000 });
  await page.screenshot({ path: path.join(__dirname, 'shot.png') });
  const msgs = await page.$$eval('.msg', els => els.map(e => e.className + ' | ' + e.textContent));
  console.log(msgs.join('\n'));
  console.log('ERRORS', errors);
  console.log('requests', bodies.length);
  const b0 = bodies[0].body;
  console.log('model', b0.model, 'betas', bodies[0].headers['anthropic-beta'], 'fallbacks', b0.fallbacks, 'thinking', JSON.stringify(b0.thinking), 'effort', JSON.stringify(b0.output_config), 'tools', b0.tools.length);
  console.log('first user content:', JSON.stringify(b0.messages[0].content).slice(0, 400));
  const b1 = bodies[1].body; console.log('tool results msg:', JSON.stringify(b1.messages[2]).slice(0, 600));
  const b2 = bodies[2].body; console.log('step2 results:', JSON.stringify(b2.messages[4]).slice(0, 1200));
  console.log('grid', JSON.stringify(await page.evaluate(() => window.__grids['売上データ'])));
  console.log('log', JSON.stringify(await page.evaluate(() => window.__excelLog.filter(l => l[0] !== 'set' || !String(l[1]).includes('borders')))).slice(0, 1200));
  await browser.close();
})();
