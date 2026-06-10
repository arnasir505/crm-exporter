function getTablesFromPage() {
  const tables = document.querySelectorAll('table');
  const result = [];

  tables.forEach((table, tableIndex) => {
    const rows = [...table.querySelectorAll('tr')];
    if (rows.length === 0) return;

    const headers = [];
    const firstRow = rows[0].querySelectorAll('th, td');
    firstRow.forEach((cell, i) => {
      headers.push(cell.innerText.trim() || `Столбец ${i + 1}`);
    });

    const data = [];
    rows.slice(1).forEach((row) => {
      const cells = [...row.querySelectorAll('td, th')];
      if (cells.length === 0) return;
      data.push(cells.map((c) => c.innerText.trim()));
    });

    let label = `Таблица ${tableIndex + 1}`;
    const caption = table.querySelector('caption');
    if (caption) label = caption.innerText.trim();
    else {
      let prev = table.previousElementSibling;
      if (prev && /^H[1-6]$/.test(prev.tagName)) label = prev.innerText.trim();
    }

    result.push({ label, headers, data });
  });

  return result;
}

function getExportBaseFromPage() {
  const reportNameEl = document.querySelector(
    '.select2-selection__choice__display'
  );
  const reportName = reportNameEl?.textContent?.trim() || '';
  const startEl = document.getElementById('report_date_start');
  const endEl = document.getElementById('report_date_end');
  const start = startEl?.value?.trim() || '';
  const end = endEl?.value?.trim() || '';

  const parts = [];
  if (reportName) parts.push(reportName);
  if (start || end) {
    const rangeParts = [];
    if (start) rangeParts.push(start);
    if (end) rangeParts.push(end);
    parts.push(`с ${rangeParts.join(' по ')}`);
  }

  return parts.join(' ') || null;
}

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (msg.action === 'getTables') {
    sendResponse({
      tables: getTablesFromPage(),
      exportBase: getExportBaseFromPage(),
    });
  }
});
