const xlsxDrop = document.getElementById('xlsxDrop');
const xlsxInput = document.getElementById('xlsxInput');
const xlsxLabel = document.getElementById('xlsxLabel');
const shotsDrop = document.getElementById('shotsDrop');
const shotsInput = document.getElementById('shotsInput');
const shotsLabel = document.getElementById('shotsLabel');
const processBtn = document.getElementById('processBtn');
const form = document.getElementById('processForm');
const statusEl = document.getElementById('status');
const resultsEl = document.getElementById('results');

let xlsxFile = null;
let shotFiles = [];

function setupDropzone(zone, input, onFiles) {
  zone.addEventListener('click', () => input.click());
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('drag'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag'));
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    zone.classList.remove('drag');
    onFiles(e.dataTransfer.files);
  });
  input.addEventListener('change', () => onFiles(input.files));
}

setupDropzone(xlsxDrop, xlsxInput, (files) => {
  if (!files.length) return;
  xlsxFile = files[0];
  xlsxLabel.textContent = `Selected: ${xlsxFile.name}`;
  xlsxDrop.classList.add('filled');
  processBtn.disabled = false;
});

setupDropzone(shotsDrop, shotsInput, (files) => {
  if (!files.length) return;
  shotFiles = Array.from(files);
  shotsLabel.textContent = `${shotFiles.length} screenshot(s) selected: ${shotFiles.map(f => f.name).join(', ')}`;
  shotsDrop.classList.add('filled');
});

function showStatus(msg, isError) {
  statusEl.hidden = false;
  statusEl.textContent = msg;
  statusEl.className = 'status' + (isError ? ' error' : '');
}

// Minimal markdown-lite: **bold**, leading "- " bullets, blank-line paragraphs.
function renderLiteMarkdown(text) {
  const escape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const lines = text.split('\n');
  let html = '';
  let inList = false;
  for (const rawLine of lines) {
    const line = rawLine.trim();
    const bolded = escape(line).replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
    if (line.startsWith('- ') || line.startsWith('• ')) {
      if (!inList) { html += '<ul>'; inList = true; }
      html += `<li>${bolded.replace(/^(-|•)\s+/, '')}</li>`;
    } else {
      if (inList) { html += '</ul>'; inList = false; }
      if (line === '') { html += '<br>'; } else { html += `<p>${bolded}</p>`; }
    }
  }
  if (inList) html += '</ul>';
  return html;
}

form.addEventListener('submit', async (e) => {
  e.preventDefault();
  if (!xlsxFile) return;

  processBtn.disabled = true;
  resultsEl.hidden = true;
  showStatus('Processing…');

  const fd = new FormData();
  fd.append('spreadsheet', xlsxFile);
  for (const f of shotFiles) fd.append('screenshots', f);

  try {
    const resp = await fetch('/process', { method: 'POST', body: fd });
    const data = await resp.json();

    if (!resp.ok || !data.ok) {
      showStatus(data.error || 'Something went wrong.', true);
      processBtn.disabled = false;
      return;
    }

    statusEl.hidden = true;
    renderResults(data);
  } catch (err) {
    showStatus('Network error: ' + err.message, true);
  } finally {
    processBtn.disabled = false;
  }
});

function renderResults(data) {
  resultsEl.hidden = false;

  document.getElementById('stats').innerHTML = `
    <div class="stat"><span class="num">${data.source_rows}</span><span class="lbl">Source rows</span></div>
    <div class="stat"><span class="num">${data.cleaned_rows}</span><span class="lbl">Cleaned rows</span></div>
    <div class="stat"><span class="num">${data.removed_rows}</span><span class="lbl">Removed (offsetting)</span></div>
  `;

  const notesEl = document.getElementById('notes');
  notesEl.innerHTML = '';
  for (const n of data.notes) {
    const li = document.createElement('li');
    li.textContent = n.replace(/^•\s*/, '');
    notesEl.appendChild(li);
  }

  const recalcBody = document.getElementById('recalcBody');
  const st = data.recalc.status;
  let badgeText = { ok: 'No formula errors found', errors: `${data.recalc.errors.length} formula error(s) found`, skipped: 'Skipped — LibreOffice not found on this machine' }[st] || st;
  let html = `<span class="badge ${st}">${badgeText}</span>`;
  if (st === 'errors') {
    html += '<ul>' + data.recalc.errors.map(e => `<li>${e}</li>`).join('') + '</ul>';
  } else if (st === 'skipped') {
    html += '<p>Open the downloaded file in Excel/Sheets and confirm it recalculates cleanly before relying on it.</p>';
  }
  recalcBody.innerHTML = html;

  document.getElementById('downloadLink').href = data.download_url;

  const crossRefCard = document.getElementById('crossRefCard');
  const crossRefBody = document.getElementById('crossRefBody');
  if (data.cross_reference) {
    crossRefCard.hidden = false;
    crossRefBody.innerHTML = renderLiteMarkdown(data.cross_reference);
  } else if (data.cross_reference_error) {
    crossRefCard.hidden = false;
    crossRefBody.innerHTML = `<p class="error-text">${data.cross_reference_error}</p>`;
  } else {
    crossRefCard.hidden = true;
  }
}
