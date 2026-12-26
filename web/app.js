const $ = id => document.getElementById(id);
let files = [], jobId = null, busy = false, polling = null;
const size = bytes => bytes >= 1024 ** 2 ? (bytes / 1024 ** 2).toFixed(1) + ' MB' : Math.ceil(bytes / 1024) + ' KB';
function error(message) { $('error').textContent = message; $('error').hidden = !message; }
function setBusy(value) {
  busy = value;
  $('convert').disabled = value || !files.length;
  $('choose-folder').disabled = value;
  $('clear').disabled = value;
  document.querySelectorAll('input').forEach(input => input.disabled = value);
}
const reasonLabels = {
  missing_epic_ids: 'Some voter IDs are blank.',
  missing_serial_numbers: 'Some extracted cards have no readable serial number.',
  missing_serials: 'Some serial numbers in the range printed on page 1 are absent from the extracted rows.',
  duplicate_serials: 'Some serial numbers appear more than once.',
  duplicate_epic_ids: 'Some voter IDs appear more than once.',
  invalid_printed_serial_range: 'The printed serial range ends before it starts.',
  unresolved_page_layout_issues: 'Some pages or cards could not be read.',
};
function renderFiles(items, processing = false) {
  $('file-count').textContent = items.length;
  const body = $('file-list'); body.replaceChildren();
  if (!items.length) { const row = body.insertRow(); const cell = row.insertCell(); cell.colSpan = 3; cell.className = 'empty-state'; cell.textContent = 'Your selected PDFs will appear here.'; return; }
  // Put files that need attention first while keeping large folders responsive.
  const needsAttention = item => item.state === 'failed' || item.state === 'warning';
  const ordered = processing ? [...items.filter(needsAttention), ...items.filter(item => !needsAttention(item))] : items;
  ordered.slice(0, 300).forEach(item => {
    const row = body.insertRow(); const name = row.insertCell();
    const icon = document.createElement('span'); icon.className = 'file-icon'; icon.textContent = 'PDF'; name.append(icon, item.name);
    const reasons = item.state === 'warning'
      ? (item.message || '').split(', ').map(code => reasonLabels[code]).filter(Boolean).join(' ')
      : item.state === 'failed' ? item.message : '';
    const issueCount = item.issue_count ? `${item.issue_count.toLocaleString()} ${item.issue_count === 1 ? 'issue' : 'issues'} listed in the CSV.` : '';
    for (const text of [reasons, item.issue_example, item.count_message, issueCount].filter(Boolean)) {
      const detail = document.createElement('div');
      detail.className = 'count-detail';
      detail.textContent = text;
      name.append(detail);
    }
    row.insertCell().textContent = processing ? `${(item.rows || 0).toLocaleString()} rows` : size(item.size);
    const badge = document.createElement('span'); badge.className = `status-badge ${item.state || ''}`;
    badge.textContent = ({done:'Converted', failed:'Failed', warning:'Check report', running:'Processing', queued:'Queued'})[item.state] || 'Ready';
    row.insertCell().append(badge);
  });
  if (items.length > 300) { const row = body.insertRow(); const cell = row.insertCell(); cell.colSpan = 3; cell.textContent = `Showing 300 of ${items.length} PDFs${processing ? ', with reported issues first' : ''}.`; }
}
$('choose-folder').onclick = () => $('folder-input').click();
$('folder-input').onchange = event => {
  files = Array.from(event.target.files).filter(file => file.name.toLowerCase().endsWith('.pdf')).sort((a,b) => (a.webkitRelativePath || a.name).localeCompare(b.webkitRelativePath || b.name, undefined, {numeric:true}));
  error(files.length ? '' : 'This folder contains no PDF files. Choose a different folder.');
  $('folder-title').textContent = files.length ? (files[0].webkitRelativePath.split('/')[0] || 'Folder selected') : 'Start with a folder of PDFs';
  $('folder-description').textContent = files.length ? `${files.length.toLocaleString()} PDF files ready for conversion.` : 'Choose a folder from your computer. We’ll find the PDFs inside.';
  $('choose-folder').textContent = files.length ? 'Change folder' : 'Choose folder';
  $('summary-count').textContent = files.length.toLocaleString();
  $('summary-size').textContent = files.length ? size(files.reduce((total,file) => total + file.size, 0)) : '—';
  $('clear').hidden = !files.length; $('convert').disabled = !files.length;
  renderFiles(files.map(file => ({name:file.webkitRelativePath || file.name, size:file.size})));
};
$('clear').onclick = () => { $('folder-input').value = ''; $('folder-input').dispatchEvent(new Event('change')); error(''); };
document.querySelectorAll('input[name=mode]').forEach(input => input.onchange = () => {
  document.querySelectorAll('.mode-card').forEach(card => card.classList.toggle('selected', card.querySelector('input').checked));
  $('summary-mode').textContent = input.value === 'ocr' ? 'Hindi OCR · GPU' : 'Direct text';
});
function displayLog(message, hasLog) {
  const log = $('log');
  $('download-log').hidden = !hasLog;
  if (log.textContent === message) return;
  const position = log.scrollTop;
  const following = log.scrollHeight - position - log.clientHeight < 24;
  log.textContent = message;
  log.scrollTop = following ? log.scrollHeight : position;
}
$('processing-log').addEventListener('toggle', event => {
  if (event.target.open) $('log').scrollTop = $('log').scrollHeight;
});
function displayElapsed(start, end) {
  const elapsed = $('progress-elapsed');
  elapsed.hidden = !(start > 0 && end >= start);
  if (elapsed.hidden) return;
  const seconds = Math.floor(end - start);
  const hours = Math.floor(seconds / 3600);
  const minutes = Math.floor(seconds / 60) % 60;
  const remainder = seconds % 60;
  elapsed.textContent = hours ? `Elapsed ${hours}h ${minutes}m ${remainder}s`
    : minutes ? `Elapsed ${minutes}m ${remainder}s` : `Elapsed ${remainder}s`;
}
function displayStatus(data) {
  const terminal = ['completed','completed_with_warnings','failed','cancelled'].includes(data.state);
  $('progress-panel').hidden = false;
  const exportingTitle = data.downloads?.excel ? 'Preparing the review report' : 'Building your Excel workbook';
  const title = ({queued:'Your folder is in the queue', loading:'Getting the GPU ready', running:'Converting your voter rolls', exporting:exportingTitle, completed:'Your workbook is ready', completed_with_warnings:'Workbook ready — check the report', failed:'Conversion needs attention', cancelled:'Conversion cancelled'})[data.state] || 'Processing';
  if ($('job-title').textContent !== title) $('job-title').textContent = title;
  $('job-message').textContent = data.message;
  $('job-label').textContent = data.mode === 'ocr' ? 'GPU OCR CONVERSION' : 'DIRECT TEXT CONVERSION';
  const progress = data.total_pages ? data.finished_pages / data.total_pages * 94 : 0;
  $('progress-fill').style.width = (data.downloads?.excel ? 100 : Math.min(progress, 94)) + '%';
  $('progress-files').textContent = `${data.finished_files} / ${data.total_files} files processed`;
  $('progress-rows').textContent = `${data.rows.toLocaleString()} rows extracted`;
  $('progress-pages').textContent = `${data.finished_pages} / ${data.total_pages} pages processed`;
  displayElapsed(data.started_at, terminal ? data.finished_at : Date.now() / 1000);
  $('cancel').hidden = terminal;
  $('review-note').hidden = !(terminal && data.downloads?.excel);
  $('review-note').textContent = data.mode === 'direct'
    ? 'Direct mode reads existing PDF text. Hindi names may contain text-layer errors; review the workbook against the PDFs.'
    : `${data.review_rows.toLocaleString()} rows flagged for review. Open the review report to inspect uncertain readings. English names are derived transliterations when enabled.`;
  $('downloads').hidden = !['excel', 'report', 'issues'].some(kind => data.downloads?.[kind]);
  for (const kind of ['excel', 'report', 'issues']) {
    const link = $(`download-${kind}`);
    link.hidden = !data.downloads?.[kind];
    link.href = `/api/jobs/${jobId}/download/${kind}`;
  }
  $('download-log').href = `/api/jobs/${jobId}/download/log`;
  $('saved-path').textContent = $('downloads').hidden ? '' : 'Saved on this computer: ' + data.output_folder;
  displayLog(data.log?.trimEnd() || data.message || 'Waiting for processing to start…', Boolean(data.log));
  renderFiles(data.files, true);
  if (terminal) { clearInterval(polling); polling = null; setBusy(false); $('convert').textContent = 'Convert folder'; }
}
async function poll() {
  try { const response = await fetch(`/api/jobs/${jobId}`); if (response.status === 404) { clearInterval(polling); polling = null; localStorage.removeItem('chunavwala-job'); setBusy(false); error('Previous conversion not found. Select a folder to start again.'); return; } if (!response.ok) throw new Error('Could not read conversion status.'); displayStatus(await response.json()); error(''); }
  catch (err) { error('Connection interrupted. Keep the local app running. ' + err.message); }
}
$('convert').onclick = () => {
  if (busy || !files.length) return;
  if (files.length > 2000) { error('Choose a folder with 2,000 PDFs or fewer.'); return; }
  if (files.reduce((sum,file) => sum + file.size,0) > 4 * 1024 ** 3) { error('This folder exceeds 4 GB. Choose a smaller batch.'); return; }
  error(''); setBusy(true); $('convert').textContent = 'Uploading folder…';
  $('progress-panel').hidden = false; $('downloads').hidden = true; $('review-note').hidden = true; $('cancel').hidden = true;
  $('progress-elapsed').hidden = true;
  $('processing-log').open = true;
  displayLog('Waiting for the folder import to finish…', false);
  $('job-title').textContent = 'Importing your folder'; $('job-message').textContent = 'Copying selected PDFs into the local workspace.';
  const form = new FormData(); form.append('mode', document.querySelector('input[name=mode]:checked').value); form.append('english', $('english').checked ? 'transliterate' : 'blank');
  files.forEach(file => form.append('files', file, file.webkitRelativePath || file.name));
  if ($('template').files[0]) form.append('template', $('template').files[0]);
  const request = new XMLHttpRequest(); request.open('POST','/api/jobs'); request.setRequestHeader('X-Chunavwala','1');
  request.upload.onprogress = event => { if (event.lengthComputable) { $('progress-fill').style.width = (event.loaded/event.total*100) + '%'; $('job-message').textContent = `Importing ${Math.round(event.loaded/event.total*100)}% — files stay on this computer.`; }};
  request.onload = () => {
    if (request.status < 200 || request.status >= 300) { let message = 'Upload failed.'; try { const data = JSON.parse(request.responseText); message = typeof data.detail === 'string' ? data.detail : JSON.stringify(data.detail); } catch {} error(message); setBusy(false); $('convert').textContent = 'Convert folder'; return; }
    jobId = JSON.parse(request.responseText).job_id; localStorage.setItem('chunavwala-job',jobId); $('convert').textContent = 'Converting…';
    poll(); polling = setInterval(poll,1500);
  };
  request.onerror = () => { error('The local server is not reachable. Run start_chunavwala.ps1 and try again.'); setBusy(false); $('convert').textContent = 'Convert folder'; };
  request.send(form);
};
$('cancel').onclick = async () => { if (!jobId) return; $('cancel').disabled = true; try { await fetch(`/api/jobs/${jobId}/cancel`,{method:'POST',headers:{'X-Chunavwala':'1'}}); await poll(); } finally { $('cancel').disabled = false; } };
const previous = localStorage.getItem('chunavwala-job');
if (previous) { jobId = previous; setBusy(true); poll(); polling = setInterval(poll,1500); }
