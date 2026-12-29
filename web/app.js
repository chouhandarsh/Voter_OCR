const $ = id => document.getElementById(id);
let files = [], jobId = null, busy = false, polling = null;
const size = bytes => bytes >= 1024 ** 2 ? (bytes / 1024 ** 2).toFixed(1) + ' MB' : Math.ceil(bytes / 1024) + ' KB';
function error(message) { $('error').textContent = message; $('error').hidden = !message; }
function setBusy(value) {
  busy = value;
  $('convert').disabled = value || !files.length;
  $('choose-folder').disabled = value;
  $('clear').disabled = value;
  document.querySelectorAll('.configuration input').forEach(input => input.disabled = value);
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
// The same rules as the server, checked before a large folder is copied.
function nameProblem(name) {
  if (/[<>:"/\\|?*\x00-\x1f]/.test(name)) return 'The name cannot contain any of these: < > : " / \\ | ? *';
  if (name.endsWith('.')) return 'The name cannot end with a dot.';
  return '';
}
const spaced = value => value.trim().replace(/\s+/g, ' ');
let nameTyped = false, pickedFolder = '';
const chosenName = () => spaced($('job-name-input').value) || pickedFolder;
function showName() {
  const name = chosenName(), problem = nameProblem(name);
  $('job-name-help').textContent = problem || 'Your folder and Excel file get this name.';
  $('job-name-help').classList.toggle('failed', Boolean(problem));
  $('summary-output').textContent = name && !problem ? name + '.xlsx' : '.xlsx';
}
$('job-name-input').oninput = () => { nameTyped = Boolean(spaced($('job-name-input').value)); showName(); };
$('choose-folder').onclick = () => $('folder-input').click();
$('folder-input').onchange = event => {
  files = Array.from(event.target.files).filter(file => file.name.toLowerCase().endsWith('.pdf')).sort((a,b) => (a.webkitRelativePath || a.name).localeCompare(b.webkitRelativePath || b.name, undefined, {numeric:true}));
  error(files.length ? '' : 'This folder contains no PDF files. Choose a different folder.');
  $('folder-title').textContent = files.length ? (files[0].webkitRelativePath.split('/')[0] || 'Folder selected') : 'Start with a folder of PDFs';
  $('folder-description').textContent = files.length ? `${files.length.toLocaleString()} PDF files ready for conversion.` : 'Choose a folder from your computer. We’ll find the PDFs inside.';
  $('choose-folder').textContent = files.length ? 'Change folder' : 'Choose folder';
  pickedFolder = files.length ? spaced((files[0].webkitRelativePath.split('/')[0] || '').slice(0, 80)) : '';
  if (!nameTyped) $('job-name-input').value = pickedFolder;
  showName();
  $('summary-count').textContent = files.length.toLocaleString();
  $('summary-size').textContent = files.length ? size(files.reduce((total,file) => total + file.size, 0)) : '—';
  $('clear').hidden = !files.length; $('convert').disabled = !files.length;
  renderFiles(files.map(file => ({name:file.webkitRelativePath || file.name, size:file.size})));
};
$('clear').onclick = () => { $('folder-input').value = ''; $('folder-input').dispatchEvent(new Event('change')); error(''); };
document.querySelectorAll('input[name=mode]').forEach(input => input.onchange = () => {
  document.querySelectorAll('.mode-card').forEach(card => card.classList.toggle('selected', card.querySelector('input').checked));
  $('summary-mode').textContent = input.value === 'ocr' ? 'Hindi OCR · GPU' : 'Direct text';
  $('speed-field').hidden = input.value === 'ocr';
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
  // A reply that was requested before a rename still has the old name.
  if (renaming === null && data.renames === renames) {
    if (document.activeElement !== $('save-name')) $('save-name').value = data.name || '';
    savedName = data.name || ''; showSaveHelp();
  }
  $('saved-path').textContent = $('downloads').hidden ? '' : 'Saved on this computer: ' + data.output_folder;
  displayLog(data.log?.trimEnd() || data.message || 'Waiting for processing to start…', Boolean(data.log));
  renderFiles(data.files, true);
  if (terminal && data.downloads?.excel) openFix(); else { $('fix-panel').hidden = true; renderSelection(); }
  if (terminal) { clearInterval(polling); polling = null; setBusy(false); $('convert').textContent = 'Convert folder'; }
}
async function poll() {
  const renamesBefore = renames;
  try { const response = await fetch(`/api/jobs/${jobId}`); if (response.status === 404) { clearInterval(polling); polling = null; localStorage.removeItem('chunavwala-job'); setBusy(false); error('Previous conversion not found. Select a folder to start again.'); return; } if (!response.ok) throw new Error('Could not read conversion status.'); displayStatus({...await response.json(), renames:renamesBefore}); error(''); }
  catch (err) { error('Connection interrupted. Keep the local app running. ' + err.message); }
}
$('convert').onclick = () => {
  if (busy || !files.length) return;
  if (files.length > 2000) { error('Choose a folder with 2,000 PDFs or fewer.'); return; }
  if (files.reduce((sum,file) => sum + file.size,0) > 4 * 1024 ** 3) { error('This folder exceeds 4 GB. Choose a smaller batch.'); return; }
  if (nameProblem(chosenName())) { error(nameProblem(chosenName())); $('job-name-input').focus(); return; }
  error(''); setBusy(true); $('convert').textContent = 'Uploading folder…';
  saveResult('');
  $('fix-panel').hidden = true; clearTimeout(fixTimer); renderSelection();
  $('progress-panel').hidden = false; $('downloads').hidden = true; $('review-note').hidden = true; $('cancel').hidden = true;
  $('progress-elapsed').hidden = true;
  $('processing-log').open = true;
  displayLog('Waiting for the folder import to finish…', false);
  $('job-title').textContent = 'Importing your folder'; $('job-message').textContent = 'Copying selected PDFs into the local workspace.';
  const form = new FormData(); form.append('mode', document.querySelector('input[name=mode]:checked').value); form.append('english', $('english').checked ? 'transliterate' : 'blank');
  form.append('name', chosenName()); form.append('speed', document.querySelector('input[name=speed]:checked').value);
  files.forEach(file => form.append('files', file, file.webkitRelativePath || file.name));
  if ($('template').files[0]) form.append('template', $('template').files[0]);
  const request = new XMLHttpRequest(); request.open('POST','/api/jobs'); request.setRequestHeader('X-Chunavwala','1');
  request.upload.onprogress = event => { if (event.lengthComputable) { $('progress-fill').style.width = (event.loaded/event.total*100) + '%'; $('job-message').textContent = `Importing ${Math.round(event.loaded/event.total*100)}% — files stay on this computer.`; }};
  request.onload = () => {
    if (request.status < 200 || request.status >= 300) { let message = 'Upload failed.'; try { const data = JSON.parse(request.responseText); message = typeof data.detail === 'string' ? data.detail : JSON.stringify(data.detail); } catch {} error(message); setBusy(false); $('convert').textContent = 'Convert folder'; return; }
    nameTyped = false;  // The next folder starts with its own name.
    jobId = JSON.parse(request.responseText).job_id; localStorage.setItem('chunavwala-job',jobId); $('convert').textContent = 'Converting…';
    poll(); polling = setInterval(poll,1500);
  };
  request.onerror = () => { error('The local server is not reachable. Run start_chunavwala.ps1 and try again.'); setBusy(false); $('convert').textContent = 'Convert folder'; };
  request.send(form);
};
let saveFolder = '', savedName = '', renaming = null, renames = 0;
function showSaveHelp(problem = '') {
  $('save-name-help').textContent = problem || (!savedName ? 'Enter a name for the folder and its files.'
    : saveFolder ? `Files are saved in a folder named ${savedName}.`
    : `Files download as ${savedName}.xlsx. To save them in a folder named ${savedName}, use Select folder.`);
  $('save-name-help').classList.toggle('failed', Boolean(problem));
}
async function renameJob() {
  const name = spaced($('save-name').value), job = jobId;
  renames += 1;
  if (name === savedName) { $('save-name').value = savedName; showSaveHelp(); return true; }
  try {
    if (!name) throw new Error('Enter a name.');
    const saved = await localRequest(`/api/jobs/${job}/name`, 'POST', {name});
    if (job !== jobId) return true;
    savedName = saved.name; $('save-name').value = saved.name;
    $('saved-path').textContent = 'Saved on this computer: ' + saved.output_folder;
    showSaveHelp(); return true;
  } catch (err) { showSaveHelp(err.message); return false; }
}
$('save-name').onchange = () => { renaming = renameJob().finally(() => { renaming = null; }); };
$('save-name').onkeydown = event => { if (event.key === 'Enter') $('save-name').blur(); };
function saveResult(message, failed = false, place = 'save-result') {
  $(place).textContent = message;
  $(place).hidden = !message;
  $(place).classList.toggle('failed', failed);
}
function displaySaveFolder(folder) {
  saveFolder = folder;
  $('save-folder').textContent = folder || 'Browser downloads folder';
  $('choose-save-folder').textContent = folder ? 'Change folder' : 'Select folder';
  $('clear-save-folder').hidden = !folder;
  showSaveHelp();
}
async function checkVersion() {
  try {
    const health = await (await fetch('/api/health')).json();
    $('update-notice').hidden = Boolean(health.version) && !health.outdated;
  } catch { /* The connection message is shown elsewhere. */ }
}
checkVersion();
window.addEventListener('focus', checkVersion);
async function localRequest(path, method = 'POST', body = null) {
  const headers = {'X-Chunavwala':'1', ...(body && {'Content-Type':'application/json'})};
  const response = await fetch(path, {method, headers, body: body && JSON.stringify(body)});
  const data = await response.json().catch(() => ({}));
  if (response.status === 404 && data.detail === 'Not Found') checkVersion();
  if (!response.ok) throw new Error(typeof data.detail === 'string' ? data.detail : 'The local app could not complete this request.');
  return data;
}
$('choose-save-folder').onclick = async () => {
  $('choose-save-folder').disabled = true; saveResult('Choose a folder in the window that opened.');
  try { displaySaveFolder((await localRequest('/api/save-folder/choose')).folder); saveResult(''); }
  catch (err) { saveResult(err.message, true); }
  finally { $('choose-save-folder').disabled = false; }
};
$('clear-save-folder').onclick = async () => {
  try { displaySaveFolder((await localRequest('/api/save-folder/clear')).folder); saveResult(''); }
  catch (err) { saveResult(err.message, true); }
};
for (const kind of ['excel', 'report', 'issues', 'fixed', 'changes']) {
  const place = ['fixed', 'changes'].includes(kind) ? 'fix-save-result' : 'save-result';
  let saving = false;
  $(`download-${kind}`).onclick = async event => {
    const link = event.currentTarget.href, pending = renaming;
    if (!saveFolder && !pending) return;
    event.preventDefault();
    // Clicking a download straight after typing a name must use the new name.
    if (pending && !await pending) return;
    if (!saveFolder) { location.href = link; return; }
    if (saving) return;
    saving = true; saveResult('Saving…', false, place);
    try { saveResult('Saved: ' + (await localRequest(`/api/jobs/${jobId}/save/${kind}`)).path, false, place); }
    catch (err) { saveResult(err.message, true, place); }
    finally { saving = false; }
  };
}
localRequest('/api/save-folder', 'GET').then(data => displaySaveFolder(data.folder)).catch(() => {});
$('cancel').onclick = async () => { if (!jobId) return; $('cancel').disabled = true; try { await fetch(`/api/jobs/${jobId}/cancel`,{method:'POST',headers:{'X-Chunavwala':'1'}}); await poll(); } finally { $('cancel').disabled = false; } };
// ---------------------------------------------------------------- compare, dictionary and fixes
const PAGE = 100;
const places = {names:'Names', address:'Address'};
const reach = {all:'Every voter', safe:'Every voter, unless their MDB record disagrees', edited:'Every voter, unless their MDB record has the wrong word'};
let suggestions = [], selected = new Set(), shownSuggestions = PAGE;
let dictionary = [], dictionaryRevision = '', shownDictionary = PAGE;
let fix = {state:'none'}, fixJob = null, fixTimer = null;
const matches = (item, text) => !text || item.wrong.includes(text) || item.correct.includes(text);
const typed = id => $(id).value.trim().normalize('NFC');
// The form the server saves: no invisible joiners or extra spaces.
const plain = text => spaced(text.replace(/[\u200b-\u200f\ufeff]/g, '')).normalize('NFC');
const fixing = () => ['queued','running'].includes(fix.state);
function cells(row, values) { for (const value of values) row.insertCell().append(value); }
function emptyRow(body, columns, text) { const cell = body.insertRow().insertCell(); cell.colSpan = columns; cell.className = 'empty-state'; cell.textContent = text; }

// Edits are saved one after another, and Apply changes waits for the last one.
let edits = Promise.resolve(true), unsaved = 0;
function wordInput(value, label, save) {
  const input = document.createElement('input');
  input.className = 'text-input word-input'; input.value = value; input.maxLength = 200; input.autocomplete = 'off'; input.spellcheck = false;
  input.setAttribute('aria-label', label);
  input.onkeydown = event => {
    if (event.isComposing) return;
    if (event.key === 'Escape') input.value = value;
    if (event.key === 'Enter' || event.key === 'Escape') input.blur();
  };
  input.onchange = () => {
    const wanted = plain(input.value);
    if (wanted === value) { input.value = value; return; }
    if (!unsaved) edits = Promise.resolve(true);  // forget an earlier edit that was refused
    unsaved += 1;
    edits = edits.then(async ok => {
      const saved = await save(wanted);
      if (saved) value = wanted;
      input.value = value;
      unsaved -= 1;
      return ok && saved;
    });
  };
  return input;
}
// Only the other table is drawn again, so that typing in the next box is not interrupted.
async function saveEdit(path, body, message, place, redraw) {
  try {
    const data = await localRequest(path, 'POST', body);
    dictionary = data.entries; dictionaryRevision = data.revision;
    $('dictionary-count').textContent = dictionary.length.toLocaleString();
    redraw(); renderFix(); saveResult(message, false, place);
    return data;
  } catch (err) { saveResult(err.message, true, place); return null; }
}
const savedWords = () => new Map(dictionary.map(item => [item.id, item]));
function listedSuggestions() { return suggestions.filter(item => matches(item, typed('suggestion-search'))); }
function renderSelection() {
  const saved = savedWords(), listed = listedSuggestions().filter(item => !saved.has(item.id));
  const chosen = listed.filter(item => selected.has(item.id)).length;
  $('select-all').checked = chosen > 0 && chosen === listed.length;
  $('select-all').indeterminate = chosen > 0 && chosen < listed.length;
  $('select-all').disabled = !listed.length;
  const words = [selected.size && `${selected.size.toLocaleString()} ticked`, dictionary.length && `${dictionary.length.toLocaleString()} in the dictionary`].filter(Boolean);
  const ready = !$('fix-panel').hidden;
  document.querySelectorAll('.apply-changes').forEach(button => { button.disabled = fixing(); button.hidden = !ready; });
  document.querySelectorAll('.apply-note').forEach(note => {
    note.textContent = !ready ? '' : words.length ? `Words to correct: ${words.join(' + ')}` : 'No words to correct. This only adds the English address and section.';
  });
}
function renderSuggestions() {
  $('suggestion-count').textContent = suggestions.length.toLocaleString();
  const saved = savedWords(), listed = listedSuggestions(), body = $('suggestion-list'); body.replaceChildren();
  if (!listed.length) emptyRow(body, 6, typed('suggestion-search') ? 'No word matches your search.' : 'No conversion mistakes found.');
  for (const item of listed.slice(0, shownSuggestions)) {
    const box = document.createElement('input'), status = document.createElement('span'); box.type = 'checkbox';
    const show = entry => { box.checked = Boolean(entry) || selected.has(item.id); box.disabled = Boolean(entry); status.textContent = entry ? 'In dictionary' : item.reason; };
    show(saved.get(item.id));
    box.setAttribute('aria-label', `Select ${item.wrong}`);
    box.onchange = () => { selected[box.checked ? 'add' : 'delete'](item.id); renderSelection(); };
    const correct = wordInput((saved.get(item.id) || item).correct, `Correct word for ${item.wrong}`, async word => {
      const entry = savedWords().get(item.id), {scope, wrong, reason} = item;
      selected.delete(item.id);
      const data = entry
        ? await saveEdit('/api/dictionary/update', {id:entry.id, wrong, correct:word}, `Saved: ${wrong} → ${word}`, 'suggestion-message', renderDictionary)
        : await saveEdit('/api/dictionary/add', {entries:[{scope, wrong, correct:word, where:'edited', reason}]}, `Saved in the dictionary: ${wrong} → ${word}`, 'suggestion-message', renderDictionary);
      if (!data && !entry && box.checked) selected.add(item.id);
      show(savedWords().get(item.id)); renderSelection();
      return Boolean(data);
    });
    const row = body.insertRow();
    cells(row, [box, item.wrong, correct, places[item.scope], status, item.affected.toLocaleString()]);
    if (item.also_in_mdb) {
      const note = document.createElement('div'); note.className = 'count-detail';
      note.textContent = `The MDB also has the first spelling for ${item.also_in_mdb.toLocaleString()} other voters. They stay unchanged.`;
      row.cells[4].append(note);
    }
  }
  $('more-suggestions').hidden = listed.length <= shownSuggestions;
  $('more-suggestions').textContent = `Show more (${(listed.length - shownSuggestions).toLocaleString()} left)`;
  renderSelection();
}
function renderDictionary() {
  const search = typed('dictionary-search'), listed = dictionary.filter(item => matches(item, search));
  $('dictionary-count').textContent = dictionary.length.toLocaleString();
  $('dictionary-search').hidden = !dictionary.length;
  $('delete-shown').hidden = !listed.length;
  $('delete-shown').textContent = search ? `Delete ${listed.length.toLocaleString()} found` : 'Delete all';
  const body = $('dictionary-list'); body.replaceChildren();
  if (!listed.length) emptyRow(body, 5, dictionary.length ? 'No word matches your search.' : 'No corrections yet. Compare with an MDB, or add a word above.');
  for (const item of listed.slice(0, shownDictionary)) {
    let entry = item;
    const reached = document.createElement('span'); reached.textContent = reach[item.where];
    const editor = (field, label) => wordInput(item[field], label, async word => {
      const change = {id:entry.id, wrong:entry.wrong, correct:entry.correct, [field]:word};
      const data = await saveEdit('/api/dictionary/update', change, `Saved: ${change.wrong} → ${change.correct}`, 'dictionary-message', renderSuggestions);
      if (data) { entry = data.entry; reached.textContent = reach[entry.where]; }
      return Boolean(data);
    });
    const remove = document.createElement('button'); remove.type = 'button'; remove.className = 'text-button'; remove.textContent = 'Delete';
    remove.setAttribute('aria-label', `Delete ${item.wrong}`);
    remove.onclick = () => changeDictionary('delete', {ids:[entry.id]}, `Deleted: ${entry.wrong}`);
    cells(body.insertRow(), [editor('wrong', `Wrong word ${item.wrong}`), editor('correct', `Correct word for ${item.wrong}`), places[item.scope], reached, remove]);
  }
  $('more-dictionary').hidden = listed.length <= shownDictionary;
  $('more-dictionary').textContent = `Show more (${(listed.length - shownDictionary).toLocaleString()} left)`;
}
function showDictionary(data) {
  dictionary = data.entries; dictionaryRevision = data.revision;
  for (const item of dictionary) selected.delete(item.id);
  renderDictionary(); renderSuggestions(); renderFix();
}
async function changeDictionary(action, body, message) {
  try { showDictionary(await localRequest(`/api/dictionary/${action}`, 'POST', body)); saveResult(message, false, 'dictionary-message'); return true; }
  catch (err) { saveResult(err.message, true, 'dictionary-message'); return false; }
}

function renderFix() {
  const active = fixing();
  $('compare').disabled = active;
  $('fix-message').textContent = fix.message || '';
  if (fix.output_folder && !$('downloads').hidden) $('saved-path').textContent = 'Saved on this computer: ' + fix.output_folder;
  $('fix-message').classList.toggle('failed', fix.state === 'failed');
  $('fix-downloads').hidden = active || !fix.fixed_ready;
  $('fix-stale').hidden = active || !fix.applied || fix.applied.revision === dictionaryRevision;
  for (const kind of ['fixed', 'changes']) $(`download-${kind}`).href = `/api/jobs/${jobId}/download/${kind}`;
  $('download-excel').textContent = fix.fixed_ready ? 'Download original Excel' : 'Download Excel';
  $('compare-results').hidden = !fix.compared;
  if (fix.compared) {
    const counts = fix.compared.counts, list = $('compare-counts'); list.replaceChildren();
    for (const [label, value] of [['MDB file', fix.compared.mdb.split(/[\\/]/).pop()], ['Voters in both', counts.matched],
      ['Everything matches', counts.all_match], ['Not in the MDB', counts.not_in_mdb], ['Voter ID blank', counts.no_epic], ['House number differs', counts.house_differs]]) {
      const box = document.createElement('div'), name = document.createElement('dt'), number = document.createElement('dd');
      name.textContent = label; number.textContent = typeof value === 'string' ? value : (value || 0).toLocaleString();
      box.append(name, number); list.append(box);
    }
  }
  renderSelection();
}
async function loadSuggestions() {
  const job = jobId, data = await localRequest(`/api/jobs/${job}/suggestions`, 'GET');
  if (job !== jobId) return;
  const saved = new Set(dictionary.map(item => item.id));
  suggestions = data.suggestions;
  // Tick clear mistakes once, after a comparison. Later, a word that is not in the dictionary was left out on purpose.
  const applied = fix.applied && fix.applied.finished_at > (fix.compared?.finished_at || 0);
  selected = new Set(suggestions.filter(item => item.recommended && !applied && !saved.has(item.id)).map(item => item.id));
  shownSuggestions = PAGE; renderSuggestions();
}
async function pollFix() {
  clearTimeout(fixTimer);
  const job = jobId, wasComparing = fixing() && fix.task === 'compare';
  try {
    const latest = await localRequest(`/api/jobs/${job}/fix`, 'GET');
    if (job !== jobId) return;
    fix = latest;
    if (wasComparing && fix.state === 'done') await loadSuggestions();
    renderFix();
  } catch (err) { $('fix-message').textContent = err.message; }
  if (fixing()) fixTimer = setTimeout(pollFix, 1000);
}
async function openFix() {
  $('fix-panel').hidden = false;
  if (fixJob === jobId) return;
  fixJob = jobId; fix = {state:'none'}; suggestions = []; selected.clear(); saveResult('', false, 'fix-save-result'); saveResult('', false, 'suggestion-message');
  try {
    showDictionary(await localRequest('/api/dictionary', 'GET'));
    fix = await localRequest(`/api/jobs/${jobId}/fix`, 'GET');
    await loadSuggestions();
  }
  catch (err) { saveResult(err.message, true, 'dictionary-message'); }
  pollFix();
}
async function startFix(path, body) {
  saveResult('', false, 'fix-save-result');
  try { fix = {...fix, ...await localRequest(path, 'POST', body)}; renderFix(); pollFix(); }
  catch (err) { fix = {...fix, state:'failed', message:err.message}; renderFix(); }
}
$('compare').onclick = async () => {
  $('compare').disabled = true; $('fix-message').classList.remove('failed'); $('fix-message').textContent = 'Choose the MDB file in the window that opened.';
  try {
    const {path} = await localRequest('/api/choose-mdb');
    if (path) await startFix(`/api/jobs/${jobId}/compare`, {path}); else renderFix();
  } catch (err) { fix = {...fix, state:'failed', message:err.message}; renderFix(); }
};
async function applyChanges() {
  // Clicking the button straight after typing must include that edit.
  if (unsaved && !await edits || fixing()) return;
  document.querySelectorAll('.apply-changes').forEach(button => button.disabled = true);
  $('fix-panel').scrollIntoView();
  const entries = suggestions.filter(item => selected.has(item.id)).map(({scope, wrong, correct, where, reason}) => ({scope, wrong, correct, where, reason}));
  if (entries.length && !await changeDictionary('add', {entries}, `Added ${entries.length.toLocaleString()} ${entries.length === 1 ? 'word' : 'words'}.`)) {
    fix = {...fix, message:$('dictionary-message').textContent}; renderFix(); return;
  }
  startFix(`/api/jobs/${jobId}/apply`);
}
document.querySelectorAll('.apply-changes').forEach(button => button.onclick = applyChanges);
$('select-all').onchange = event => {
  const saved = savedWords();
  for (const item of listedSuggestions()) if (!saved.has(item.id)) selected[event.target.checked ? 'add' : 'delete'](item.id);
  renderSuggestions();
};
$('suggestion-search').oninput = () => { shownSuggestions = PAGE; renderSuggestions(); };
$('more-suggestions').onclick = () => { shownSuggestions += PAGE; renderSuggestions(); };
$('dictionary-search').oninput = () => { shownDictionary = PAGE; renderDictionary(); };
$('more-dictionary').onclick = () => { shownDictionary += PAGE; renderDictionary(); };
$('delete-shown').onclick = () => {
  const listed = dictionary.filter(item => matches(item, typed('dictionary-search')));
  if (confirm(`Delete ${listed.length.toLocaleString()} ${listed.length === 1 ? 'correction' : 'corrections'} from the dictionary?`))
    changeDictionary('delete', {ids:listed.map(item => item.id)}, `Deleted ${listed.length.toLocaleString()}.`);
};
$('dictionary-form').onsubmit = async event => {
  event.preventDefault();
  const entry = {scope:$('new-scope').value, wrong:$('new-wrong').value, correct:$('new-correct').value};
  if (await changeDictionary('add', {entries:[entry]}, `Added: ${entry.wrong} → ${entry.correct}`)) { $('new-wrong').value = ''; $('new-correct').value = ''; $('new-wrong').focus(); }
};
localRequest('/api/dictionary', 'GET').then(showDictionary).catch(err => saveResult(err.message, true, 'dictionary-message'));
// A link such as /?job=<job ID> opens an earlier conversion instead of the latest one.
const linked = new URLSearchParams(location.search).get('job');
if (/^[a-f0-9]{32}$/.test(linked || '')) { localStorage.setItem('chunavwala-job', linked); history.replaceState(null, '', '/'); }
const previous = localStorage.getItem('chunavwala-job');
if (previous) { jobId = previous; setBusy(true); poll(); polling = setInterval(poll,1500); }
