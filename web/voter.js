const $ = id => document.getElementById(id);
const query = new URLSearchParams(location.search), job = query.get('job') || '', epic = (query.get('epic') || '').trim();
if (job) $('back').href = `/?job=${encodeURIComponent(job)}`;
function addRow(table, head, cells, label) {
  const row = table.insertRow(), name = document.createElement('th');
  name.scope = 'row'; name.textContent = head; row.append(name);
  if (label) { const mark = document.createElement('span'); mark.className = 'status-badge warning'; mark.textContent = label; name.append(' ', mark); row.className = 'different'; }
  for (const value of cells) {
    const cell = row.insertCell(), empty = value === null || value === '';
    cell.textContent = empty ? 'Blank' : value; cell.classList.toggle('blank', empty);
  }
}
function addHead(table, names) {
  const row = table.createTHead().insertRow();
  for (const name of names) { const cell = document.createElement('th'); cell.scope = 'col'; cell.textContent = name; row.append(cell); }
  table.createTBody();
}
const numbered = (name, list, number) => list.map((item, i) => list.length > 1 ? `${name} (${number(item, i)})` : name);
function show(data) {
  const {excel, mdb} = data;
  document.title = `${data.name || data.epic} · ${data.mdb_file}`;
  $('title').textContent = data.name || data.epic;
  $('source').textContent = data.mdb_file;
  $('message').textContent = !mdb.length ? `Voter ID ${data.epic} is not in ${data.mdb_file}. This may be a new voter.`
    : `Voter ID ${data.epic}` + (data.different ? '. The marked details are different.' : excel.length ? '. The name, father or husband, and house number match.' : '');
  if (!excel.length && mdb.length) $('message').textContent += data.excel_ready ? ' This voter is not in your Excel.' : ' Open the conversion page once to see your Excel here too.';
  for (const voter of excel) {
    const line = document.createElement('p');
    line.textContent = 'In the PDF: ' + [voter.pdf, voter.page && `page ${voter.page}`, voter.serial && `serial ${voter.serial}`].filter(Boolean).join(', ');
    if (voter.pdf_ready) {
      const link = document.createElement('a'); link.className = 'link-button'; link.textContent = 'Open PDF page';
      link.href = `/api/jobs/${job}/pdf?row=${voter.row}#page=${voter.page || 1}`; link.target = '_blank'; link.rel = 'noopener';
      line.append(' ', link);
    }
    if (voter.pdf || voter.page) $('places').append(line);
  }
  if (excel.length || mdb.length) {
    const table = $('compare-table');
    addHead(table, ['Detail', ...numbered('Your Excel', excel, item => `row ${item.row}`), ...numbered('MDB', mdb, (_, i) => `record ${i + 1}`)]);
    for (const item of data.details) addRow(table.tBodies[0], item.label, [...item.excel, ...item.mdb], item.different && 'Different');
    $('compare-panel').hidden = false;
  }
  if (mdb.length) {
    const table = $('record-table');
    $('record-place').textContent = `Table ${data.table} in ${data.mdb_path}`;
    addHead(table, ['MDB column', ...numbered('Value', mdb, (_, i) => `record ${i + 1}`)]);
    for (const column of Object.keys(mdb[0])) addRow(table.tBodies[0], column, mdb.map(record => record[column]));
    $('record-panel').hidden = false;
  }
}
async function load() {
  try {
    if (!/^[a-f0-9]{32}$/.test(job) || !epic) throw new Error('Open a voter from the comparison list, or enter a voter ID there.');
    const response = await fetch(`/api/jobs/${job}/voter?epic=${encodeURIComponent(epic)}`), data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(typeof data.detail === 'string' && data.detail !== 'Not Found' ? data.detail : 'The app has been updated. Open Start Chunavwala.bat again, then try this link.');
    show(data);
  } catch (err) {
    $('title').textContent = epic || 'No voter selected';
    $('message').textContent = err instanceof TypeError ? 'The local app is not running. Open Start Chunavwala.bat, then refresh this page.' : err.message;
    $('message').className = 'failed';
  }
}
load();
