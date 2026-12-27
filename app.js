// All file contents and passwords are processed in this page's dedicated Worker.
let worker = null, sequence = 0;
function runLocal(action, data, status, transfer = []) {
  return new Promise((resolve,reject)=>{
    if(!worker)worker=new Worker(new URL('./worker.mjs',location.href),{type:'module'});
    const id=++sequence;
    const t=setTimeout(()=> {worker?.terminate();worker=null;reject(new Error('核对时间过长，请减少工作表范围后重试。'));},180000);
    const done=()=>{clearTimeout(t);worker?.removeEventListener('message',receive);worker?.removeEventListener('error',failed);};
    const receive=event=>{
      const message=event.data;if(message.id!==id)return;
      if(message.progress){status.textContent=message.progress;return;}
      done();if(message.ok)resolve(message.result);else reject(new Error(message.error||'处理失败'));
    };
    const failed=()=>{done();worker?.terminate();worker=null;reject(new Error('浏览器核对组件发生错误，请刷新后重试。'));};
    worker.addEventListener('message',receive);worker.addEventListener('error',failed);
    try{worker.postMessage({id,action,data},transfer)}catch(e){done();reject(e)}
  });
}
const $ = id => document.getElementById(id);
let report = null, onlyProblems = true, page = 1;
const pageSize = 50;
for (const id of ['sheet-count', 'sheet-count-2']) {
  for (let count = 1; count <= 30; count++) $(id).add(new Option(String(count), String(count)));
  $(id).value = '16';
}
$('sheet-count').addEventListener('change', () => {
  $('draft-hint').textContent = `读取前 ${$('sheet-count').value} 个工作表 · 仅统计“学徒”列为空的行`;
  clearResults();
});
$('sheet-count-2').addEventListener('change', () => {
  $('draft2-hint').textContent = `选择文件后读取前 ${$('sheet-count-2').value} 个工作表并合并`;
  clearResults();
});
function updateFinalHint() {
  const start = $('final-sheet-start').value || '1';
  const end = $('final-sheet-end').value;
  $('final-hint').textContent = end ? `读取第 ${start}–${end} 张工作表` : `读取第 ${start} 张至最后一张工作表`;
  clearResults();
}
$('final-sheet-start').addEventListener('input', updateFinalHint);
$('final-sheet-end').addEventListener('input', updateFinalHint);
const now = new Date();
const previous = new Date(now.getFullYear(), now.getMonth() - 1, 1);
$('month').value = `${previous.getFullYear()}-${String(previous.getMonth() + 1).padStart(2, '0')}`;
const number = value => value == null ? '—' : Number(value.toFixed(6)).toString();
const el = (tag, text, cls) => { const node = document.createElement(tag); if (text != null) node.textContent = text; if (cls) node.className = cls; return node; };
for (const kind of ['final', 'draft', 'draft2']) {
  $(`${kind}-file`).addEventListener('change', event => {
    $(`${kind}-name`).textContent = event.target.files[0]?.name || (kind === 'draft2' ? '不合并第二份初稿' : '选择 .xlsx 文件');
    clearResults();
  });
}
function clearResults() {
  report = null; $('results').hidden = true; $('initial-state').hidden = false; $('message').hidden = true;
  $('export-status').hidden = true;
}
function renderDraftSheets(workbooks, sheets) {
  $('selected-sheets-title').textContent = `已读取 ${workbooks.length} 份初稿，共 ${sheets.length} 个工作表`;
  const columns = workbooks.map((book, index) => {
    const bookNumber = index + 1;
    const selected = sheets.filter(sheet => sheet.workbook_index == null
      ? sheet.workbook === book.name
      : sheet.workbook_index === bookNumber);
    const column = el('section', null, 'draft-column');
    const heading = el('h3');
    heading.append(
      el('span', `初稿 ${bookNumber}`, 'draft-label'),
      el('span', book.name, 'draft-name'),
      el('span', `${selected.length} 个工作表`, 'draft-count'),
    );
    const list = el('ol');
    for (const sheet of selected) {
      const item = el('li', sheet.sheet);
      item.value = sheet.position;
      list.append(item);
    }
    column.append(heading, list);
    return column;
  });
  $('selected-sheets-names').replaceChildren(...columns);
}
for (const id of ['month', 'scope', 'blank-policy', 'coverage']) $(id).addEventListener('change', clearResults);
$('upload-form').addEventListener('submit', async event => {
  event.preventDefault();
  const finalFile = $('final-file').files[0], draftFile = $('draft-file').files[0], secondDraftFile = $('draft2-file').files[0];
  clearResults();
  const msg = $('message'); msg.hidden = false; msg.className = '';
  if (!finalFile || !draftFile) { msg.textContent = '请选择最终考勤汇总表和第一份初稿。'; return; }
  const files = [finalFile, draftFile, ...(secondDraftFile ? [secondDraftFile] : [])];
  if (!files.every(f => /\.xlsx$/i.test(f.name))) { msg.textContent = '请选择 .xlsx 文件。'; msg.className = 'error'; return; }
  if (files.reduce((sum, file) => sum + file.size, 0) > 30 * 1024 * 1024 - 8192) { msg.textContent = '选择文件合计不能超过 30 MB。'; msg.className = 'error'; return; }
  const finalSheetStart = Number($('final-sheet-start').value), finalSheetEndText = $('final-sheet-end').value.trim();
  const finalSheetEnd = finalSheetEndText ? Number(finalSheetEndText) : null;
  if (!Number.isInteger(finalSheetStart) || finalSheetStart < 1 || finalSheetStart > 100 || (finalSheetEnd !== null && (!Number.isInteger(finalSheetEnd) || finalSheetEnd < finalSheetStart || finalSheetEnd > 100))) {
    msg.textContent = '总表工作表范围无效，请填写 1–100 的整数，并确保起始序号不大于结束序号。'; msg.className = 'error'; return;
  }
  const controls = [...document.querySelectorAll('#upload-form input, #upload-form select, #upload-form button')];
  controls.forEach(c => c.disabled = true);
  $('compare-button').textContent = '正在核对…'; msg.textContent = '正在读取工作表并按员工、日期汇总，请稍候…';
  try {
    const options = {month: $('month').value, scope: $('scope').value, blank_policy: $('blank-policy').value, coverage: $('coverage').value, sheet_count: Number($('sheet-count').value), second_sheet_count: Number($('sheet-count-2').value), draft_name: draftFile.name, second_draft_name: secondDraftFile?.name || '', final_sheet_start: finalSheetStart, final_sheet_end: finalSheetEnd};
    const password = $('final-password').value;
    const [final, draft, second] = await Promise.all([finalFile.arrayBuffer(), draftFile.arrayBuffer(), secondDraftFile ? secondDraftFile.arrayBuffer() : Promise.resolve(null)]);
    const data = await runLocal('compare', {final,draft,second,options,password}, msg, [final,draft,...(second?[second]:[])]);
    $('final-password').value = '';
    report = data; page = 1; onlyProblems = true;
    $('search').value = ''; $('date-filter').value = '';
    $('company-filter').replaceChildren(new Option('全部劳务公司', ''), ...[...new Set(data.results.map(r => r.company || '未填写'))].sort().map(s => new Option(s, s)));
    $('period').textContent = `${data.month.replace('-', ' 年 ')} 月 · ${data.draft_workbooks.length} 份初稿 · 共 ${data.draft_sheets.length} 个工作表`;
    $('selected-final-sheets-title').textContent = `总表第 ${data.options.final_sheet_start}–${data.options.final_sheet_end} 张中的可见工作表`;
    $('selected-final-sheets-names').textContent = data.selected_final_sheets.map(s => `${s.index}. ${s.sheet}`).join('、');
    renderDraftSheets(data.draft_workbooks, data.draft_sheets);
    $('metrics').replaceChildren();
    const summary = data.summary;
    $('duplicates-title').textContent = `重名员工名单：${data.duplicate_names.length} 个姓名（其中 ${data.duplicate_names.filter(x => x.in_draft).length} 个在本月初稿出现）`;
    $('duplicates-list').replaceChildren(...data.duplicate_names.map(x => el('li', `${x.name}：${x.ids.join('、')}${x.in_draft ? ' · 本月参与核对' : ''}；${x.sources.map(s => `${s.sheet}第${s.row}行`).join('、')}`)));
    const countedRecords = summary.records - summary.excluded_marked_rows;
    for (const [label, value, alert] of [['核对员工', summary.employees, false], ['计入工时的初稿明细', countedRecords, false], ['待复查员工', summary.problem_employees, true], ['待复查工时记录', summary.problem_days, true]]) {
      const card = el('div', null, `metric${alert ? ' alert' : ''}`); card.append(el('span', label), el('strong', value)); $('metrics').append(card);
    }
    $('notes-list').replaceChildren(...data.notes.map(note => el('li', note)));
    $('notes-box').hidden = !data.notes.length;
    $('notes-title').textContent = `表格读取说明（${data.notes.length}）`;
    $('issues-box').hidden = !data.issues.length;
    $('issues-box').open = !!data.issues.length;
    $('issues-title').textContent = `${data.issues.length} 条初稿数据需先核实；受影响日期不会判为通过`;
    $('issues-list').replaceChildren(...data.issues.map(i => el('div', `${i.workbook ? i.workbook + ' · ' : ''}${i.sheet} · 第 ${i.row} 行 · ${i.date || '日期未知'} · ${i.name || '名字缺失'} ${i.id}：${i.message}`, 'issue-line')));
    $('status-filter').replaceChildren(new Option('全部问题类型', ''), ...[...new Set(data.results.map(r => r.status))].filter(s => s !== '一致').map(s => new Option(s, s)));
    $('results').hidden = false; $('initial-state').hidden = true;
    msg.textContent = `核对完成：按员工、劳务公司和日期共核对 ${summary.checked} 条记录，${summary.problem_days} 条待复查。${data.issues.length ? '另有数据异常，请查看下方提示。' : ''}`;
    render();
  } catch (error) { msg.className = 'error'; msg.textContent = error.message; }
  finally { $('final-password').value = ''; controls.forEach(c => c.disabled = false); $('compare-button').textContent = '开始核对'; }
});
function filtered() {
  if (!report) return [];
  const query = $('search').value.trim().toLowerCase(), day = $('date-filter').value, status = $('status-filter').value;
  const company = $('company-filter').value;
  return report.results.filter(r => (!onlyProblems || r.status !== '一致') && (!query || `${r.name} ${r.id}`.toLowerCase().includes(query)) && (!day || r.date === day) && (!status || r.status === status) && (!company || (r.company || '未填写') === company));
}
function render() {
  const rows = filtered(), pages = Math.max(1, Math.ceil(rows.length / pageSize));
  page = Math.min(page, pages); $('result-body').replaceChildren();
  $('only-problems').classList.toggle('selected', onlyProblems); $('all-results').classList.toggle('selected', !onlyProblems);
  $('only-problems').setAttribute('aria-pressed', onlyProblems); $('all-results').setAttribute('aria-pressed', !onlyProblems);
  for (const item of rows.slice((page - 1) * pageSize, page * pageSize)) {
    const tr = el('tr', null, item.status === '一致' ? '' : 'problem');
    const name = el('td'); name.append(el('span', item.name, 'employee-name'), el('small', `${item.match_by}匹配 · 工号 ${item.id || '未填'}`));
    const status = el('td'); status.append(el('span', item.status, `badge${item.status === '一致' ? ' ok' : ''}`));
    const action = el('td'), button = el('button', '展开', 'source-toggle'); button.type = 'button'; button.setAttribute('aria-expanded', 'false'); action.append(button);
    const draftHours = el('td', number(item.draft_hours));
    const excluded = item.draft_sources.filter(s => s.counted === false);
    if (excluded.length) draftHours.append(el('small', `“学徒”列有内容，已排除 ${excluded.length} 条`));
    tr.append(el('td', item.date, 'day'), name, el('td', item.company || '未填写'), el('td', item.apprentice || '—'), draftHours, el('td', number(item.final_hours)), el('td', item.delta > 0 ? `+${number(item.delta)}` : number(item.delta), item.delta ? 'delta' : ''), status, action);
    const detail = el('tr', null, 'source-detail'); detail.hidden = true;
    const cell = el('td'); cell.colSpan = 9; cell.append(el('p', item.explanation || '初稿汇总与总表一致。', 'explanation'));
    const cols = el('div', null, 'source-columns');
    for (const [label, sources] of [['初稿明细（已标明排除项）', item.draft_sources], ['总表位置', item.final_sources]]) {
      const col = el('div'); col.append(el('h4', label));
      if (!sources.length) col.append(el('div', '未找到记录', 'source-line'));
      sources.forEach(s => col.append(el('div', `${s.workbook ? s.workbook + ' · ' : ''}${s.sheet} · 第 ${s.row} 行 · ${s.cell}${s.name ? ' · ' + s.name : ''} · ${s.company || '劳务公司未填'}（${(s.company_cells || []).join('、') || '未找到公司列'}）${s.apprentice ? ' · 学徒：' + s.apprentice + '（' + (s.apprentice_cells || []).join('、') + '）' : ''} · 工号 ${s.id || '未填'}：${number(s.hours)} 小时${s.counted === false ? ' · ' + (s.excluded_reason || '未计入汇总') : ''}${s.company_issue ? ' · ' + s.company_issue : ''}`, 'source-line')));
      cols.append(col);
    }
    cell.append(cols); detail.append(cell);
    button.addEventListener('click', () => { detail.hidden = !detail.hidden; button.textContent = detail.hidden ? '展开' : '收起'; button.setAttribute('aria-expanded', !detail.hidden); });
    $('result-body').append(tr, detail);
  }
  $('empty').hidden = !!rows.length; $('result-count').textContent = `共 ${rows.length} 条 · 每页 ${pageSize} 条`;
  $('page-label').textContent = `${page} / ${pages}`; $('prev').disabled = page === 1; $('next').disabled = page === pages;
}
for (const id of ['search', 'date-filter', 'status-filter', 'company-filter']) $(id).addEventListener('input', () => { page = 1; render(); });
$('only-problems').addEventListener('click', () => { onlyProblems = true; page = 1; render(); });
$('all-results').addEventListener('click', () => { onlyProblems = false; page = 1; render(); });
$('prev').addEventListener('click', () => { page--; render(); });
$('next').addEventListener('click', () => { page++; render(); });
function exportSources(list) {
  return list.map(s => `${s.workbook ? s.workbook + ' · ' : ''}${s.sheet}!${s.cell}=${number(s.hours)}（${s.name || ''}，${s.company || '劳务公司未填'}，公司位置 ${(s.company_cells || []).join('、')}，学徒 ${s.apprentice || '未填'}，工号 ${s.id || '未填'}${s.counted === false ? '，' + (s.excluded_reason || '未计入汇总') : ''}）`).join('；');
}

$('export').addEventListener('click', async event => {
  const button = event.currentTarget;
  if (!report || button.disabled) return;
  const currentReport = report, month = report.month;
  const status = $('export-status');
  const label = button.textContent;
  button.disabled = true;
  button.textContent = '正在生成 Excel…';
  status.textContent = '正在生成 Excel 文件，请稍候。';
  status.hidden = false;
  try {
    const rows = filtered().map(r => [
      r.date, r.id, r.name, r.company || '未填写', r.apprentice, r.match_by,
      r.draft_hours, r.final_hours, r.delta, r.status, r.explanation,
      exportSources(r.draft_sources), exportSources(r.final_sources),
    ]);
    const bytes = await runLocal('export', {month, rows}, status);
    const file = new Blob([bytes], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    if (report !== currentReport) return;
    const link = el('a');
    const url = URL.createObjectURL(file);
    link.href = url;
    link.download = `工时核对-${month}.xlsx`;
    try {
      document.body.append(link);
      link.click();
      status.textContent = 'Excel 文件已生成。';
    } finally {
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
    }
  } catch (error) {
    if (report === currentReport) {
      status.textContent = error.message;
    }
  } finally {
    button.disabled = false;
    button.textContent = label;
  }
});

