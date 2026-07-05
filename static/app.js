let jobId = '';
let rawRows = [];
let visibleRows = [];
let pollTimer = null;

const $ = (id) => document.getElementById(id);
const fileInput = $('fileInput');
const fileText = $('fileText');
const uploadBtn = $('uploadBtn');
const queryBtn = $('queryBtn');
const exportAllBtn = $('exportAllBtn');
const exportFilteredBtn = $('exportFilteredBtn');
const resultBody = $('resultBody');

fileInput.addEventListener('change', () => {
  fileText.textContent = fileInput.files[0] ? fileInput.files[0].name : '选择 Excel 文件（.xlsx）';
});

uploadBtn.addEventListener('click', uploadExcel);
queryBtn.addEventListener('click', startQuery);
exportAllBtn.addEventListener('click', () => exportExcel(false));
exportFilteredBtn.addEventListener('click', () => exportExcel(true));
['classFilter', 'statusFilter', 'batchFilter', 'keywordInput', 'maskIdCheck'].forEach(id => {
  $(id).addEventListener('input', renderTable);
});

async function uploadExcel() {
  if (!fileInput.files[0]) {
    showMessage('请先选择 xlsx 文件。', 'error');
    return;
  }
  const formData = new FormData();
  formData.append('file', fileInput.files[0]);
  setLoading(uploadBtn, true, '解析中...');
  showMessage('正在解析报名表...', 'muted');
  clearProgress();
  try {
    const res = await fetch('/api/upload', { method: 'POST', body: formData });
    const json = await res.json();
    if (!json.ok) throw new Error(json.message || '上传失败');
    jobId = json.data.jobId;
    rawRows = (json.data.students || []).map(s => ({
      no: s.no, name: s.name, gender: s.gender, idNumber: s.idNumber,
      className: s.className, studentNo: s.studentNo, goods: '', batchName: '', amountYuan: 0,
      payStatus: '待查询', queryTime: '', error: '', rowNo: s.rowNo, sheetName: s.sheetName
    }));
    resetFilters(json.data.classes || [], []);
    updateStats({ total: json.data.total, paid: 0, unpaid: 0, noRecord: 0, failed: 0, pending: json.data.total, paidAmount: 0 });
    renderTable();
    queryBtn.disabled = false;
    exportAllBtn.disabled = false;
    exportFilteredBtn.disabled = false;
    showMessage(`解析成功：识别到 ${json.data.total} 名学生。`, 'ok');
  } catch (err) {
    showMessage(err.message, 'error');
  } finally {
    setLoading(uploadBtn, false, '解析报名表');
  }
}

async function startQuery() {
  if (!jobId) return;
  setLoading(queryBtn, true, '查询中...');
  $('progressWrap').classList.remove('hidden');
  updateProgress(0, rawRows.length || 0);
  try {
    const res = await fetch('/api/query/start', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ jobId, workers: 5 })
    });
    const json = await res.json();
    if (!json.ok) throw new Error(json.message || '启动查询失败');
    showMessage('已开始查询缴费状态，表格会自动刷新。', 'muted');
    startPolling();
  } catch (err) {
    showMessage(err.message, 'error');
    setLoading(queryBtn, false, '开始查询缴费');
  }
}

function startPolling() {
  if (pollTimer) clearInterval(pollTimer);
  pollTimer = setInterval(fetchStatus, 1200);
  fetchStatus();
}

async function fetchStatus() {
  if (!jobId) return;
  try {
    const res = await fetch(`/api/query/status?jobId=${encodeURIComponent(jobId)}`);
    const json = await res.json();
    if (!json.ok) throw new Error(json.message || '获取进度失败');
    const data = json.data;
    rawRows = data.results && data.results.length ? data.results : rawRows;
    updateProgress(data.done, data.total);
    updateStats(data.stats || {});
    resetFilters(data.classes || getUnique(rawRows, 'className'), data.batchNames || getUnique(rawRows, 'batchName'), true);
    renderTable();
    if (!data.querying) {
      clearInterval(pollTimer);
      pollTimer = null;
      setLoading(queryBtn, false, '重新查询缴费');
      showMessage(`查询完成：共处理 ${data.done}/${data.total} 名学生。`, 'ok');
    }
  } catch (err) {
    clearInterval(pollTimer);
    pollTimer = null;
    setLoading(queryBtn, false, '开始查询缴费');
    showMessage(err.message, 'error');
  }
}

function renderTable() {
  const className = $('classFilter').value;
  const status = $('statusFilter').value;
  const batchName = $('batchFilter').value;
  const keyword = $('keywordInput').value.trim().toLowerCase();
  const mask = $('maskIdCheck').checked;
  visibleRows = rawRows.filter(r => {
    if (className && r.className !== className) return false;
    if (status && r.payStatus !== status) return false;
    if (batchName && r.batchName !== batchName) return false;
    if (keyword) {
      const text = [r.name, r.remoteName, r.idNumber, r.studentNo, r.className, r.goods, r.batchName, r.payStatus, r.error].join(' ').toLowerCase();
      if (!text.includes(keyword)) return false;
    }
    return true;
  });
  $('tableCount').textContent = `当前 ${visibleRows.length} 条`;
  if (!visibleRows.length) {
    resultBody.innerHTML = '<tr><td colspan="12" class="empty">没有符合条件的数据。</td></tr>';
    return;
  }
  resultBody.innerHTML = visibleRows.map((r, index) => `
    <tr>
      <td>${index + 1}</td>
      <td>${escapeHtml(r.name || '')}</td>
      <td>${escapeHtml(r.gender || '')}</td>
      <td>${escapeHtml(mask ? maskId(r.idNumber || '') : (r.idNumber || ''))}</td>
      <td>${escapeHtml(r.className || '')}</td>
      <td>${escapeHtml(r.studentNo || '')}</td>
      <td title="${escapeHtml(r.goods || '')}">${escapeHtml(shortText(r.goods || '', 18))}</td>
      <td>${escapeHtml(r.batchName || '')}</td>
      <td>${formatMoney(r.amountYuan)}</td>
      <td>${statusTag(r.payStatus || '待查询')}</td>
      <td>${escapeHtml(r.queryTime || '')}</td>
      <td title="${escapeHtml(r.error || '')}">${escapeHtml(shortText(r.error || '', 16))}</td>
    </tr>
  `).join('');
}

function exportExcel(filtered) {
  if (!jobId) return;
  const params = new URLSearchParams({ jobId });
  if (filtered) {
    const className = $('classFilter').value;
    const status = $('statusFilter').value;
    const batchName = $('batchFilter').value;
    const keyword = $('keywordInput').value.trim();
    if (className) params.set('className', className);
    if (status) params.set('status', status);
    if (batchName) params.set('batchName', batchName);
    if (keyword) params.set('keyword', keyword);
  }
  window.location.href = `/api/export?${params.toString()}`;
}

function resetFilters(classes, batches, keepValue = false) {
  fillSelect($('classFilter'), classes, '全部班级', keepValue);
  fillSelect($('batchFilter'), batches, '全部批次', keepValue);
}

function fillSelect(select, values, firstText, keepValue) {
  const old = keepValue ? select.value : '';
  const unique = Array.from(new Set((values || []).filter(Boolean))).sort();
  select.innerHTML = `<option value="">${firstText}</option>` + unique.map(v => `<option value="${escapeAttr(v)}">${escapeHtml(v)}</option>`).join('');
  if (old && unique.includes(old)) select.value = old;
}

function updateStats(stats) {
  $('statTotal').textContent = stats.total || 0;
  $('statPaid').textContent = stats.paid || 0;
  $('statUnpaid').textContent = stats.unpaid || 0;
  $('statFailed').textContent = (stats.failed || 0) + (stats.noRecord || 0);
  $('statAmount').textContent = Number(stats.paidAmount || 0).toFixed(2);
}

function updateProgress(done, total) {
  const percent = total ? Math.round(done * 100 / total) : 0;
  $('progressText').textContent = `查询进度：${done}/${total}`;
  $('progressPercent').textContent = `${percent}%`;
  $('progressBar').style.width = `${percent}%`;
}

function clearProgress() {
  $('progressWrap').classList.add('hidden');
  updateProgress(0, 0);
}

function setLoading(btn, loading, text) {
  btn.disabled = loading;
  btn.textContent = text;
}

function showMessage(text, type) {
  const el = $('message');
  el.textContent = text;
  el.className = `message ${type || 'muted'}`;
}

function maskId(id) {
  if (!id || id.length < 10) return id;
  return id.slice(0, 6) + '********' + id.slice(-4);
}

function formatMoney(value) {
  const n = Number(value || 0);
  if (!n) return '--';
  return n.toFixed(2);
}

function statusTag(status) {
  const cls = status === '已缴费' ? 'paid' : status === '未缴费' ? 'unpaid' : status === '未查询到记录' ? 'norecord' : status === '查询失败' ? 'failed' : 'pending';
  return `<span class="status ${cls}">${escapeHtml(status)}</span>`;
}

function shortText(text, len) {
  if (!text) return '';
  return text.length > len ? text.slice(0, len) + '…' : text;
}

function getUnique(rows, key) {
  return Array.from(new Set((rows || []).map(r => r[key]).filter(Boolean))).sort();
}

function escapeHtml(text) {
  return String(text).replace(/[&<>'"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[c]));
}

function escapeAttr(text) { return escapeHtml(text); }
