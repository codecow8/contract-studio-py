const FIELD_LABELS = {
  contract_code: '合同编号',
  client_name: '经销商 / 乙方名称',
  year: '签订年份',
  month: '签订月份',
  day: '签订日期',
  registry_address: '乙方注册地址',
  legal_representative: '联系人 / 法定代表人',
  legal_representative_phone: '联系电话',
  email: '电子邮箱',
  start_year: '开始年份',
  start_month: '开始月份',
  start_day: '开始日期',
  end_year: '结束年份',
  end_month: '结束月份',
  end_day: '结束日期',
  deposit_amount: '履约保证金',
  '@pins_sign': '甲方授权代表签字（图片）',
  '@dealer_sign': '乙方授权代表签字（图片）',
};

const DEMO_VALUES = {
  contract_code: 'PINS-SCS-2026-0819',
  client_name: '上海康瑞医疗器械有限公司',
  year: '2026',
  month: '12',
  day: '15',
  registry_address: '上海市浦东新区张江高科技园区科苑路 888 号 3 幢 5 层',
  legal_representative: '陈志远',
  legal_representative_phone: '138-1688-9021',
  email: 'chenzy@kangrui-med.com',
  start_year: '2027',
  start_month: '01',
  start_day: '01',
  end_year: '2027',
  end_month: '12',
  end_day: '31',
  deposit_amount: '100,000（壹拾万元）',
};

const QUICK_VARS = [
  ['经销商名称', '${client_name}', 'scalar'],
  ['合同编号', '${contract_code}', 'scalar'],
  ['医院名称(循环)', '${sales_tasks.hospital_name}', 'list'],
  ['Q1任务(循环)', '${sales_tasks.q1}', 'list'],
  ['Q2任务(循环)', '${sales_tasks.q2}', 'list'],
  ['Q3任务(循环)', '${sales_tasks.q3}', 'list'],
  ['Q4任务(循环)', '${sales_tasks.q4}', 'list'],
  ['行内年度公式', '${=sales_tasks.q1 + sales_tasks.q2 + sales_tasks.q3 + sales_tasks.q4}', 'formula'],
  ['年度总计公式', '${=SUM(sales_tasks.q1 + sales_tasks.q2 + sales_tasks.q3 + sales_tasks.q4)}', 'formula'],
  ['医院数公式', '${=COUNT(sales_tasks)}', 'formula'],
];

const DEFAULT_LIST_DATA = {
  sales_tasks: [
    { hospital_name: '首都医科大学附属北京天坛医院', q1: 5, q2: 8, q3: 10, q4: 12, annual: 35 },
    { hospital_name: '上海交通大学医学院附属瑞金医院', q1: 4, q2: 6, q3: 8, q4: 10, annual: 28 },
    { hospital_name: '四川大学华西医院', q1: 3, q2: 5, q3: 6, q4: 8, annual: 22 },
  ],
  items: [
    { code: 'G122R', name: '植入式脊髓神经刺激器（双通道可充电）', spec: '16触点/可充电', unit: '台', price: 88000, qty: 5, amount: 440000 },
    { code: 'L316', name: '脊髓刺激外科电极', spec: '16触点片状', unit: '根', price: 16500, qty: 10, amount: 165000 },
    { code: 'E202', name: '植入式延伸导线', spec: '50cm', unit: '根', price: 6800, qty: 10, amount: 68000 },
  ],
};

const LIST_FIELD_LABELS = {
  hospital_name: '医院名称',
  q1: '第一季度',
  q2: '第二季度',
  q3: '第三季度',
  q4: '第四季度',
  annual: '年度任务',
  code: '产品编码',
  name: '产品名称',
  spec: '规格型号',
  unit: '单位',
  price: '单价',
  qty: '数量',
  amount: '小计',
};

const state = {
  onlyofficeUrl: 'http://localhost:8088',
  onlyofficeReady: false,
  ooScriptLoaded: false,
  ooEditor: null,
  template: null,
  lastResult: null,
  activeView: 'edit', // 'edit' | 'result'
  formValues: {},
  listData: JSON.parse(JSON.stringify(DEFAULT_LIST_DATA)),
  signingVarKey: null,
};

const els = {
  ooStatusPill: document.getElementById('ooStatusPill'),
  calibrateGridCheckbox: document.getElementById('calibrateGridCheckbox'),
  fileInput: document.getElementById('fileInput'),
  btnLoadContract: document.getElementById('btnLoadContract'),
  btnLoadAnnex3: document.getElementById('btnLoadAnnex3'),
  btnLoadExcel: document.getElementById('btnLoadExcel'),
  btnQuickContract: document.getElementById('btnQuickContract'),
  btnQuickExcel: document.getElementById('btnQuickExcel'),
  dropzone: document.getElementById('dropzone'),
  ooHost: document.getElementById('ooHost'),
  fileTypeTag: document.getElementById('fileTypeTag'),
  currentFileName: document.getElementById('currentFileName'),
  tabTemplateEdit: document.getElementById('tabTemplateEdit'),
  tabResultView: document.getElementById('tabResultView'),
  btnRefreshVars: document.getElementById('btnRefreshVars'),
  btnDownloadCurrent: document.getElementById('btnDownloadCurrent'),
  btnExportPdf: document.getElementById('btnExportPdf'),
  quickVars: document.getElementById('quickVars'),
  varCountBadge: document.getElementById('varCountBadge'),
  dynamicFormContainer: document.getElementById('dynamicFormContainer'),
  excelItemsSection: document.getElementById('excelItemsSection'),
  excelItemsList: document.getElementById('excelItemsList'),
  btnAddItemRow: document.getElementById('btnAddItemRow'),
  btnFillDemoData: document.getElementById('btnFillDemoData'),
  absorbEmptyRowsCheckbox: document.getElementById('absorbEmptyRowsCheckbox'),
  repeatTableHeaderCheckbox: document.getElementById('repeatTableHeaderCheckbox'),
  keepFooterTogetherCheckbox: document.getElementById('keepFooterTogetherCheckbox'),
  keepUnmatchedCheckbox: document.getElementById('keepUnmatchedCheckbox'),
  btnGenerate: document.getElementById('btnGenerate'),
  signModal: document.getElementById('signModal'),
  signModalTitle: document.getElementById('signModalTitle'),
  signCanvas: document.getElementById('signCanvas'),
  btnCloseSignModal: document.getElementById('btnCloseSignModal'),
  btnClearSign: document.getElementById('btnClearSign'),
  btnStampSign: document.getElementById('btnStampSign'),
  btnConfirmSign: document.getElementById('btnConfirmSign'),
  toast: document.getElementById('toast'),
};

function showToast(msg) {
  els.toast.textContent = msg;
  els.toast.classList.remove('hidden');
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => els.toast.classList.add('hidden'), 2800);
}

function renderQuickVars() {
  els.quickVars.innerHTML = QUICK_VARS.map(
    ([label, tok]) => `<button type="button" class="quick-chip" data-token="${tok}" title="点击复制 ${tok}">${label}</button>`
  ).join('');
  els.quickVars.querySelectorAll('.quick-chip').forEach((btn) => {
    btn.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(btn.dataset.token);
        showToast(`已复制 ${btn.dataset.token}，可在文档中直接粘贴`);
      } catch {
        showToast(`变量占位符：${btn.dataset.token}`);
      }
    });
  });
}

async function ensureOnlyOfficeScript() {
  if (state.ooScriptLoaded && window.DocsAPI) return true;
  return new Promise((resolve) => {
    const script = document.createElement('script');
    script.src = `${state.onlyofficeUrl}/web-apps/apps/api/documents/api.js`;
    script.onload = () => {
      state.ooScriptLoaded = true;
      resolve(true);
    };
    script.onerror = () => resolve(false);
    document.head.appendChild(script);
  });
}

async function pollHealth() {
  try {
    const res = await fetch('/api/health');
    const data = await res.json();
    state.onlyofficeUrl = data.onlyofficeUrl;
    state.onlyofficeReady = data.onlyofficeReady;
    if (data.onlyofficeReady) {
      els.ooStatusPill.textContent = '🟢 ONLYOFFICE 已就绪';
      els.ooStatusPill.classList.add('ready');
      await ensureOnlyOfficeScript();
    } else {
      els.ooStatusPill.textContent = '⏳ ONLYOFFICE 启动中...';
      els.ooStatusPill.classList.remove('ready');
      setTimeout(pollHealth, 3000);
    }
  } catch {
    setTimeout(pollHealth, 3000);
  }
}

async function mountOnlyOffice(config) {
  if (!state.onlyofficeReady) {
    showToast('ONLYOFFICE 引擎仍在启动，请稍候几秒...');
    return;
  }
  const ok = await ensureOnlyOfficeScript();
  if (!ok || !window.DocsAPI) {
    showToast('无法加载 ONLYOFFICE API 脚本，请检查 8088 端口');
    return;
  }

  if (state.ooEditor) {
    try {
      state.ooEditor.destroyEditor();
    } catch {}
    state.ooEditor = null;
  }

  els.dropzone.classList.add('hidden');
  els.ooHost.classList.remove('hidden');
  els.ooHost.innerHTML = '<div id="onlyofficeEditor"></div>';

  state.ooEditor = new window.DocsAPI.DocEditor('onlyofficeEditor', config);
}

async function uploadFile(file) {
  const fd = new FormData();
  fd.append('file', file);
  const calibrate = els.calibrateGridCheckbox.checked ? 'true' : 'false';
  showToast('正在上传并解析变量...');
  const res = await fetch(`/api/templates/upload?calibrate_grid=${calibrate}`, { method: 'POST', body: fd });
  const data = await res.json();
  if (!res.ok) {
    showToast(data.detail || '上传失败');
    return;
  }
  await onTemplateLoaded(data);
}

async function loadSample(name) {
  showToast('正在加载示例模板...');
  const res = await fetch('/api/templates/load-sample', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ name }),
  });
  const data = await res.json();
  if (!res.ok) {
    showToast(data.detail || '加载失败');
    return;
  }
  await onTemplateLoaded(data);
}

async function onTemplateLoaded(tpl) {
  state.template = tpl;
  state.lastResult = null;
  state.activeView = 'edit';
  els.tabResultView.disabled = true;
  els.tabTemplateEdit.classList.add('active');
  els.tabResultView.classList.remove('active');

  els.fileTypeTag.textContent = tpl.type.toUpperCase();
  els.fileTypeTag.className = `file-type-tag ${tpl.type}`;
  els.currentFileName.textContent = tpl.name;
  els.btnRefreshVars.disabled = false;
  els.btnGenerate.disabled = false;
  els.btnDownloadCurrent.href = `/api/templates/${tpl.id}/file?download=1`;
  els.btnDownloadCurrent.textContent = '下载当前模板';
  els.btnDownloadCurrent.classList.remove('hidden');
  els.btnExportPdf.href = `/api/templates/${tpl.id}/pdf`;
  els.btnExportPdf.textContent = '📄 下载为 PDF';
  els.btnExportPdf.classList.remove('hidden');

  tpl.variables.forEach((v) => {
    if (state.formValues[v.key] === undefined && DEMO_VALUES[v.key]) {
      state.formValues[v.key] = DEMO_VALUES[v.key];
    }
  });

  renderDynamicForm();
  renderExcelItemsEditor();
  await openTemplateInOnlyOffice();
  const calTip = tpl.calibration?.calibrated
    ? `，已自动校准 ${tpl.calibration.replacedCount} 处网格行距`
    : '';
  showToast(`已加载：${tpl.name}（识别到 ${tpl.variables.length} 个变量${calTip}）`);
}

async function openTemplateInOnlyOffice() {
  if (!state.template) return;
  const res = await fetch(`/api/templates/${state.template.id}/onlyoffice-config`);
  const payload = await res.json();
  await mountOnlyOffice(payload.config);
}

async function refreshTemplateVars() {
  if (!state.template) return;
  showToast('正在从 ONLYOFFICE 同步最新内容...');
  const res = await fetch(`/api/templates/${state.template.id}?sync=1`);
  const tpl = await res.json();
  state.template = tpl;
  tpl.variables.forEach((v) => {
    if (v.type !== 'formula' && v.type !== 'list_item' && state.formValues[v.key] === undefined && DEMO_VALUES[v.key]) {
      state.formValues[v.key] = DEMO_VALUES[v.key];
    }
  });
  renderDynamicForm();
  renderExcelItemsEditor();
  showToast(`已同步最新变量：共 ${tpl.variables.length} 个`);
}

function renderDynamicForm() {
  const allVars = state.template?.variables || [];
  els.varCountBadge.textContent = `${allVars.length} 个已识别`;
  const vars = allVars.filter((v) => v.type !== 'list_item');

  if (vars.length === 0) {
    els.dynamicFormContainer.innerHTML = '<div class="empty-hint">未检测到单值变量，可在编辑器中插入 ${var} 后点击「同步最新变量」</div>';
    return;
  }

  els.dynamicFormContainer.innerHTML = '';
  vars.forEach((v) => {
    const group = document.createElement('div');
    group.className = 'field-group';
    const labelText = v.type === 'formula' ? '自动公式（无需填写）' : (FIELD_LABELS[v.key] || v.key);

    const label = document.createElement('label');
    label.className = 'field-label';
    label.innerHTML = `<span>${labelText}</span><span class="field-token">${v.token}</span>`;
    group.appendChild(label);

    if (v.type === 'formula') {
      const box = document.createElement('div');
      box.style.cssText = 'font-size:11.5px;color:#6b21a8;background:#faf5ff;border:1px solid #e9d5ff;padding:6px 8px;border-radius:6px;';
      box.textContent = '⚡ 生成文档时由公式引擎自动计算';
      group.appendChild(box);
    } else if (v.type === 'image') {
      const box = document.createElement('div');
      box.className = 'sign-preview-box';
      const val = state.formValues[v.key];
      box.innerHTML = val
        ? `<img src="${val}" alt="签名" /><button type="button" class="btn btn-xs btn-ghost">重签</button>`
        : `<span style="font-size:12px;color:#94a3b8;">未签字</span><button type="button" class="btn btn-xs btn-primary">去签字</button>`;
      box.querySelector('button').addEventListener('click', () => openSignModal(v.key, labelText));
      group.appendChild(box);
    } else {
      const input = document.createElement('input');
      input.type = 'text';
      input.className = 'field-input';
      input.value = state.formValues[v.key] || '';
      input.placeholder = `输入 ${labelText}`;
      input.addEventListener('input', () => {
        state.formValues[v.key] = input.value;
      });
      group.appendChild(input);
    }
    els.dynamicFormContainer.appendChild(group);
  });
}

function renderExcelItemsEditor() {
  const listKeys = state.template?.listKeys || [];
  const listFields = state.template?.listFields || {};
  els.excelItemsSection.classList.toggle('hidden', listKeys.length === 0);
  if (listKeys.length === 0) return;

  els.excelItemsList.innerHTML = '';
  listKeys.forEach((listName) => {
    const fields = listFields[listName] || [];
    if (!state.listData[listName]) {
      const blank = {};
      fields.forEach((f) => { blank[f] = ''; });
      state.listData[listName] = [blank];
    }
    const rows = state.listData[listName];

    const header = document.createElement('div');
    header.className = 'section-label-row';
    header.style.marginTop = '8px';
    header.innerHTML = `<span class="section-label">📂 子表循环数据：${listName}（${rows.length} 条）</span><button type="button" class="btn btn-xs btn-ghost">+ 新增一行</button>`;
    header.querySelector('button').addEventListener('click', () => {
      const blank = {};
      fields.forEach((f) => { blank[f] = ''; });
      state.listData[listName].push(blank);
      renderExcelItemsEditor();
    });
    els.excelItemsList.appendChild(header);

    rows.forEach((item, idx) => {
      const card = document.createElement('div');
      card.className = 'item-card';
      card.innerHTML = `
        <div class="item-card-head">
          <span>第 ${idx + 1} 行</span>
          <button type="button" class="btn btn-xs btn-ghost" data-del="${idx}">删除</button>
        </div>
        <div class="item-grid">
          ${fields
            .map(
              (f) => `<input data-k="${f}" placeholder="${LIST_FIELD_LABELS[f] || f}" value="${item[f] ?? ''}" />`
            )
            .join('')}
        </div>
      `;
      card.querySelectorAll('input').forEach((inp) => {
        inp.addEventListener('input', () => {
          const k = inp.dataset.k;
          const numVal = Number(inp.value);
          item[k] = inp.value !== '' && !Number.isNaN(numVal) ? numVal : inp.value;
          if (listName === 'items') {
            item.amount = (Number(item.price) || 0) * (Number(item.qty) || 0);
          }
        });
      });
      card.querySelector('[data-del]').addEventListener('click', () => {
        rows.splice(idx, 1);
        renderExcelItemsEditor();
      });
      els.excelItemsList.appendChild(card);
    });
  });
}

function generateMockSignaturePng(name) {
  const c = document.createElement('canvas');
  c.width = 300;
  c.height = 110;
  const ctx = c.getContext('2d');
  ctx.clearRect(0, 0, c.width, c.height);
  ctx.font = 'italic 54px "Kaiti SC", "STKaiti", "KaiTi", serif';
  ctx.fillStyle = '#0f172a';
  ctx.translate(28, 76);
  ctx.rotate(-0.06);
  ctx.fillText(name, 0, 0);
  ctx.beginPath();
  ctx.moveTo(0, 12);
  ctx.quadraticCurveTo(95, 2, 185, 16);
  ctx.strokeStyle = '#1e293b';
  ctx.lineWidth = 2.5;
  ctx.stroke();
  return c.toDataURL('image/png');
}

function fillDemoData() {
  if (!state.template) return;
  state.template.variables.forEach((v) => {
    if (v.type === 'image') {
      state.formValues[v.key] = generateMockSignaturePng(v.key.includes('pins') ? '孙程锦' : '陈志远');
    } else if (DEMO_VALUES[v.key]) {
      state.formValues[v.key] = DEMO_VALUES[v.key];
    } else if (!state.formValues[v.key]) {
      state.formValues[v.key] = `示例_${v.key}`;
    }
  });
  renderDynamicForm();
  showToast('已填充测试数据与模拟签字');
}

async function generateDocument() {
  if (!state.template) return;
  els.btnGenerate.disabled = true;
  els.btnGenerate.textContent = '正在同步编辑内容并动态生成...';

  // 先自动同步 ONLYOFFICE 最新编辑的变量，避免用户忘记点保存/同步
  try {
    const syncRes = await fetch(`/api/templates/${state.template.id}?sync=1`);
    if (syncRes.ok) {
      const syncedTpl = await syncRes.json();
      state.template = syncedTpl;
      syncedTpl.variables.forEach((v) => {
        if (v.type !== 'formula' && v.type !== 'list_item' && !state.formValues[v.key] && DEMO_VALUES[v.key]) {
          state.formValues[v.key] = DEMO_VALUES[v.key];
        }
      });
      renderDynamicForm();
      renderExcelItemsEditor();
    }
  } catch {}

  const payloadData = { ...state.formValues };
  (state.template.listKeys || []).forEach((ln) => {
    if (Array.isArray(state.listData[ln])) {
      payloadData[ln] = state.listData[ln];
    }
  });

  try {
    const res = await fetch(`/api/templates/${state.template.id}/render`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        data: payloadData,
        keepUnmatched: els.keepUnmatchedCheckbox.checked,
        absorbEmptyRows: els.absorbEmptyRowsCheckbox.checked,
        repeatTableHeader: els.repeatTableHeaderCheckbox.checked,
        keepFooterTogether: els.keepFooterTogetherCheckbox.checked,
      }),
    });
    const result = await res.json();
    if (!res.ok) {
      showToast(result.detail || '生成失败');
      return;
    }

    state.lastResult = result;
    state.activeView = 'result';
    els.tabResultView.disabled = false;
    els.tabTemplateEdit.classList.remove('active');
    els.tabResultView.classList.add('active');
    els.btnDownloadCurrent.href = result.downloadUrl;
    els.btnDownloadCurrent.textContent = '⬇ 下载成品文件';
    els.btnDownloadCurrent.classList.remove('hidden');
    els.btnExportPdf.href = result.pdfUrl;
    els.btnExportPdf.textContent = '📄 下载成品 PDF';
    els.btnExportPdf.classList.remove('hidden');

    await mountOnlyOffice(result.onlyofficeConfig);
    showToast(`生成成功：${result.name}（正在 ONLYOFFICE 高保真预览）`);
  } finally {
    els.btnGenerate.disabled = false;
    els.btnGenerate.textContent = '⚡ 动态生成文档并高保真预览';
  }
}

// 签字画板
let isDrawing = false;
const signCtx = els.signCanvas.getContext('2d');
signCtx.lineWidth = 3;
signCtx.lineCap = 'round';
signCtx.strokeStyle = '#0f172a';

function openSignModal(varKey, labelText) {
  state.signingVarKey = varKey;
  els.signModalTitle.textContent = `签字画板 - ${labelText}`;
  signCtx.clearRect(0, 0, els.signCanvas.width, els.signCanvas.height);
  els.signModal.classList.remove('hidden');
}

els.signCanvas.addEventListener('pointerdown', (e) => {
  isDrawing = true;
  const r = els.signCanvas.getBoundingClientRect();
  signCtx.beginPath();
  signCtx.moveTo((e.clientX - r.left) * (els.signCanvas.width / r.width), (e.clientY - r.top) * (els.signCanvas.height / r.height));
});
els.signCanvas.addEventListener('pointermove', (e) => {
  if (!isDrawing) return;
  const r = els.signCanvas.getBoundingClientRect();
  signCtx.lineTo((e.clientX - r.left) * (els.signCanvas.width / r.width), (e.clientY - r.top) * (els.signCanvas.height / r.height));
  signCtx.stroke();
});
window.addEventListener('pointerup', () => { isDrawing = false; });

els.btnClearSign.addEventListener('click', () => signCtx.clearRect(0, 0, els.signCanvas.width, els.signCanvas.height));
els.btnStampSign.addEventListener('click', () => {
  const name = state.signingVarKey?.includes('pins') ? '孙程锦' : (state.formValues.legal_representative || '陈志远');
  signCtx.clearRect(0, 0, els.signCanvas.width, els.signCanvas.height);
  signCtx.save();
  signCtx.font = 'italic 62px "Kaiti SC", "STKaiti", "KaiTi", serif';
  signCtx.fillStyle = '#0f172a';
  signCtx.translate(80, 105);
  signCtx.rotate(-0.05);
  signCtx.fillText(name, 0, 0);
  signCtx.restore();
});
els.btnConfirmSign.addEventListener('click', () => {
  if (state.signingVarKey) {
    state.formValues[state.signingVarKey] = els.signCanvas.toDataURL('image/png');
    renderDynamicForm();
  }
  els.signModal.classList.add('hidden');
});
els.btnCloseSignModal.addEventListener('click', () => els.signModal.classList.add('hidden'));

// 事件绑定
els.fileInput.addEventListener('change', (e) => {
  if (e.target.files[0]) uploadFile(e.target.files[0]);
  e.target.value = '';
});
els.btnLoadContract.addEventListener('click', () => loadSample('脊髓电刺激产品经销合同-模板.docx'));
els.btnLoadAnnex3.addEventListener('click', () => loadSample('附件三-销售任务表-循环公式示例.docx'));
els.btnQuickContract.addEventListener('click', () => loadSample('脊髓电刺激产品经销合同-模板.docx'));
els.btnLoadExcel.addEventListener('click', () => loadSample('附件二-经销产品及供应价格表-模板.xlsx'));
els.btnQuickExcel.addEventListener('click', () => loadSample('附件二-经销产品及供应价格表-模板.xlsx'));
els.btnRefreshVars.addEventListener('click', refreshTemplateVars);
els.btnFillDemoData.addEventListener('click', fillDemoData);
els.btnGenerate.addEventListener('click', generateDocument);

els.tabTemplateEdit.addEventListener('click', async () => {
  if (!state.template || state.activeView === 'edit') return;
  state.activeView = 'edit';
  els.tabTemplateEdit.classList.add('active');
  els.tabResultView.classList.remove('active');
  els.btnDownloadCurrent.href = `/api/templates/${state.template.id}/file?download=1`;
  els.btnDownloadCurrent.textContent = '下载当前模板';
  els.btnExportPdf.href = `/api/templates/${state.template.id}/pdf`;
  els.btnExportPdf.textContent = '📄 下载为 PDF';
  await openTemplateInOnlyOffice();
});

els.tabResultView.addEventListener('click', async () => {
  if (!state.lastResult || state.activeView === 'result') return;
  state.activeView = 'result';
  els.tabTemplateEdit.classList.remove('active');
  els.tabResultView.classList.add('active');
  els.btnDownloadCurrent.href = state.lastResult.downloadUrl;
  els.btnDownloadCurrent.textContent = '⬇ 下载成品文件';
  els.btnExportPdf.href = state.lastResult.pdfUrl;
  els.btnExportPdf.textContent = '📄 下载成品 PDF';
  await mountOnlyOffice(state.lastResult.onlyofficeConfig);
});

['dragenter', 'dragover'].forEach((ev) => {
  document.body.addEventListener(ev, (e) => {
    e.preventDefault();
    els.dropzone.classList.add('dragover');
  });
});
['dragleave', 'drop'].forEach((ev) => {
  document.body.addEventListener(ev, (e) => {
    e.preventDefault();
    els.dropzone.classList.remove('dragover');
  });
});
document.body.addEventListener('drop', (e) => {
  const file = e.dataTransfer?.files?.[0];
  if (file) uploadFile(file);
});

renderQuickVars();
pollHealth();
