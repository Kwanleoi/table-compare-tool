/**
 * 表格对照工具 v3
 * 
 * 功能：
 *   1. 上传多个 Excel（多 Sheet 自动分表）
 *   2. 设置关联链路（A→B→C），每个关联表可指定来源表、键列、参与匹配的来源列
 *   3. 输入 ID 范围查询，自动扫描匹配，支持多值拆分
 *   4. 结果可视化展示（多色分区、空列过滤、标红未匹配、行列折叠/隐藏）
 *   5. 导出 Excel（分组表头、自适应列宽、长数字文本化）
 *   6. IndexedDB 持久缓存
 */

// =====================================================
// 全局状态
// =====================================================
const AppState = {
    tables: [],           // [{name, headers, data, sheetName}]
    lookupConfigs: [],    // [{tableIdx, keyCol, sourceIdx, sourceCols}]
    primaryTableIdx: 0,
    currentStep: 1,
    lastResults: null,
    lastPrimaryTable: null,
    lastLookupMaps: null
};

// =====================================================
// DOM 引用
// =====================================================
const $ = (id) => document.getElementById(id);
const $uploadArea     = $('upload-area');
const $fileInput      = $('file-input');
const $uploadedFiles  = $('uploaded-files');
const $btnNextStep1   = $('btn-next-step1');
const $btnNextStep2   = $('btn-next-step2');
const $btnBackStep2   = $('btn-back-step2');
const $btnBackStep3   = $('btn-back-step3');
const $btnQuery       = $('btn-query');
const $btnExport      = $('btn-export');
const $relationConfig = $('relation-config');
const $primarySelect  = $('primary-table-select');
const $filterColSelect = $('filter-col-select');
const $queryIds       = $('query-ids');
const $resultSection  = $('result-section');

// =====================================================
// 步骤导航
// =====================================================
function goToStep(step) {
    AppState.currentStep = step;

    document.querySelectorAll('.steps-indicator .step').forEach(el => {
        const s = +el.dataset.step;
        el.classList.toggle('active',    s === step);
        el.classList.toggle('completed', s < step);
    });

    document.querySelectorAll('.step-panel').forEach(el => el.classList.add('hidden'));
    $(`step${step}-panel`).classList.remove('hidden');

    if (step === 2) buildRelationConfig();
    if (step === 3) buildQueryUI();
}

// =====================================================
// 步骤 1 — 文件上传
// =====================================================
$uploadArea.addEventListener('click', () => $fileInput.click());
$uploadArea.addEventListener('dragover', e => { e.preventDefault(); $uploadArea.classList.add('drag-over'); });
$uploadArea.addEventListener('dragleave', () => $uploadArea.classList.remove('drag-over'));
$uploadArea.addEventListener('drop', e => { e.preventDefault(); $uploadArea.classList.remove('drag-over'); handleFiles(e.dataTransfer.files); });
$fileInput.addEventListener('change', e => { handleFiles(e.target.files); $fileInput.value = ''; });

function handleFiles(fileList) {
    Array.from(fileList).forEach(file => {
        if (!/\.xlsx?$/i.test(file.name)) { alert(`"${file.name}" 不是 Excel 格式`); return; }
        parseExcelFile(file);
    });
}

function parseExcelFile(file) {
    const reader = new FileReader();
    reader.onload = e => {
        try {
            const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
            wb.SheetNames.forEach(sheetName => {
                const json = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });
                if (!json.length) return;
                const name = wb.SheetNames.length > 1 ? `${file.name} - ${sheetName}` : file.name;
                const idx = AppState.tables.findIndex(t => t.name === name);
                const entry = { name, headers: Object.keys(json[0]), data: json, sheetName };
                idx >= 0 ? (AppState.tables[idx] = entry) : AppState.tables.push(entry);
            });
            renderUploadedFiles();
            updateStep1Button();
            autosave();
        } catch (err) { alert(`解析 "${file.name}" 失败: ${err.message}`); }
    };
    reader.readAsArrayBuffer(file);
}

function renderUploadedFiles() {
    $uploadedFiles.innerHTML = AppState.tables.map((t, i) => `
        <div class="file-item">
            <div class="file-item-left">
                <span class="file-item-icon">📊</span>
                <div>
                    <div class="file-item-name">${t.name}</div>
                    <div class="file-item-meta">${t.headers.length} 列 × ${t.data.length} 行</div>
                </div>
            </div>
            <button class="file-item-remove" onclick="removeTable(${i})" title="移除">✕</button>
        </div>`).join('');
}

function removeTable(idx) {
    AppState.tables.splice(idx, 1);
    renderUploadedFiles();
    updateStep1Button();
    autosave();
}

function updateStep1Button() { $btnNextStep1.disabled = AppState.tables.length < 2; }

$btnNextStep1.addEventListener('click', () => goToStep(2));

// =====================================================
// 步骤 2 — 关联设置
// =====================================================
function buildRelationConfig() {
    const tables = AppState.tables;
    if (tables.length < 2) return;

    $relationConfig.innerHTML = `
    <div class="config-section">
        <h3 class="config-title">1. 选择主表（包含对照范围的表）</h3>
        <select id="config-primary-table" class="config-select">
            ${tables.map((t, i) => `<option value="${i}" ${i === (AppState.primaryTableIdx || 0) ? 'selected' : ''}>${t.name}</option>`).join('')}
        </select>
    </div>
    <div class="config-section">
        <h3 class="config-title">2. 设置关联链路</h3>
        <p class="config-desc">对于每个关联表，指定数据来源（可以是主表或其他关联表）和被查找的键列。<br>
        例如：A(主表) → B → C，则 B 的来源选主表，C 的来源选 B。</p>
        <div id="lookup-configs-container"></div>
    </div>`;

    $('config-primary-table').addEventListener('change', renderLookupConfigs);
    renderLookupConfigs();
}

function renderLookupConfigs() {
    const tables = AppState.tables;
    const primaryIdx = +$('config-primary-table').value;
    const container = $('lookup-configs-container');
    const cachedConfigs = AppState.lookupConfigs || [];
    let html = '';

    tables.forEach((table, idx) => {
        if (idx === primaryIdx) return;

        // 查找缓存中的配置
        const cached = cachedConfigs.find(c => c.tableIdx === idx);

        const guessKey = cached?.keyCol 
            || table.headers.find(h => /^(id|ID|编号|编码|序号)$/i.test(h))
            || table.headers.find(h => /id|编号|编码/i.test(h))
            || table.headers[0];

        const cachedSource = cached?.sourceIdx ?? primaryIdx;

        const sourceOpts = tables.map((t, i) => {
            if (i === idx) return '';
            const lbl = i === primaryIdx ? `${t.name} (主表)` : t.name;
            return `<option value="${i}" ${i === cachedSource ? 'selected' : ''}>${lbl}</option>`;
        }).join('');

        // 来源表用缓存的来源（如果有）
        const srcTable = tables[cachedSource] || tables[primaryIdx];
        const cachedCols = cached?.sourceCols || null; // null 表示全选

        html += `
        <div class="lookup-item" data-table-idx="${idx}">
            <div class="lookup-item-header">
                <span class="lookup-table-name">📊 ${table.name}</span>
                <button class="btn-remove-relation" onclick="removeLookupTable(${idx})" title="移除此表">✕ 移除</button>
            </div>
            <div class="lookup-item-body">
                <div class="lookup-field">
                    <label>数据来源：</label>
                    <select class="lookup-source-select" onchange="onSourceSelectChange(this)">
                        ${sourceOpts}
                    </select>
                </div>
                <span class="lookup-arrow">→</span>
                <div class="lookup-field">
                    <label>匹配此表的键列：</label>
                    <select class="lookup-key-select">
                        ${table.headers.map(h => `<option value="${h}" ${h === guessKey ? 'selected' : ''}>${h}</option>`).join('')}
                    </select>
                </div>
            </div>
            <div class="lookup-source-cols">
                <label class="source-cols-label">来源表中参与匹配的列（仅勾选的列的值会去查找）：</label>
                <div class="source-cols-grid" data-for-table="${idx}">
                    ${buildSourceColCheckboxes(srcTable.headers, idx, cachedCols)}
                </div>
            </div>
        </div>`;
    });

    container.innerHTML = html || '<p style="color:#999;padding:16px;">没有可用的关联表</p>';
}

function buildSourceColCheckboxes(headers, tableIdx, checkedCols) {
    // checkedCols: null/undefined 表示全选，数组表示只勾选这些
    const allChecked = !checkedCols || checkedCols.length === headers.length;
    return `<label class="source-col-item select-all">
                <input type="checkbox" class="source-col-all" ${allChecked ? 'checked' : ''} onchange="toggleSourceCols(this)">
                <span>全选</span>
            </label>` +
        headers.map(h => {
            const checked = !checkedCols || checkedCols.includes(h);
            return `<label class="source-col-item">
                <input type="checkbox" class="source-col-cb" value="${h}" ${checked ? 'checked' : ''}>
                <span>${h}</span>
            </label>`;
        }).join('');
}

function onSourceSelectChange(sel) {
    const item = sel.closest('.lookup-item');
    const srcTable = AppState.tables[+sel.value];
    if (!srcTable) return;
    const grid = item.querySelector('.source-cols-grid');
    grid.innerHTML = buildSourceColCheckboxes(srcTable.headers, +item.dataset.tableIdx);
}

function toggleSourceCols(allCb) {
    allCb.closest('.source-cols-grid').querySelectorAll('.source-col-cb').forEach(cb => cb.checked = allCb.checked);
}

function removeLookupTable(idx) {
    const primaryName = AppState.tables[+($('config-primary-table')?.value)]?.name;
    AppState.tables.splice(idx, 1);
    // 索引变了，清空旧配置避免错乱
    AppState.lookupConfigs = [];
    if (AppState.tables.length < 2) {
        alert('至少需要保留 2 个表格');
        goToStep(1); renderUploadedFiles(); updateStep1Button(); return;
    }
    buildRelationConfig();
    if (primaryName) {
        const el = $('config-primary-table');
        const ni = AppState.tables.findIndex(t => t.name === primaryName);
        if (el && ni >= 0) el.value = ni;
    }
    renderLookupConfigs();
}

function collectLookupConfigs() {
    const primaryIdx = +$('config-primary-table').value;
    const configs = [];
    document.querySelectorAll('.lookup-item').forEach(item => {
        const sourceCols = [];
        item.querySelectorAll('.source-col-cb:checked').forEach(cb => sourceCols.push(cb.value));
        configs.push({
            tableIdx:  +item.dataset.tableIdx,
            keyCol:    item.querySelector('.lookup-key-select').value,
            sourceIdx: +item.querySelector('.lookup-source-select').value,
            sourceCols
        });
    });
    return { primaryIdx, configs };
}

$btnBackStep2.addEventListener('click', () => goToStep(1));
$btnNextStep2.addEventListener('click', () => {
    const { primaryIdx, configs } = collectLookupConfigs();
    AppState.primaryTableIdx = primaryIdx;
    AppState.lookupConfigs = configs;
    autosave();
    goToStep(3);
});

// =====================================================
// 步骤 3 — 查询对照
// =====================================================
function buildQueryUI() {
    const pt = AppState.tables[AppState.primaryTableIdx || 0];
    $primarySelect.innerHTML = `<option value="${AppState.primaryTableIdx}">${pt.name}</option>`;

    const sorted = [...pt.headers].sort((a, b) => {
        const score = h => /^(id|ID|编号|序号)$/i.test(h) ? 0 : /id|编号|序号/i.test(h) ? 1 : 2;
        return score(a) - score(b);
    });
    $filterColSelect.innerHTML = sorted.map(h => `<option value="${h}">${h}</option>`).join('');

    // 清空上一次的查询结果
    $resultSection.innerHTML = '';
    $btnExport.style.display = 'none';
    AppState.lastResults = null;
    AppState.lastPrimaryTable = null;
    AppState.lastLookupMaps = null;
}

$btnBackStep3.addEventListener('click', () => goToStep(2));
$btnQuery.addEventListener('click', executeQuery);
$queryIds.addEventListener('keydown', e => { if (e.key === 'Enter') executeQuery(); });

// =====================================================
// 查询执行
// =====================================================
function executeQuery() {
    const primaryIdx = AppState.primaryTableIdx || 0;
    const filterCol  = $filterColSelect.value;
    const idsRaw     = $queryIds.value.trim();
    if (!idsRaw) { alert('请输入要对照的 ID'); return; }

    const ids = parseIdInput(idsRaw);
    if (!ids.length) { alert('请输入有效的 ID'); return; }

    const primaryTable  = AppState.tables[primaryIdx];
    const lookupConfigs = AppState.lookupConfigs || [];

    // 筛选主表行
    const matchedRows = primaryTable.data.filter(r => ids.includes(String(r[filterCol]).trim()));
    if (!matchedRows.length) {
        $resultSection.innerHTML = `<div class="no-result">在主表"${filterCol}"列中未找到匹配（共查询 ${ids.length} 个）</div>`;
        return;
    }

    // 建立关联表索引
    const lookupMaps = lookupConfigs.map(cfg => {
        const table = AppState.tables[cfg.tableIdx];
        const map = new Map();
        table.data.forEach(row => {
            const k = String(row[cfg.keyCol]).trim();
            if (k) { if (!map.has(k)) map.set(k, []); map.get(k).push(row); }
        });
        return { table, keyCol: cfg.keyCol, sourceIdx: cfg.sourceIdx, sourceCols: cfg.sourceCols || [], map, tableIdx: cfg.tableIdx };
    });

    const sorted = topologicalSort(lookupMaps, primaryIdx);
    const results = [];

    matchedRows.forEach(primaryRow => {
        const row = {
            id: String(primaryRow[filterCol]).trim(),
            found: true,
            primaryData: {},
            lookupResults: []
        };
        primaryTable.headers.forEach(h => row.primaryData[h] = primaryRow[h]);

        const matched = {}; // tableIdx -> [rows]
        matched[primaryIdx] = [primaryRow];

        sorted.forEach(({ table, keyCol, sourceIdx, sourceCols, map, tableIdx }) => {
            const srcRows = matched[sourceIdx] || [];
            if (!srcRows.length) { matched[tableIdx] = []; return; }

            const cols = sourceCols.length ? sourceCols : AppState.tables[sourceIdx].headers;
            const found = [];

            srcRows.forEach(sr => cols.forEach(col => {
                const raw = String(sr[col] ?? '').trim();
                if (!raw) return;
                // 单元格常是 (1127500000,112750001,...) 这类结构，
                // 括号/尖括号也当分隔符，否则首尾值会带着 (( 或 )) 匹配不上
                raw.split(/[,，;；、\s()（）\[\]【】{}<>《》]+/).filter(Boolean).forEach(val => {
                    const list = map.get(val);
                    if (!list) return;
                    list.forEach(m => {
                        if (!row.lookupResults.some(lr => lr.targetTable === table.name && lr.sourceValue === val && lr.sourceCol === col)) {
                            row.lookupResults.push({
                                sourceCol: col, sourceValue: val,
                                sourceTable: AppState.tables[sourceIdx].name,
                                targetTable: table.name, targetKeyCol: keyCol,
                                matchedRow: m,
                                chainLevel: sourceIdx === primaryIdx ? 1 : 2
                            });
                            found.push(m);
                        }
                    });
                });
            }));
            matched[tableIdx] = found;
        });

        results.push(row);
    });

    // 未找到的 ID
    const foundSet = new Set(matchedRows.map(r => String(r[filterCol]).trim()));
    ids.forEach(id => { if (!foundSet.has(id)) results.push({ id, found: false }); });

    renderResults(results, primaryTable, sorted);
}

// =====================================================
// 工具函数
// =====================================================
function topologicalSort(maps, primaryIdx) {
    const sorted = [], remaining = [...maps], resolved = new Set([primaryIdx]);
    let safe = remaining.length * 2;
    while (remaining.length && safe-- > 0) {
        for (let i = remaining.length - 1; i >= 0; i--) {
            if (resolved.has(remaining[i].sourceIdx)) {
                resolved.add(remaining[i].tableIdx);
                sorted.push(remaining.splice(i, 1)[0]);
            }
        }
    }
    sorted.push(...remaining);
    return sorted;
}

function parseIdInput(raw) {
    const ids = [];
    raw.split(/[,，]+/).map(s => s.trim()).filter(Boolean).forEach(part => {
        // 范围匹配：必须是两个正整数中间用 ~ 或 - 连接（减号两侧必须是数字）
        const m = part.match(/^(\d+)\s*[~～]\s*(\d+)$/) || part.match(/^(\d+)\s*-\s*(\d+)$/);
        if (m && +m[1] >= 0 && +m[2] >= 0) {
            const [lo, hi] = [Math.min(+m[1], +m[2]), Math.max(+m[1], +m[2])];
            const cap = Math.min(hi, lo + 10000);
            if (hi > cap) alert(`范围 ${part} 太大，已截断为前 10000 个`);
            for (let i = lo; i <= cap; i++) ids.push(String(i));
        } else ids.push(part);
    });
    return [...new Set(ids)];
}

function escapeHtml(s) { const d = document.createElement('div'); d.textContent = s; return d.innerHTML; }

// =====================================================
// 渲染结果
// =====================================================
function renderResults(results, primaryTable, lookupMaps) {
    if (!results.length) { $resultSection.innerHTML = '<div class="no-result">没有查询结果</div>'; return; }

    const found = results.filter(r => r.found);
    if (!found.length) { $resultSection.innerHTML = '<div class="no-result">所有 ID 均未在主表中找到</div>'; return; }

    // 命中列
    const hitCols = new Set();
    found.forEach(r => r.lookupResults.forEach(lr => hitCols.add(lr.sourceCol)));

    // 过滤空列 — 主表
    const pVisible = primaryTable.headers.filter(h => found.some(r => {
        const v = r.primaryData[h]; return v !== '' && v != null;
    }));

    // 过滤空列 — 关联表
    const lColData = {};
    found.forEach(r => r.lookupResults.forEach(lr => {
        if (!lr.matchedRow) return;
        const lm = lookupMaps.find(l => l.table.name === lr.targetTable);
        if (lm) lm.table.headers.forEach(h => { if (lr.matchedRow[h] !== '' && lr.matchedRow[h] != null) lColData[`${lr.targetTable}::${h}`] = true; });
    }));
    const lVisible = {};
    lookupMaps.forEach(({ table }) => { lVisible[table.name] = table.headers.filter(h => lColData[`${table.name}::${h}`]); });
    let totalLV = 0;
    lookupMaps.forEach(({ table }) => totalLV += lVisible[table.name].length);

    // 颜色分配
    const colorMap = {};
    let ci = 0;
    lookupMaps.forEach(({ table }) => { if (lVisible[table.name].length) { colorMap[table.name] = ci % 6; ci++; } });

    // 未匹配行
    const noMatch = new Set(found.filter(r => !r.lookupResults.length).map(r => r.id));

    // ---- 构建 HTML ----
    let html = '';

    // 统计
    const nf = results.filter(r => !r.found);
    html += `<div class="result-stats"><span class="stat-found">匹配到 ${found.length} 行</span>`;
    if (nf.length) html += ` <span class="stat-notfound">（${nf.length} 个 ID 未找到）</span>`;
    if (hitCols.size) html += ` <span class="stat-linked">关联命中列：${[...hitCols].join('、')}</span>`;
    html += '</div>';

    // 工具栏
    html += `<div class="result-table-toolbar">
        <span class="toolbar-tip">💡 Shift+点击两个列头→折叠中间列 | Shift+点击两行ID→折叠中间行 | 右键隐藏单行/列</span>
        <button class="btn btn-small" id="btn-show-all" style="display:none">展开全部</button>
        <span class="hidden-count" id="hidden-count"></span>
    </div>`;

    // 列映射
    const allCols = [{ key: '__id__', cls: 'th-id' }];
    pVisible.forEach(h => allCols.push({ key: `p::${h}`, cls: hitCols.has(h) ? 'th-hit' : 'th-primary-col' }));
    lookupMaps.forEach(({ table }) => lVisible[table.name].forEach(h => allCols.push({ key: `l::${table.name}::${h}`, cls: `th-lookup-col lookup-color-${colorMap[table.name]}` })));

    // 表格
    html += '<div class="result-table-wrapper"><table class="result-table" id="result-table"><thead>';

    // 表头 — 分组行
    html += '<tr class="header-group">';
    html += `<th rowspan="2" class="th-id" data-col-idx="0">筛选ID</th>`;
    html += `<th colspan="${pVisible.length}" class="th-group th-primary">主表：${primaryTable.name}</th>`;
    lookupMaps.forEach(({ table }) => { const v = lVisible[table.name]; if (v.length) html += `<th colspan="${v.length}" class="th-group th-lookup lookup-group-${colorMap[table.name]}">关联表：${table.name}</th>`; });
    html += '</tr>';

    // 表头 — 列名行
    html += '<tr class="header-cols">';
    pVisible.forEach((h, i) => { const hit = hitCols.has(h); html += `<th class="${hit ? 'th-hit' : 'th-primary-col'}" data-col-idx="${i + 1}">${h}${hit ? ' 🔗' : ''}</th>`; });
    let ci2 = 1 + pVisible.length;
    lookupMaps.forEach(({ table }) => lVisible[table.name].forEach(h => { html += `<th class="th-lookup-col lookup-color-${colorMap[table.name]}" data-col-idx="${ci2}">${h}</th>`; ci2++; }));
    html += '</tr></thead><tbody>';

    // 表体
    let ri = 0;
    results.forEach(result => {
        if (!result.found) {
            html += `<tr data-row-idx="${ri}" data-row-id="${result.id}" class="row-notfound"><td class="cell-id" data-col-idx="0">${result.id}</td><td colspan="${pVisible.length + totalLV}" class="cell-notfound">未在主表中找到该 ID</td></tr>`;
            ri++; return;
        }

        const hitsPerTable = {};
        lookupMaps.forEach(({ table }) => hitsPerTable[table.name] = []);
        result.lookupResults.forEach(lr => hitsPerTable[lr.targetTable].push(lr));

        const maxH = Math.max(1, ...Object.values(hitsPerTable).map(a => a.length));
        const bad = noMatch.has(result.id);

        for (let sub = 0; sub < maxH; sub++) {
            html += `<tr data-row-idx="${ri}" data-row-id="${result.id}" class="${bad ? 'row-no-lookup' : ''}">`;

            if (sub === 0) html += `<td class="cell-id ${bad ? 'cell-id-warning' : ''}" data-col-idx="0" ${maxH > 1 ? `rowspan="${maxH}"` : ''}>${result.id}</td>`;

            if (sub === 0) {
                let c = 1;
                pVisible.forEach(h => {
                    const v = result.primaryData[h]; const empty = v === '' || v == null;
                    html += `<td class="${hitCols.has(h) ? 'cell-hit' : ''}" data-col-idx="${c}" ${maxH > 1 ? `rowspan="${maxH}"` : ''}>${empty ? '' : escapeHtml(String(v))}</td>`;
                    c++;
                });
            }

            let c = 1 + pVisible.length;
            lookupMaps.forEach(({ table }) => {
                const vis = lVisible[table.name], hits = hitsPerTable[table.name], hit = hits[sub], co = colorMap[table.name];
                vis.forEach(h => {
                    if (hit?.matchedRow) { const v = hit.matchedRow[h]; const empty = v === '' || v == null; html += `<td class="${empty ? 'cell-empty-warning' : `cell-lookup-${co}`}" data-col-idx="${c}">${empty ? '' : escapeHtml(String(v))}</td>`; }
                    else if (bad) html += `<td class="cell-no-match-warning" data-col-idx="${c}">未匹配</td>`;
                    else html += `<td class="cell-no-match" data-col-idx="${c}"></td>`;
                    c++;
                });
            });

            html += '</tr>'; ri++;
        }
    });

    html += '</tbody></table></div>';

    // 未匹配提示
    const noMatchRows = found.filter(r => !r.lookupResults.length);
    if (noMatchRows.length) {
        html += `<div class="result-warning">⚠️ 以下 ${noMatchRows.length} 行在关联表中没有找到任何匹配（已在表中标红）：${noMatchRows.map(r => `<span class="warning-id">${r.id}</span>`).join('、')}</div>`;
    }

    $resultSection.innerHTML = html;
    $btnExport.style.display = 'inline-block';

    // 挂载右键菜单
    ensureContextMenu();
    initContextMenu();
    initCollapseFeature();
    fixStickyHeaders();

    AppState.lastResults = results;
    AppState.lastPrimaryTable = primaryTable;
    AppState.lastLookupMaps = lookupMaps;
}

// =====================================================
// 表头固定
// =====================================================
function fixStickyHeaders() {
    const t = $('result-table'); if (!t) return;
    const gh = t.querySelector('.header-group')?.offsetHeight || 0;
    t.querySelectorAll('.header-cols th').forEach(th => th.style.top = gh + 'px');
}

// =====================================================
// 列折叠（Shift + 点击两个列头）
// =====================================================
function initCollapseFeature() {
    const table = $('result-table'); if (!table) return;
    let firstCol = null;
    let firstRow = null;

    // 列折叠：Shift+点击列头
    table.querySelectorAll('.header-cols th[data-col-idx]').forEach(th => {
        th.addEventListener('click', e => {
            if (!e.shiftKey) {
                if (firstCol !== null) { table.querySelectorAll('.collapse-select-start').forEach(el => el.classList.remove('collapse-select-start')); hideHint(); firstCol = null; }
                return;
            }
            const idx = +th.dataset.colIdx;
            if (firstCol === null) {
                firstCol = idx; th.classList.add('collapse-select-start');
                showHint('再 Shift+点击另一个列头完成折叠');
            } else {
                table.querySelectorAll('.collapse-select-start').forEach(el => el.classList.remove('collapse-select-start'));
                hideHint();
                const [lo, hi] = [Math.min(firstCol, idx), Math.max(firstCol, idx)];
                if (hi - lo > 1) collapseColumns(lo, hi);
                firstCol = null;
            }
        });
    });

    // 行折叠：Shift+点击 ID 单元格（cell-id）
    table.querySelectorAll('tbody .cell-id').forEach(td => {
        td.addEventListener('click', e => {
            if (!e.shiftKey) {
                if (firstRow !== null) { table.querySelectorAll('.collapse-select-start').forEach(el => el.classList.remove('collapse-select-start')); hideHint(); firstRow = null; }
                return;
            }
            const tr = td.closest('tr');
            const rowIdx = tr ? +tr.dataset.rowIdx : null;
            if (rowIdx === null) return;

            if (firstRow === null) {
                firstRow = rowIdx; td.classList.add('collapse-select-start');
                showHint('再 Shift+点击另一行的 ID 完成行折叠');
            } else {
                table.querySelectorAll('.collapse-select-start').forEach(el => el.classList.remove('collapse-select-start'));
                hideHint();
                const [lo, hi] = [Math.min(firstRow, rowIdx), Math.max(firstRow, rowIdx)];
                if (hi - lo > 1) collapseRows(lo, hi);
                firstRow = null;
            }
        });
    });
}

function collapseRows(from, to) {
    const table = $('result-table'); if (!table) return;
    const hiddenRows = AppState._hiddenRows = AppState._hiddenRows || new Set();

    // 收集 from 和 to 行的 row-id（要保留可见）
    const fromId = table.querySelector(`tbody tr[data-row-idx="${from}"]`)?.dataset.rowId;
    const toId = table.querySelector(`tbody tr[data-row-idx="${to}"]`)?.dataset.rowId;

    // 把中间的行加入隐藏集合
    table.querySelectorAll('tbody tr[data-row-idx]').forEach(tr => {
        const idx = +tr.dataset.rowIdx;
        const id = tr.dataset.rowId;
        if (idx > from && idx < to && id !== fromId && id !== toId) {
            hiddenRows.add(idx);
        }
    });

    applyRowVisibility();
}

function expandRows(from, to) {
    const hiddenRows = AppState._hiddenRows; if (!hiddenRows) return;
    // 恢复 from+1 到 to 范围内的所有行
    for (let i = from + 1; i <= to; i++) hiddenRows.delete(i);
    applyRowVisibility();
}

/**
 * 统一行可见性处理：隐藏行 + 生成提示条
 * 所有行隐藏操作最终都调这个函数
 */
function applyRowVisibility() {
    const table = $('result-table'); if (!table) return;
    const hiddenRows = AppState._hiddenRows || new Set();

    // 移除旧的提示条
    table.querySelectorAll('.row-collapse-hint, .row-ctx-hide-hint').forEach(el => el.remove());

    // 隐藏/显示行
    table.querySelectorAll('tbody tr[data-row-idx]').forEach(tr => {
        tr.style.display = hiddenRows.has(+tr.dataset.rowIdx) ? 'none' : '';
    });

    // 生成提示条：把连续隐藏的行分组，每组一条提示
    if (hiddenRows.size === 0) { updateVisibilityStatus(); return; }

    const sorted = [...hiddenRows].sort((a, b) => a - b);
    const groups = [];
    let gStart = sorted[0], gEnd = sorted[0];
    for (let i = 1; i < sorted.length; i++) {
        // 检查 gEnd 和 sorted[i] 之间是否有可见的不同 ID
        let hasVisibleBetween = false;
        const gEndId = table.querySelector(`tbody tr[data-row-idx="${gEnd}"]`)?.dataset.rowId;
        for (let j = gEnd + 1; j < sorted[i]; j++) {
            const tr = table.querySelector(`tbody tr[data-row-idx="${j}"]`);
            if (tr && !hiddenRows.has(j) && tr.dataset.rowId !== gEndId) {
                hasVisibleBetween = true; break;
            }
        }
        if (!hasVisibleBetween) {
            gEnd = sorted[i];
        } else {
            groups.push([gStart, gEnd]);
            gStart = sorted[i]; gEnd = sorted[i];
        }
    }
    groups.push([gStart, gEnd]);

    const totalColCount = table.querySelectorAll('.header-cols th').length + 1;

    groups.forEach(([gs, ge]) => {
        // 按唯一 ID 计数
        const ids = new Set();
        for (let i = gs; i <= ge; i++) {
            const tr = table.querySelector(`tbody tr[data-row-idx="${i}"]`);
            if (tr) ids.add(tr.dataset.rowId);
        }
        const cnt = ids.size;
        if (cnt === 0) return;

        // 找插入位置：gs 前面最近的可见行
        let insertAfter = null;
        for (let i = gs - 1; i >= 0; i--) {
            const tr = table.querySelector(`tbody tr[data-row-idx="${i}"]`);
            if (tr && tr.style.display !== 'none') {
                // 找该 row-id 的最后一个子行
                const rid = tr.dataset.rowId;
                table.querySelectorAll(`tbody tr[data-row-id="${rid}"]`).forEach(r => insertAfter = r);
                break;
            }
        }
        if (!insertAfter) {
            const first = table.querySelector('tbody tr[data-row-idx]');
            if (first) insertAfter = first;
        }

        if (insertAfter) {
            const hintRow = document.createElement('tr');
            hintRow.className = 'row-collapse-hint';
            hintRow.dataset.rowFrom = gs - 1;
            hintRow.dataset.rowTo = ge + 1;
            hintRow.innerHTML = `<td colspan="${totalColCount}" class="cell-row-collapse-hint" title="点击展开">▶ 已隐藏 ${cnt} 行（点击展开）</td>`;
            hintRow.onclick = () => {
                for (let i = gs; i <= ge; i++) hiddenRows.delete(i);
                applyRowVisibility();
            };
            insertAfter.after(hintRow);
        }
    });

    updateVisibilityStatus();
}

function showHint(msg) {
    let h = $('collapse-hint');
    if (!h) { h = document.createElement('div'); h.id = 'collapse-hint'; h.className = 'collapse-hint'; document.querySelector('.result-table-toolbar')?.after(h); }
    h.textContent = msg; h.style.display = 'block';
}
function hideHint() { const h = $('collapse-hint'); if (h) h.style.display = 'none'; }

function collapseColumns(from, to) {
    const table = $('result-table'); if (!table) return;
    
    // 筛选ID列(0)不参与折叠
    if (from === 0) from = 1;
    
    const cnt = to - from - 1; if (cnt <= 0) return;

    // 先展开范围内已有的折叠，避免状态冲突
    table.querySelectorAll('.header-cols .collapse-placeholder').forEach(ph => {
        const pFrom = +ph.dataset.colFrom, pTo = +ph.dataset.colTo;
        // 如果已有折叠和新折叠范围有重叠，先展开它
        if (pFrom < to && pTo > from) {
            expandColumns(pFrom, pTo);
        }
    });

    for (let i = from + 1; i < to; i++)
        table.querySelectorAll(`[data-col-idx="${i}"]`).forEach(c => c.style.display = 'none');

    const pi = from + 1;
    const ph = table.querySelector(`.header-cols [data-col-idx="${pi}"]`);
    if (ph) {
        ph.style.display = '';
        ph._origHTML = ph.innerHTML; ph._origCls = ph.className;
        ph.className = 'collapse-placeholder';
        ph.innerHTML = `<span class="collapse-tag">${cnt} 列<br><small>点击展开</small></span>`;
        ph.dataset.colFrom = from; ph.dataset.colTo = to;
        ph.title = `点击展开 ${cnt} 列`;
        ph.onclick = () => expandColumns(from, to);
    }
    table.querySelectorAll(`tbody [data-col-idx="${pi}"]`).forEach(td => {
        td.style.display = '';
        if (!td._origHTML) { td._origHTML = td.innerHTML; td._origCls = td.className; }
        td.className = 'collapse-placeholder-cell'; td.innerHTML = '';
    });

    updateVisibilityStatus();
}

function expandColumns(from, to) {
    const table = $('result-table'); if (!table) return;
    const pi = from + 1;

    // 恢复折叠范围内的列
    for (let i = from + 1; i < to; i++)
        table.querySelectorAll(`[data-col-idx="${i}"]`).forEach(c => c.style.display = '');

    // 同时清除右键隐藏集合中紧邻折叠区域右侧的连续列
    if (AppState._hiddenCols) {
        let expandRight = to;
        while (AppState._hiddenCols.has(expandRight)) {
            AppState._hiddenCols.delete(expandRight);
            table.querySelectorAll(`[data-col-idx="${expandRight}"]`).forEach(c => c.style.display = '');
            expandRight++;
        }
        // 紧邻左侧（from 本身如果被右键隐藏）
        if (AppState._hiddenCols.has(from)) {
            AppState._hiddenCols.delete(from);
            table.querySelectorAll(`[data-col-idx="${from}"]`).forEach(c => c.style.display = '');
        }
    }

    // 恢复占位符列表头
    const ph = table.querySelector(`.header-cols [data-col-idx="${pi}"]`);
    if (ph?._origHTML !== undefined) {
        ph.innerHTML = ph._origHTML; ph.className = ph._origCls || '';
        ph.onclick = null; ph.title = '';
        delete ph._origHTML; delete ph._origCls; delete ph.dataset.colFrom; delete ph.dataset.colTo;
    }
    table.querySelectorAll(`tbody [data-col-idx="${pi}"]`).forEach(td => {
        if (td._origHTML !== undefined) { td.innerHTML = td._origHTML; td.className = td._origCls || ''; delete td._origHTML; delete td._origCls; }
    });
    updateVisibilityStatus();
    setTimeout(() => { table.querySelector(`.header-cols [data-col-idx="${from}"]`)?.scrollIntoView({ behavior: 'smooth', block: 'nearest', inline: 'start' }); }, 50);
}

// =====================================================
// 行列可见性统一管理
// =====================================================
function updateVisibilityStatus() {
    const table = $('result-table'); if (!table) return;
    const btn = $('btn-show-all'), cnt = $('hidden-count');

    const collapsed = table.querySelectorAll('.header-cols .collapse-placeholder').length;
    const hiddenColsCount = table.querySelectorAll('thead .header-cols [data-col-idx][style*="display: none"]').length;
    
    // 行按唯一 ID 统计
    const hiddenRowIds = new Set();
    table.querySelectorAll('tbody tr[data-row-idx][style*="display: none"]').forEach(tr => {
        hiddenRowIds.add(tr.dataset.rowId);
    });
    const hiddenRowsCount = hiddenRowIds.size;
    
    const total = collapsed + hiddenColsCount + hiddenRowsCount;

    if (btn) btn.style.display = total > 0 ? '' : 'none';
    if (cnt) cnt.textContent = total > 0 ? `已隐藏/折叠 ${collapsed + hiddenColsCount} 列、${hiddenRowsCount} 行` : '';

    // 更新分组 colspan
    const gRow = table.querySelector('.header-group'), cRow = table.querySelector('.header-cols');
    if (!gRow || !cRow) return;
    const ths = Array.from(cRow.querySelectorAll('th[data-col-idx]'));
    const groups = Array.from(gRow.querySelectorAll('th')).filter(t => !t.classList.contains('th-id'));
    let s = 0;
    groups.forEach(g => {
        const span = +(g.getAttribute('data-original-colspan') || g.colSpan);
        if (!g.getAttribute('data-original-colspan')) g.setAttribute('data-original-colspan', span);
        let vis = 0;
        for (let i = s; i < s + span && i < ths.length; i++) if (ths[i].style.display !== 'none') vis++;
        g.style.display = vis ? '' : 'none';
        if (vis) g.colSpan = vis;
        s += span;
    });

    // 展开全部按钮
    if (btn) btn.onclick = () => {
        // 展开折叠的列
        table.querySelectorAll('.header-cols .collapse-placeholder').forEach(p => expandColumns(+p.dataset.colFrom, +p.dataset.colTo));
        // 展开折叠的行
        if (AppState._hiddenRows) AppState._hiddenRows.clear();
        table.querySelectorAll('.row-collapse-hint').forEach(el => el.remove());
        // 恢复所有隐藏的列和行
        table.querySelectorAll('[data-col-idx]').forEach(c => c.style.display = '');
        table.querySelectorAll('tbody tr[data-row-idx]').forEach(r => r.style.display = '');
        updateVisibilityStatus();
    };
}

// =====================================================
// 右键菜单
// =====================================================
function ensureContextMenu() {
    if ($('ctx-menu')) return;
    const m = document.createElement('div');
    m.id = 'ctx-menu'; m.className = 'ctx-menu'; m.style.display = 'none';
    m.innerHTML = `<div class="ctx-menu-item" data-action="hide-col">隐藏此列</div>
        <div class="ctx-menu-item" data-action="hide-row">隐藏此行</div>
        <div class="ctx-menu-sep"></div>
        <div class="ctx-menu-item" data-action="show-all">显示所有隐藏的行/列</div>`;
    document.body.appendChild(m);
}

function initContextMenu() {
    const table = $('result-table'), menu = $('ctx-menu');
    if (!table || !menu) return;

    // 每次查询后 table 是新 DOM，重新初始化隐藏集合
    const hiddenCols = AppState._hiddenCols = new Set();
    const hiddenRows = AppState._hiddenRows = AppState._hiddenRows || new Set();
    let tCol = null, tRow = null;

    table.addEventListener('contextmenu', e => {
        e.preventDefault(); e.stopPropagation();
        const cell = e.target.closest('th,td'); if (!cell) return;
        const tr = cell.closest('tr');
        tCol = cell.dataset.colIdx != null ? +cell.dataset.colIdx : null;
        tRow = tr?.dataset.rowIdx != null ? +tr.dataset.rowIdx : null;

        menu.querySelector('[data-action="hide-col"]').style.display = tCol != null ? '' : 'none';
        menu.querySelector('[data-action="hide-row"]').style.display = tRow != null ? '' : 'none';
        menu.querySelector('[data-action="show-all"]').style.display = (hiddenCols.size || hiddenRows.size) ? '' : 'none';

        menu.style.display = 'block';
        menu.style.left = e.clientX + 'px'; menu.style.top = e.clientY + 'px';
        const r = menu.getBoundingClientRect();
        if (r.right > innerWidth) menu.style.left = (e.clientX - r.width) + 'px';
        if (r.bottom > innerHeight) menu.style.top = (e.clientY - r.height) + 'px';
    });

    menu.onclick = e => {
        const a = e.target.closest('[data-action]')?.dataset.action;
        if (a === 'hide-col' && tCol != null) { hiddenCols.add(tCol); apply(); }
        else if (a === 'hide-row' && tRow != null) {
            // 找到该行的 row-id，把同一 ID 的所有子行 idx 都加入隐藏集合
            const t = $('result-table');
            const tr = t?.querySelector(`tbody tr[data-row-idx="${tRow}"]`);
            const rowId = tr?.dataset.rowId;
            if (rowId && t) {
                t.querySelectorAll(`tbody tr[data-row-id="${rowId}"]`).forEach(r => hiddenRows.add(+r.dataset.rowIdx));
            } else {
                hiddenRows.add(tRow);
            }
            apply();
        }
        else if (a === 'show-all') {
            hiddenCols.clear(); hiddenRows.clear();
            // 展开所有列折叠
            const t = $('result-table');
            if (t) t.querySelectorAll('.header-cols .collapse-placeholder').forEach(p => expandColumns(+p.dataset.colFrom, +p.dataset.colTo));
            apply(); applyRowVisibility();
        }
        menu.style.display = 'none';
    };

    document.addEventListener('mousedown', e => { if (!menu.contains(e.target)) menu.style.display = 'none'; });

    function apply() {
        const t = $('result-table'); if (!t) return;
        
        // === 列处理 ===
        const collapsedCols = new Set();
        t.querySelectorAll('.header-cols .collapse-placeholder').forEach(ph => {
            const from = +ph.dataset.colFrom, to = +ph.dataset.colTo;
            for (let i = from + 2; i < to; i++) collapsedCols.add(i);
        });
        
        t.querySelectorAll('[data-col-idx]').forEach(c => {
            const idx = +c.dataset.colIdx;
            if (collapsedCols.has(idx)) return;
            // 先还原被右键占位符改过的单元格
            if (c._origHTML !== undefined && !hiddenCols.has(idx)) {
                c.innerHTML = c._origHTML; c.className = c._origCls || '';
                c.onclick = null; c.title = '';
                delete c._origHTML; delete c._origCls;
            }
            c.style.display = hiddenCols.has(idx) ? 'none' : '';
        });

        // 更新列折叠占位符的计数（合并相邻的右键隐藏列）
        const coveredByCollapse = new Set(); // 被折叠占位符覆盖的右键隐藏列
        t.querySelectorAll('.header-cols .collapse-placeholder').forEach(ph => {
            const from = +ph.dataset.colFrom, to = +ph.dataset.colTo;
            let totalHidden = to - from - 1;
            let r = to;
            while (hiddenCols.has(r)) { coveredByCollapse.add(r); totalHidden++; r++; }
            let l = from;
            while (l > 0 && hiddenCols.has(l)) { coveredByCollapse.add(l); totalHidden++; l--; }
            ph.innerHTML = `<span class="collapse-tag">${totalHidden} 列<br><small>点击展开</small></span>`;
            ph.title = `点击展开 ${totalHidden} 列`;
        });

        // 为独立的右键隐藏列组生成可点击占位符
        // 先还原所有被 apply 变成占位符的列头（防止重复）
        t.querySelectorAll('.header-cols .ctx-hide-placeholder').forEach(ph => {
            if (ph._origHTML !== undefined) {
                ph.innerHTML = ph._origHTML; ph.className = ph._origCls || '';
                ph.onclick = null; ph.title = '';
                delete ph._origHTML; delete ph._origCls;
            }
        });

        if (hiddenCols.size > 0) {
            // 找出独立的右键隐藏列（不被折叠覆盖的）
            const independentHidden = [...hiddenCols].filter(c => !coveredByCollapse.has(c)).sort((a, b) => a - b);
            
            // 分组连续的
            if (independentHidden.length > 0) {
                const colGroups = [];
                let gs = independentHidden[0], ge = independentHidden[0];
                for (let i = 1; i < independentHidden.length; i++) {
                    if (independentHidden[i] === ge + 1) { ge = independentHidden[i]; }
                    else { colGroups.push([gs, ge]); gs = independentHidden[i]; ge = independentHidden[i]; }
                }
                colGroups.push([gs, ge]);

                // 每组的第一列变成可点击占位符
                colGroups.forEach(([gs, ge]) => {
                    const cnt = ge - gs + 1;
                    const th = t.querySelector(`.header-cols [data-col-idx="${gs}"]`);
                    if (th && !th.classList.contains('collapse-placeholder')) {
                        th.style.display = '';
                        if (!th._origHTML) { th._origHTML = th.innerHTML; th._origCls = th.className; }
                        th.className = 'ctx-hide-placeholder collapse-placeholder';
                        th.innerHTML = `<span class="collapse-tag">${cnt} 列<br><small>点击恢复</small></span>`;
                        th.title = `点击恢复 ${cnt} 列`;
                        th.onclick = () => {
                            for (let i = gs; i <= ge; i++) hiddenCols.delete(i);
                            apply();
                        };
                    }
                    // tbody 对应列也显示为窄条
                    t.querySelectorAll(`tbody [data-col-idx="${gs}"]`).forEach(td => {
                        td.style.display = '';
                        if (!td._origHTML) { td._origHTML = td.innerHTML; td._origCls = td.className; }
                        td.className = 'collapse-placeholder-cell'; td.innerHTML = '';
                    });
                });
            }
        }

        // === 行处理（统一交给 applyRowVisibility） ===
        applyRowVisibility();
    }
}

// =====================================================
// 导出 Excel
// =====================================================
$btnExport.addEventListener('click', exportResults);

function exportResults() {
    if (!AppState.lastResults) return;
    const results = AppState.lastResults.filter(r => r.found);
    const pt = AppState.lastPrimaryTable, lms = AppState.lastLookupMaps;

    // 可见列（同页面）
    const pVis = pt.headers.filter(h => results.some(r => { const v = r.primaryData[h]; return v !== '' && v != null; }));
    const lData = {};
    results.forEach(r => r.lookupResults.forEach(lr => { if (!lr.matchedRow) return; const lm = lms.find(l => l.table.name === lr.targetTable); if (lm) lm.table.headers.forEach(h => { if (lr.matchedRow[h] !== '' && lr.matchedRow[h] != null) lData[`${lr.targetTable}::${h}`] = true; }); }));
    const lVis = {}; lms.forEach(({ table }) => lVis[table.name] = table.headers.filter(h => lData[`${table.name}::${h}`]));

    // 表头
    const h1 = [''], h2 = ['筛选ID'];
    pVis.forEach((h, i) => { h1.push(i ? '' : `主表: ${pt.name}`); h2.push(h); });
    lms.forEach(({ table }) => { const v = lVis[table.name]; v.forEach((h, i) => { h1.push(i ? '' : `关联表: ${table.name}`); h2.push(h); }); });
    h1.push(''); h2.push('匹配来源列');

    // 数据行
    const rows = [];
    results.forEach(r => {
        const hp = {}; lms.forEach(({ table }) => hp[table.name] = []);
        r.lookupResults.forEach(lr => hp[lr.targetTable].push(lr));
        const mx = Math.max(1, ...Object.values(hp).map(a => a.length));
        for (let s = 0; s < mx; s++) {
            const row = [s === 0 ? r.id : ''];
            pVis.forEach(h => row.push(s === 0 ? (r.primaryData[h] ?? '') : ''));
            let src = '';
            lms.forEach(({ table }) => { const v = lVis[table.name], hit = hp[table.name][s]; v.forEach(h => row.push(hit?.matchedRow ? (hit.matchedRow[h] ?? '') : '')); if (hit && !src) src = hit.sourceCol || ''; });
            row.push(src); rows.push(row);
        }
    });

    const all = [h1, h2, ...rows];
    const ws = XLSX.utils.aoa_to_sheet(all);

    // 列宽
    ws['!cols'] = h2.map((_, i) => { let mx = String(h2[i]).length; rows.forEach(r => { const l = String(r[i] || '').length; if (l > mx) mx = l; }); return { wch: Math.min(Math.max(mx + 2, 8), 40) }; });

    // 合并分组行
    const merges = []; let ms = null;
    h1.forEach((v, i) => { if (v) { if (ms != null && i - 1 > ms) merges.push({ s: { r: 0, c: ms }, e: { r: 0, c: i - 1 } }); ms = i; } });
    if (ms != null && h1.length - 1 > ms) merges.push({ s: { r: 0, c: ms }, e: { r: 0, c: h1.length - 1 } });
    ws['!merges'] = merges;

    // 长数字文本化
    const rng = XLSX.utils.decode_range(ws['!ref']);
    for (let R = rng.s.r; R <= rng.e.r; R++)
        for (let C = rng.s.c; C <= rng.e.c; C++) {
            const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
            if (cell?.v !== undefined && /^\d{10,}$/.test(String(cell.v))) { cell.t = 's'; cell.v = String(cell.v); }
        }

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '对照结果');
    XLSX.writeFile(wb, `对照结果_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

// =====================================================
// 缓存（IndexedDB）
// =====================================================
const DB_NAME = 'TableCompareToolDB', DB_VER = 1, STORE = 'appState';

function openDB() {
    return new Promise((ok, err) => {
        const req = indexedDB.open(DB_NAME, DB_VER);
        req.onupgradeneeded = e => { const db = e.target.result; if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE); };
        req.onsuccess = e => ok(e.target.result);
        req.onerror = e => err(e.target.error);
    });
}

async function saveToCache() {
    try {
        const db = await openDB(), tx = db.transaction(STORE, 'readwrite');
        tx.objectStore(STORE).put({ tables: AppState.tables, primaryTableIdx: AppState.primaryTableIdx, lookupConfigs: AppState.lookupConfigs }, 'main');
        await new Promise(r => { tx.oncomplete = () => { db.close(); r(); }; tx.onerror = () => { db.close(); r(); }; });
    } catch (e) { console.warn('缓存保存失败:', e); }
}

async function loadFromCache() {
    try {
        const db = await openDB(), tx = db.transaction(STORE, 'readonly');
        return new Promise(r => {
            const req = tx.objectStore(STORE).get('main');
            req.onsuccess = () => {
                db.close(); const d = req.result;
                if (!d?.tables?.length) { r(false); return; }
                AppState.tables = d.tables; AppState.primaryTableIdx = d.primaryTableIdx || 0; AppState.lookupConfigs = d.lookupConfigs || [];
                r(true);
            };
            req.onerror = () => { db.close(); r(false); };
        });
    } catch (e) { console.warn('缓存读取失败:', e); return false; }
}

async function clearCache() {
    try { const db = await openDB(), tx = db.transaction(STORE, 'readwrite'); tx.objectStore(STORE).delete('main'); await new Promise(r => { tx.oncomplete = () => { db.close(); r(); }; tx.onerror = () => { db.close(); r(); }; }); }
    catch (e) { console.warn('缓存清除失败:', e); }
}

function autosave() { saveToCache(); }

// =====================================================
// 清除缓存按钮
// =====================================================
$('btn-clear-cache').addEventListener('click', async () => {
    if (!confirm('确定清除所有缓存数据？')) return;
    await clearCache();
    AppState.tables = []; AppState.lookupConfigs = []; AppState.primaryTableIdx = 0;
    renderUploadedFiles(); updateStep1Button(); goToStep(1);
});

// =====================================================
// 初始化
// =====================================================
(async () => {
    const ok = await loadFromCache();
    if (ok) { renderUploadedFiles(); updateStep1Button(); goToStep(AppState.tables.length >= 2 ? 2 : 1); }
    else goToStep(1);
})();
