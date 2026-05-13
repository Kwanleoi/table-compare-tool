/**
 * 表格对照工具 - 主逻辑 v2
 * 核心思路：自动扫描主表中指定范围的行，把每个字段的值去关联表中匹配
 * 用户可手动调整参与匹配的列
 */

// ============ 全局状态 ============
const AppState = {
    tables: [],              // [{name, headers, data, sheetName}]
    lookupConfigs: [],       // [{tableIdx, keyCol}] 每个关联表的被查找键列
    currentStep: 1,
    // 步骤3用
    matchCols: [],           // 已废弃，改为步骤2中各关联表单独配置
    lastResults: null,
    lastColumns: null
};

// ============ DOM 元素 ============
const $uploadArea = document.getElementById('upload-area');
const $fileInput = document.getElementById('file-input');
const $uploadedFiles = document.getElementById('uploaded-files');
const $btnNextStep1 = document.getElementById('btn-next-step1');
const $btnNextStep2 = document.getElementById('btn-next-step2');
const $btnBackStep2 = document.getElementById('btn-back-step2');
const $btnBackStep3 = document.getElementById('btn-back-step3');
const $btnQuery = document.getElementById('btn-query');
const $btnExport = document.getElementById('btn-export');
const $relationConfig = document.getElementById('relation-config');
const $primaryTableSelect = document.getElementById('primary-table-select');
const $queryIds = document.getElementById('query-ids');
const $resultSection = document.getElementById('result-section');

// ============ 步骤导航 ============
function goToStep(step) {
    AppState.currentStep = step;
    
    document.querySelectorAll('.steps-indicator .step').forEach(el => {
        const s = parseInt(el.dataset.step);
        el.classList.remove('active', 'completed');
        if (s === step) el.classList.add('active');
        else if (s < step) el.classList.add('completed');
    });
    
    document.querySelectorAll('.step-panel').forEach(el => el.classList.add('hidden'));
    document.getElementById(`step${step}-panel`).classList.remove('hidden');
    
    if (step === 2) buildRelationConfig();
    if (step === 3) buildQueryUI();
}

// ============ 步骤 1: 文件上传 ============
$uploadArea.addEventListener('click', () => $fileInput.click());

$uploadArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    $uploadArea.classList.add('drag-over');
});
$uploadArea.addEventListener('dragleave', () => {
    $uploadArea.classList.remove('drag-over');
});
$uploadArea.addEventListener('drop', (e) => {
    e.preventDefault();
    $uploadArea.classList.remove('drag-over');
    handleFiles(e.dataTransfer.files);
});

$fileInput.addEventListener('change', (e) => {
    handleFiles(e.target.files);
    $fileInput.value = '';
});

function handleFiles(fileList) {
    Array.from(fileList).forEach(file => {
        if (!file.name.match(/\.xlsx?$/i)) {
            alert(`文件 "${file.name}" 不是 Excel 格式，已跳过`);
            return;
        }
        parseExcelFile(file);
    });
}

function parseExcelFile(file) {
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            workbook.SheetNames.forEach(sheetName => {
                const sheet = workbook.Sheets[sheetName];
                const jsonData = XLSX.utils.sheet_to_json(sheet, { defval: '' });
                
                if (jsonData.length === 0) return;
                
                const headers = Object.keys(jsonData[0]);
                const tableName = workbook.SheetNames.length > 1 
                    ? `${file.name} - ${sheetName}` 
                    : file.name;
                
                const existIdx = AppState.tables.findIndex(t => t.name === tableName);
                if (existIdx >= 0) {
                    AppState.tables[existIdx] = { name: tableName, headers, data: jsonData, sheetName };
                } else {
                    AppState.tables.push({ name: tableName, headers, data: jsonData, sheetName });
                }
            });
            
            renderUploadedFiles();
            updateStep1Button();
            autosave();
        } catch (err) {
            alert(`解析文件 "${file.name}" 失败: ${err.message}`);
        }
    };
    reader.readAsArrayBuffer(file);
}

function renderUploadedFiles() {
    $uploadedFiles.innerHTML = AppState.tables.map((table, idx) => `
        <div class="file-item">
            <div class="file-item-left">
                <span class="file-item-icon">📊</span>
                <div>
                    <div class="file-item-name">${table.name}</div>
                    <div class="file-item-meta">${table.headers.length} 列 × ${table.data.length} 行</div>
                </div>
            </div>
            <button class="file-item-remove" onclick="removeTable(${idx})" title="移除">✕</button>
        </div>
    `).join('');
}

function removeTable(idx) {
    AppState.tables.splice(idx, 1);
    renderUploadedFiles();
    updateStep1Button();
    autosave();
}

function updateStep1Button() {
    $btnNextStep1.disabled = AppState.tables.length < 2;
}

$btnNextStep1.addEventListener('click', () => goToStep(2));

// ============ 步骤 2: 关联设置（新版） ============
// 新逻辑：用户选主表，然后对每个关联表指定其"被查找键列"
function buildRelationConfig() {
    const tables = AppState.tables;
    if (tables.length < 2) return;
    
    let html = '';
    
    // 主表选择
    html += `
    <div class="config-section">
        <h3 class="config-title">1. 选择主表（包含对照范围的表）</h3>
        <select id="config-primary-table" class="config-select">
            ${tables.map((t, i) => `<option value="${i}">${t.name}</option>`).join('')}
        </select>
    </div>`;
    
    // 关联表配置
    html += `
    <div class="config-section">
        <h3 class="config-title">2. 设置关联链路</h3>
        <p class="config-desc">对于每个关联表，指定它的数据来源（可以是主表或其他关联表）和被查找的键列。<br>
        例如：A(主表) → B → C，则 B 的来源选主表，C 的来源选 B 表。</p>
        <div id="lookup-configs-container"></div>
    </div>`;
    
    $relationConfig.innerHTML = html;
    
    // 绑定主表切换事件
    const $configPrimary = document.getElementById('config-primary-table');
    $configPrimary.addEventListener('change', () => renderLookupConfigs());
    
    renderLookupConfigs();
}

function renderLookupConfigs() {
    const tables = AppState.tables;
    const primaryIdx = parseInt(document.getElementById('config-primary-table').value);
    const container = document.getElementById('lookup-configs-container');
    
    let html = '';
    
    tables.forEach((table, idx) => {
        if (idx === primaryIdx) return; // 跳过主表
        
        // 自动推测键列（优先含 id/编号 的列）
        const guessKeyCol = table.headers.find(h => /^(id|ID|编号|编码|序号)$/i.test(h)) 
            || table.headers.find(h => /id|编号|编码/i.test(h))
            || table.headers[0];
        
        // 构建"来源表"选项（主表 + 其他关联表，不含自身）
        const sourceOptions = tables.map((t, i) => {
            if (i === idx) return '';
            const label = i === primaryIdx ? `${t.name} (主表)` : t.name;
            const selected = i === primaryIdx ? 'selected' : '';
            return `<option value="${i}" ${selected}>${label}</option>`;
        }).join('');
        
        // 默认来源是主表，生成主表的列多选
        const defaultSourceTable = tables[primaryIdx];
        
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
                        ${sourceOptions}
                    </select>
                </div>
                <span class="lookup-arrow">→</span>
                <div class="lookup-field">
                    <label>匹配此表的键列：</label>
                    <select class="lookup-key-select">
                        ${table.headers.map(h => `<option value="${h}" ${h === guessKeyCol ? 'selected' : ''}>${h}</option>`).join('')}
                    </select>
                </div>
            </div>
            <div class="lookup-source-cols">
                <label class="source-cols-label">来源表中参与匹配的列（仅勾选的列的值会去查找）：</label>
                <div class="source-cols-grid" data-for-table="${idx}">
                    <label class="source-col-item select-all">
                        <input type="checkbox" class="source-col-all" checked onchange="toggleSourceCols(this, ${idx})">
                        <span>全选</span>
                    </label>
                    ${defaultSourceTable.headers.map(h => `<label class="source-col-item">
                        <input type="checkbox" class="source-col-cb" value="${h}" checked>
                        <span>${h}</span>
                    </label>`).join('')}
                </div>
            </div>
        </div>`;
    });
    
    if (!html) {
        html = '<p style="color:#999; padding:16px;">没有可用的关联表</p>';
    }
    
    container.innerHTML = html;
}

/** 来源表切换时，更新可选列的复选框 */
function onSourceSelectChange(selectEl) {
    const lookupItem = selectEl.closest('.lookup-item');
    const tableIdx = parseInt(lookupItem.dataset.tableIdx);
    const sourceIdx = parseInt(selectEl.value);
    const sourceTable = AppState.tables[sourceIdx];
    if (!sourceTable) return;
    
    const grid = lookupItem.querySelector('.source-cols-grid');
    grid.innerHTML = `
        <label class="source-col-item select-all">
            <input type="checkbox" class="source-col-all" checked onchange="toggleSourceCols(this, ${tableIdx})">
            <span>全选</span>
        </label>
        ${sourceTable.headers.map(h => `<label class="source-col-item">
            <input type="checkbox" class="source-col-cb" value="${h}" checked>
            <span>${h}</span>
        </label>`).join('')}
    `;
}

/** 全选/取消全选来源列 */
function toggleSourceCols(allCheckbox, tableIdx) {
    const grid = allCheckbox.closest('.source-cols-grid');
    const checked = allCheckbox.checked;
    grid.querySelectorAll('.source-col-cb').forEach(cb => {
        cb.checked = checked;
    });
}

function removeLookupTable(tableIdx) {
    // 记住当前选中的主表名称
    const $configPrimary = document.getElementById('config-primary-table');
    const currentPrimaryName = $configPrimary ? AppState.tables[parseInt($configPrimary.value)]?.name : null;
    
    AppState.tables.splice(tableIdx, 1);
    
    if (AppState.tables.length < 2) {
        alert('至少需要保留 2 个表格才能进行对照');
        goToStep(1);
        renderUploadedFiles();
        updateStep1Button();
        return;
    }
    
    buildRelationConfig();
    
    // 恢复主表选中状态
    if (currentPrimaryName) {
        const newPrimary = document.getElementById('config-primary-table');
        const newIdx = AppState.tables.findIndex(t => t.name === currentPrimaryName);
        if (newPrimary && newIdx >= 0) {
            newPrimary.value = newIdx;
        }
    }
    renderLookupConfigs();
}

function collectLookupConfigs() {
    const primaryIdx = parseInt(document.getElementById('config-primary-table').value);
    const configs = [];
    
    document.querySelectorAll('.lookup-item').forEach(item => {
        const tableIdx = parseInt(item.dataset.tableIdx);
        const keyCol = item.querySelector('.lookup-key-select').value;
        const sourceIdx = parseInt(item.querySelector('.lookup-source-select').value);
        
        // 收集勾选的来源列
        const sourceCols = [];
        item.querySelectorAll('.source-col-cb:checked').forEach(cb => {
            sourceCols.push(cb.value);
        });
        
        configs.push({ tableIdx, keyCol, sourceIdx, sourceCols });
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

// ============ 步骤 3: 查询对照（新版） ============
const $filterColSelect = document.getElementById('filter-col-select');

function buildQueryUI() {
    const primaryIdx = AppState.primaryTableIdx || 0;
    const primaryTable = AppState.tables[primaryIdx];
    
    // 填充主表（已确定）
    $primaryTableSelect.innerHTML = `<option value="${primaryIdx}">${primaryTable.name}</option>`;
    
    // 填充筛选列
    const sortedHeaders = [...primaryTable.headers].sort((a, b) => {
        const aIsId = /^(id|ID|编号|序号)$/i.test(a) ? 0 : (/id|编号|序号/i.test(a) ? 1 : 2);
        const bIsId = /^(id|ID|编号|序号)$/i.test(b) ? 0 : (/id|编号|序号/i.test(b) ? 1 : 2);
        return aIsId - bIsId;
    });
    
    $filterColSelect.innerHTML = sortedHeaders.map(h => 
        `<option value="${h}">${h}</option>`
    ).join('');
}

$btnBackStep3.addEventListener('click', () => goToStep(2));

$btnQuery.addEventListener('click', executeQuery);
$queryIds.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') executeQuery();
});

function executeQuery() {
    const primaryIdx = AppState.primaryTableIdx || 0;
    const filterCol = $filterColSelect.value;
    const idsRaw = $queryIds.value.trim();
    
    if (!idsRaw) {
        alert('请输入要对照的 ID');
        return;
    }
    
    const ids = parseIdInput(idsRaw);
    
    if (ids.length === 0) {
        alert('请输入有效的 ID');
        return;
    }
    
    const primaryTable = AppState.tables[primaryIdx];
    const lookupConfigs = AppState.lookupConfigs || [];
    
    // 筛选主表中符合条件的行
    const matchedRows = primaryTable.data.filter(row => {
        const val = String(row[filterCol]).trim();
        return ids.includes(val);
    });
    
    if (matchedRows.length === 0) {
        $resultSection.innerHTML = `<div class="no-result">在主表的"${filterCol}"列中未找到匹配的 ID（共查询 ${ids.length} 个）</div>`;
        return;
    }
    
    // 为每个关联表建立查找索引
    const lookupMaps = lookupConfigs.map(config => {
        const table = AppState.tables[config.tableIdx];
        const map = new Map();
        // 注意：一个键可能对应多行，用数组存
        table.data.forEach(row => {
            const key = String(row[config.keyCol]).trim();
            if (key) {
                if (!map.has(key)) map.set(key, []);
                map.get(key).push(row);
            }
        });
        return { 
            table, keyCol: config.keyCol, sourceIdx: config.sourceIdx, 
            sourceCols: config.sourceCols || [],  // 指定来源列
            map, tableIdx: config.tableIdx 
        };
    });
    
    // 按依赖顺序排列 lookupMaps：直接关联主表的排前面，依赖其他关联表的排后面
    const sortedLookupMaps = topologicalSort(lookupMaps, primaryIdx);
    
    // 构建结果
    const results = [];
    
    matchedRows.forEach(primaryRow => {
        const idValue = String(primaryRow[filterCol]).trim();
        
        const resultRow = {
            id: idValue,
            found: true,
            primaryData: {},
            lookupResults: []  // [{sourceCol, sourceValue, targetTable, targetKeyCol, matchedRow, chainLevel}]
        };
        
        // 主表数据
        primaryTable.headers.forEach(h => {
            resultRow.primaryData[h] = primaryRow[h];
        });
        
        // 存储每个表的匹配结果（用于链式查找时作为下一级的数据来源）
        const tableMatchedRows = {}; // tableIdx -> [matchedRow]
        tableMatchedRows[primaryIdx] = [primaryRow];
        
        // 按排序后的顺序，逐级查找
        sortedLookupMaps.forEach(lookupMap => {
            const { table, keyCol, sourceIdx, sourceCols, map, tableIdx } = lookupMap;
            const sourceRows = tableMatchedRows[sourceIdx] || [];
            
            if (sourceRows.length === 0) {
                // 来源表没有匹配到数据，跳过
                tableMatchedRows[tableIdx] = [];
                return;
            }
            
            // 确定使用来源表的哪些列去匹配
            // 优先使用配置中指定的来源列，如果为空则回退到来源表全部列
            let colsToScan;
            if (sourceCols && sourceCols.length > 0) {
                colsToScan = sourceCols;
            } else {
                colsToScan = AppState.tables[sourceIdx].headers;
            }
            
            const matchedInThisTable = [];
            
            sourceRows.forEach(sourceRow => {
                colsToScan.forEach(col => {
                    const rawValue = String(sourceRow[col] ?? '').trim();
                    if (!rawValue) return;
                    
                    // 拆分单元格中的多值（支持逗号、分号、顿号、空格分隔）
                    const cellValues = rawValue.split(/[,，;；、\s]+/).map(v => v.trim()).filter(Boolean);
                    
                    cellValues.forEach(cellValue => {
                        const matchedList = map.get(cellValue);
                        if (matchedList && matchedList.length > 0) {
                            matchedList.forEach(matched => {
                                const alreadyAdded = resultRow.lookupResults.some(lr => 
                                    lr.targetTable === table.name && lr.sourceValue === cellValue && lr.sourceCol === col
                                );
                                if (!alreadyAdded) {
                                    resultRow.lookupResults.push({
                                        sourceCol: col,
                                        sourceValue: cellValue,
                                        sourceTable: AppState.tables[sourceIdx].name,
                                        targetTable: table.name,
                                        targetKeyCol: keyCol,
                                        matchedRow: matched,
                                        chainLevel: sourceIdx === primaryIdx ? 1 : 2
                                    });
                                    matchedInThisTable.push(matched);
                                }
                            });
                        }
                    }); // cellValues.forEach
                }); // colsToScan.forEach
            }); // sourceRows.forEach
            
            tableMatchedRows[tableIdx] = matchedInThisTable;
        });
        
        results.push(resultRow);
    });
    
    // 检查未找到的 ID
    const foundIds = matchedRows.map(row => String(row[filterCol]).trim());
    ids.forEach(id => {
        if (!foundIds.includes(id)) {
            results.push({ id, found: false });
        }
    });
    
    renderResults(results, primaryTable, sortedLookupMaps);
}

/**
 * 拓扑排序：确保依赖的表先被处理
 * 直接依赖主表的排前面，依赖其他关联表结果的排后面
 */
function topologicalSort(lookupMaps, primaryIdx) {
    const sorted = [];
    const remaining = [...lookupMaps];
    const resolved = new Set([primaryIdx]); // 主表默认已解析
    
    let maxIter = remaining.length * 2; // 防止死循环
    while (remaining.length > 0 && maxIter > 0) {
        maxIter--;
        for (let i = remaining.length - 1; i >= 0; i--) {
            if (resolved.has(remaining[i].sourceIdx)) {
                resolved.add(remaining[i].tableIdx);
                sorted.push(remaining[i]);
                remaining.splice(i, 1);
            }
        }
    }
    
    // 如果还有剩余的（循环依赖），直接放到最后
    sorted.push(...remaining);
    
    return sorted;
}

/**
 * 解析 ID 输入
 */
function parseIdInput(raw) {
    const ids = [];
    const parts = raw.split(/[,，]+/).map(s => s.trim()).filter(Boolean);
    
    parts.forEach(part => {
        const rangeMatch = part.match(/^(\d+)\s*[~\-～]\s*(\d+)$/);
        if (rangeMatch) {
            const start = parseInt(rangeMatch[1]);
            const end = parseInt(rangeMatch[2]);
            const min = Math.min(start, end);
            const max = Math.max(start, end);
            
            if (max - min > 10000) {
                alert(`范围 ${part} 太大（超过 10000），已截断为前 10000 个`);
                for (let i = min; i <= min + 10000; i++) {
                    ids.push(String(i));
                }
            } else {
                for (let i = min; i <= max; i++) {
                    ids.push(String(i));
                }
            }
        } else {
            ids.push(part);
        }
    });
    
    return [...new Set(ids)];
}

// ============ 渲染结果（新版） ============
function renderResults(results, primaryTable, lookupMaps) {
    if (results.length === 0) {
        $resultSection.innerHTML = '<div class="no-result">没有查询结果</div>';
        return;
    }
    
    const foundResults = results.filter(r => r.found);
    
    if (foundResults.length === 0) {
        $resultSection.innerHTML = '<div class="no-result">所有 ID 均未在主表中找到</div>';
        return;
    }
    
    // 找出主表中有哪些列实际命中了关联
    const hitSourceCols = new Set();
    foundResults.forEach(r => {
        r.lookupResults.forEach(lr => hitSourceCols.add(lr.sourceCol));
    });
    
    // === 关键改进：只显示实际有数据的列 ===
    
    // 1. 主表：统计每列是否有任何非空值
    const primaryColHasData = {};
    foundResults.forEach(r => {
        primaryTable.headers.forEach(h => {
            const val = r.primaryData[h];
            if (val !== '' && val !== null && val !== undefined) {
                primaryColHasData[h] = true;
            }
        });
    });
    // 主表可见列 = 有数据的列
    const primaryVisibleCols = primaryTable.headers.filter(h => primaryColHasData[h]);
    
    // 2. 关联表：统计每列是否有任何非空值
    const lookupColHasData = {}; // "tableName::colName" -> boolean
    foundResults.forEach(r => {
        r.lookupResults.forEach(lr => {
            if (lr.matchedRow) {
                const table = lookupMaps.find(lm => lm.table.name === lr.targetTable);
                if (table) {
                    table.table.headers.forEach(h => {
                        const val = lr.matchedRow[h];
                        if (val !== '' && val !== null && val !== undefined) {
                            lookupColHasData[`${lr.targetTable}::${h}`] = true;
                        }
                    });
                }
            }
        });
    });
    
    // 为每个关联表过滤出有数据的列
    const lookupVisibleCols = {}; // tableName -> [col names that have data]
    lookupMaps.forEach(({ table }) => {
        lookupVisibleCols[table.name] = table.headers.filter(h => 
            lookupColHasData[`${table.name}::${h}`]
        );
    });
    
    // 计算关联表总可见列数
    let totalLookupVisibleCols = 0;
    lookupMaps.forEach(({ table }) => {
        totalLookupVisibleCols += lookupVisibleCols[table.name].length;
    });
    
    // === 构建合并展示表格 ===
    let html = '';
    
    // 显示匹配统计
    const notFoundResults = results.filter(r => !r.found);
    html += `<div class="result-stats">`;
    html += `<span class="stat-found">匹配到 ${foundResults.length} 行</span>`;
    if (notFoundResults.length > 0) {
        html += ` <span class="stat-notfound">（${notFoundResults.length} 个 ID 未找到）</span>`;
    }
    if (hitSourceCols.size > 0) {
        html += ` <span class="stat-linked">关联命中列：${[...hitSourceCols].join('、')}</span>`;
    }
    html += `</div>`;
    
    // 工具栏
    html += `<div class="result-table-toolbar">
        <span class="toolbar-tip">💡 按住 Shift 点击两个列头 → 折叠中间列</span>
        <button class="btn btn-small" id="btn-show-all" style="display:none;">展开全部</button>
        <span class="hidden-count" id="hidden-count"></span>
    </div>`;
    
    // 构建列索引映射（用于 data-col-idx）+ 关联表颜色分配
    const allCols = []; // [{key, label, cls}]
    allCols.push({ key: '__id__', label: '筛选ID', cls: 'th-id' });
    primaryVisibleCols.forEach(h => {
        const isHit = hitSourceCols.has(h);
        allCols.push({ key: `primary::${h}`, label: h + (isHit ? ' 🔗' : ''), cls: isHit ? 'th-hit' : 'th-primary-col' });
    });
    
    // 给每个关联表分配颜色索引 (0~5循环)
    const lookupColorMap = {}; // tableName -> colorIdx
    let colorIdx = 0;
    lookupMaps.forEach(({ table }) => {
        const visibleCols = lookupVisibleCols[table.name];
        if (visibleCols.length > 0) {
            lookupColorMap[table.name] = colorIdx % 6;
            colorIdx++;
        }
    });
    
    lookupMaps.forEach(({ table }) => {
        const visibleCols = lookupVisibleCols[table.name];
        const cIdx = lookupColorMap[table.name];
        visibleCols.forEach(h => {
            allCols.push({ key: `lookup::${table.name}::${h}`, label: h, cls: `th-lookup-col lookup-color-${cIdx}` });
        });
    });
    
    // 构建表格
    html += '<div class="result-table-wrapper"><table class="result-table" id="result-table">';
    
    // === 表头 ===
    html += '<thead>';
    // 第一行：分组
    html += '<tr class="header-group">';
    html += `<th rowspan="2" class="th-id" data-col-idx="0">筛选ID</th>`;
    html += `<th colspan="${primaryVisibleCols.length}" class="th-group th-primary">主表：${primaryTable.name}</th>`;
    lookupMaps.forEach(({ table }) => {
        const visibleCols = lookupVisibleCols[table.name];
        if (visibleCols.length > 0) {
            const cIdx = lookupColorMap[table.name];
            html += `<th colspan="${visibleCols.length}" class="th-group th-lookup lookup-group-${cIdx}">关联表：${table.name}</th>`;
        }
    });
    html += '</tr>';
    
    // 第二行：列名
    html += '<tr class="header-cols">';
    for (let i = 1; i < allCols.length; i++) {
        const col = allCols[i];
        html += `<th class="${col.cls}" data-col-idx="${i}">${col.label}</th>`;
    }
    html += '</tr></thead>';
    
    // === 表体 ===
    html += '<tbody>';
    
    const noLookupRows = foundResults.filter(r => r.lookupResults.length === 0);
    const noLookupIds = new Set(noLookupRows.map(r => r.id));
    
    let rowIdx = 0;
    results.forEach(result => {
        if (!result.found) {
            const totalCols = primaryVisibleCols.length + totalLookupVisibleCols;
            html += `<tr data-row-idx="${rowIdx}" data-row-id="${result.id}" class="row-notfound"><td class="cell-id" data-col-idx="0">${result.id}</td><td colspan="${totalCols}" class="cell-notfound">未在主表中找到该 ID</td></tr>`;
            rowIdx++;
            return;
        }
        
        const lookupHitsPerTable = {};
        lookupMaps.forEach(({ table }) => {
            lookupHitsPerTable[table.name] = [];
        });
        result.lookupResults.forEach(lr => {
            lookupHitsPerTable[lr.targetTable].push(lr);
        });
        
        const maxHits = Math.max(1, ...Object.values(lookupHitsPerTable).map(arr => arr.length));
        const isNoMatch = noLookupIds.has(result.id);
        
        for (let subRow = 0; subRow < maxHits; subRow++) {
            html += `<tr data-row-idx="${rowIdx}" data-row-id="${result.id}" class="${isNoMatch ? 'row-no-lookup' : ''}">`;
            
            if (subRow === 0) {
                html += `<td class="cell-id ${isNoMatch ? 'cell-id-warning' : ''}" data-col-idx="0" ${maxHits > 1 ? `rowspan="${maxHits}"` : ''}>${result.id}</td>`;
            }
            
            if (subRow === 0) {
                let colI = 1;
                primaryVisibleCols.forEach(h => {
                    const value = result.primaryData[h];
                    const isEmpty = value === '' || value === null || value === undefined;
                    const isHit = hitSourceCols.has(h);
                    let cls = isHit ? 'cell-hit' : '';
                    html += `<td class="${cls}" data-col-idx="${colI}" ${maxHits > 1 ? `rowspan="${maxHits}"` : ''}>${isEmpty ? '' : escapeHtml(String(value))}</td>`;
                    colI++;
                });
            }
            
            let colI = 1 + primaryVisibleCols.length;
            lookupMaps.forEach(({ table }) => {
                const visibleCols = lookupVisibleCols[table.name];
                const hits = lookupHitsPerTable[table.name];
                const hit = hits[subRow];
                const cIdx = lookupColorMap[table.name];
                
                visibleCols.forEach(h => {
                    if (hit && hit.matchedRow) {
                        const value = hit.matchedRow[h];
                        const isEmpty = value === '' || value === null || value === undefined;
                        const cls = isEmpty ? 'cell-empty-warning' : `cell-lookup-${cIdx}`;
                        html += `<td class="${cls}" data-col-idx="${colI}">${isEmpty ? '' : escapeHtml(String(value))}</td>`;
                    } else if (isNoMatch) {
                        html += `<td class="cell-no-match-warning" data-col-idx="${colI}">未匹配</td>`;
                    } else {
                        html += `<td class="cell-no-match" data-col-idx="${colI}"></td>`;
                    }
                    colI++;
                });
            });
            
            html += '</tr>';
            rowIdx++;
        }
    });
    
    html += '</tbody></table></div>';
    
    // 未匹配行的详细提示
    if (noLookupRows.length > 0) {
        const idList = noLookupRows.map(r => `<span class="warning-id">${r.id}</span>`).join('、');
        html += `<div class="result-warning">⚠️ 以下 ${noLookupRows.length} 行在关联表中没有找到任何匹配（已在表中标红）：${idList}</div>`;
    }
    
    $resultSection.innerHTML = html;
    $btnExport.style.display = 'inline-block';
    
    // 右键菜单放到 body 上（避免被 overflow 容器裁剪）
    let ctxMenu = document.getElementById('ctx-menu');
    if (!ctxMenu) {
        ctxMenu = document.createElement('div');
        ctxMenu.id = 'ctx-menu';
        ctxMenu.className = 'ctx-menu';
        ctxMenu.style.display = 'none';
        ctxMenu.innerHTML = `
            <div class="ctx-menu-item" data-action="hide-col">隐藏此列</div>
            <div class="ctx-menu-item" data-action="hide-row">隐藏此行</div>
            <div class="ctx-menu-sep"></div>
            <div class="ctx-menu-item" data-action="show-all">显示所有隐藏的行/列</div>
        `;
        document.body.appendChild(ctxMenu);
    }
    
    // 初始化右键菜单交互
    initContextMenu();
    
    // 初始化列折叠功能
    initCollapseFeature(allCols.length);
    
    // 固定表头：动态计算第二行表头的 top 偏移
    fixStickyHeaders();
    
    AppState.lastResults = results;
    AppState.lastPrimaryTable = primaryTable;
    AppState.lastLookupMaps = lookupMaps;
}

function fixStickyHeaders() {
    const table = document.getElementById('result-table');
    if (!table) return;
    
    const groupRow = table.querySelector('.header-group');
    if (!groupRow) return;
    
    // 获取第一行表头的实际高度
    const groupHeight = groupRow.offsetHeight;
    
    // 第二行表头的 top 设为第一行的高度
    const colsThs = table.querySelectorAll('.header-cols th');
    colsThs.forEach(th => {
        th.style.top = groupHeight + 'px';
    });
}

/**
 * 列折叠功能：Shift+点击两个列头折叠中间列
 */
function initCollapseFeature(totalCols) {
    const table = document.getElementById('result-table');
    if (!table) return;
    
    let firstClickIdx = null; // 第一次Shift点击的列
    
    // 给所有列头绑定点击事件
    table.querySelectorAll('.header-cols th[data-col-idx]').forEach(th => {
        th.addEventListener('click', (e) => {
            const colIdx = parseInt(th.dataset.colIdx);
            
            if (e.shiftKey) {
                if (firstClickIdx === null) {
                    // 第一次 Shift+点击，标记起始列
                    firstClickIdx = colIdx;
                    th.classList.add('collapse-select-start');
                    showCollapseHint('再 Shift+点击另一个列头完成折叠');
                } else {
                    // 第二次 Shift+点击，执行折叠
                    const from = Math.min(firstClickIdx, colIdx);
                    const to = Math.max(firstClickIdx, colIdx);
                    
                    // 清除选中标记
                    table.querySelectorAll('.collapse-select-start').forEach(el => el.classList.remove('collapse-select-start'));
                    hideCollapseHint();
                    
                    if (from === to) {
                        // 同一列点了两次 → 隐藏该单列
                        hideSingleColumn(from);
                    } else if (to - from === 1) {
                        // 相邻两列，没有中间列可折叠，不做操作
                    } else {
                        collapseColumns(from, to);
                    }
                    firstClickIdx = null;
                }
            } else {
                // 普通点击，取消折叠选择
                if (firstClickIdx !== null) {
                    table.querySelectorAll('.collapse-select-start').forEach(el => el.classList.remove('collapse-select-start'));
                    hideCollapseHint();
                    firstClickIdx = null;
                }
            }
        });
    });
}

function showCollapseHint(msg) {
    let hint = document.getElementById('collapse-hint');
    if (!hint) {
        hint = document.createElement('div');
        hint.id = 'collapse-hint';
        hint.className = 'collapse-hint';
        const toolbar = document.querySelector('.result-table-toolbar');
        if (toolbar) toolbar.after(hint);
    }
    hint.textContent = msg;
    hint.style.display = 'block';
}

function hideCollapseHint() {
    const hint = document.getElementById('collapse-hint');
    if (hint) hint.style.display = 'none';
}

function collapseColumns(from, to) {
    const table = document.getElementById('result-table');
    if (!table) return;
    
    // from 和 to 是用户想看的两列，隐藏它们中间的列 (from+1 到 to-1)
    const hiddenCount = to - from - 1;
    if (hiddenCount <= 0) return;
    
    // 隐藏 from+1 到 to-1 之间的所有列
    for (let i = from + 1; i < to; i++) {
        table.querySelectorAll(`[data-col-idx="${i}"]`).forEach(cell => {
            cell.style.display = 'none';
        });
    }
    
    // 把中间第一个隐藏列 (from+1) 变成占位符显示，而不是隐藏
    const placeholderIdx = from + 1;
    const placeholderTh = table.querySelector(`.header-cols [data-col-idx="${placeholderIdx}"]`);
    if (placeholderTh) {
        placeholderTh.style.display = ''; // 显示出来作为占位
        placeholderTh._originalHTML = placeholderTh.innerHTML;
        placeholderTh._originalClass = placeholderTh.className;
        placeholderTh.className = 'collapse-placeholder';
        placeholderTh.innerHTML = `<span class="collapse-tag">${hiddenCount} 列<br><small>点击展开</small></span>`;
        placeholderTh.dataset.colFrom = from;
        placeholderTh.dataset.colTo = to;
        placeholderTh.dataset.placeholderIdx = placeholderIdx;
        placeholderTh.title = `点击展开 ${hiddenCount} 列`;
        placeholderTh.onclick = () => expandColumns(from, to);
    }
    
    // tbody 中也把 from+1 列显示为占位窄条
    table.querySelectorAll(`tbody [data-col-idx="${placeholderIdx}"]`).forEach(td => {
        td.style.display = '';
        if (!td._originalHTML) {
            td._originalHTML = td.innerHTML;
            td._originalClass = td.className;
        }
        td.className = 'collapse-placeholder-cell';
        td.innerHTML = '';
    });
    
    updateCollapseStatus();
}

function expandColumns(from, to) {
    const table = document.getElementById('result-table');
    if (!table) return;
    
    const placeholderIdx = from + 1;
    
    // 恢复所有隐藏的列
    for (let i = from + 1; i < to; i++) {
        table.querySelectorAll(`[data-col-idx="${i}"]`).forEach(cell => {
            cell.style.display = '';
        });
    }
    
    // 恢复占位符列表头
    const placeholderTh = table.querySelector(`.header-cols [data-col-idx="${placeholderIdx}"]`);
    if (placeholderTh && placeholderTh._originalHTML !== undefined) {
        placeholderTh.innerHTML = placeholderTh._originalHTML;
        placeholderTh.className = placeholderTh._originalClass || '';
        placeholderTh.onclick = null;
        placeholderTh.title = '';
        delete placeholderTh._originalHTML;
        delete placeholderTh._originalClass;
        delete placeholderTh.dataset.colFrom;
        delete placeholderTh.dataset.colTo;
        delete placeholderTh.dataset.placeholderIdx;
    }
    
    // 恢复占位符列 tbody 单元格
    table.querySelectorAll(`tbody [data-col-idx="${placeholderIdx}"]`).forEach(td => {
        if (td._originalHTML !== undefined) {
            td.innerHTML = td._originalHTML;
            td.className = td._originalClass || '';
            delete td._originalHTML;
            delete td._originalClass;
        }
    });
    
    updateCollapseStatus();
    
    // 滚动定位到展开的列位置
    setTimeout(() => {
        const targetTh = table.querySelector(`.header-cols [data-col-idx="${from}"]`);
        if (targetTh) {
            targetTh.scrollIntoView({ behavior: 'smooth', block: 'nearest', inline: 'start' });
        }
    }, 50);
}

function updateCollapseStatus() {
    const table = document.getElementById('result-table');
    const btnShowAll = document.getElementById('btn-show-all');
    const hiddenCountEl = document.getElementById('hidden-count');
    
    if (!table) return;
    
    const collapsedCount = table.querySelectorAll('.header-cols .collapse-placeholder').length;
    const hiddenCells = table.querySelectorAll('thead .header-cols [data-col-idx][style*="display: none"]').length;
    
    if (btnShowAll) {
        btnShowAll.style.display = (collapsedCount > 0 || hiddenCells > 0) ? '' : 'none';
    }
    
    if (hiddenCountEl) {
        const totalHidden = collapsedCount + hiddenCells;
        hiddenCountEl.textContent = totalHidden > 0 ? `已隐藏/折叠 ${totalHidden} 列` : '';
    }
    
    // 更新分组表头 colspan
    updateGroupColspan(table);
    
    // "展开全部"按钮逻辑
    if (btnShowAll) {
        btnShowAll.onclick = () => {
            // 展开所有折叠
            table.querySelectorAll('.header-cols .collapse-placeholder').forEach(ph => {
                const from = parseInt(ph.dataset.colFrom);
                const to = parseInt(ph.dataset.colTo);
                expandColumns(from, to);
            });
            // 恢复右键隐藏的列和行
            table.querySelectorAll('[data-col-idx]').forEach(cell => cell.style.display = '');
            table.querySelectorAll('tbody tr[data-row-idx]').forEach(tr => tr.style.display = '');
            updateCollapseStatus();
        };
    }
}

/**
 * 更新分组表头的 colspan，使其只覆盖可见的列
 */
function updateGroupColspan(table) {
    const headerGroupRow = table.querySelector('.header-group');
    const headerColsRow = table.querySelector('.header-cols');
    if (!headerGroupRow || !headerColsRow) return;
    
    // 获取第二行中每个 th 的可见性
    const allThs = Array.from(headerColsRow.querySelectorAll('th[data-col-idx]'));
    
    // 分组表头中除 ID 列外的 th
    const groupThs = Array.from(headerGroupRow.querySelectorAll('th')).filter(th => !th.classList.contains('th-id'));
    
    let colStart = 0; // allThs 中的起始索引
    groupThs.forEach(groupTh => {
        const originalSpan = parseInt(groupTh.getAttribute('data-original-colspan') || groupTh.colSpan);
        if (!groupTh.getAttribute('data-original-colspan')) {
            groupTh.setAttribute('data-original-colspan', String(originalSpan));
        }
        
        // 统计该分组对应范围内可见的列数
        let visibleCount = 0;
        for (let i = colStart; i < colStart + originalSpan && i < allThs.length; i++) {
            const th = allThs[i];
            if (th.style.display !== 'none') {
                visibleCount++;
            }
        }
        
        if (visibleCount === 0) {
            groupTh.style.display = 'none';
        } else {
            groupTh.style.display = '';
            groupTh.colSpan = visibleCount;
        }
        
        colStart += originalSpan;
    });
}

/**
 * 初始化右键菜单：隐藏/显示行列
 */
function initContextMenu() {
    const table = document.getElementById('result-table');
    const menu = document.getElementById('ctx-menu');
    const btnShowAll = document.getElementById('btn-show-all');
    const hiddenCountEl = document.getElementById('hidden-count');
    if (!table || !menu) return;
    
    const hiddenCols = new Set();
    const hiddenRows = new Set();
    let targetColIdx = null;
    let targetRowIdx = null;
    
    // 移除旧的事件监听（避免重复绑定）
    const newTable = table.cloneNode(true);
    table.parentNode.replaceChild(newTable, table);
    
    // 右键打开菜单
    newTable.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        e.stopPropagation();
        
        const cell = e.target.closest('th, td');
        if (!cell) return;
        const tr = cell.closest('tr');
        
        targetColIdx = cell.dataset.colIdx !== undefined ? parseInt(cell.dataset.colIdx) : null;
        targetRowIdx = tr && tr.dataset.rowIdx !== undefined ? parseInt(tr.dataset.rowIdx) : null;
        
        // 控制菜单项显示
        const hideColItem = menu.querySelector('[data-action="hide-col"]');
        const hideRowItem = menu.querySelector('[data-action="hide-row"]');
        const showAllItem = menu.querySelector('[data-action="show-all"]');
        
        hideColItem.style.display = (targetColIdx !== null && !isNaN(targetColIdx)) ? '' : 'none';
        hideRowItem.style.display = (targetRowIdx !== null && !isNaN(targetRowIdx)) ? '' : 'none';
        showAllItem.style.display = (hiddenCols.size > 0 || hiddenRows.size > 0) ? '' : 'none';
        
        // 定位菜单
        menu.style.display = 'block';
        menu.style.left = e.clientX + 'px';
        menu.style.top = e.clientY + 'px';
        
        // 防止菜单超出屏幕
        const menuRect = menu.getBoundingClientRect();
        if (menuRect.right > window.innerWidth) {
            menu.style.left = (e.clientX - menuRect.width) + 'px';
        }
        if (menuRect.bottom > window.innerHeight) {
            menu.style.top = (e.clientY - menuRect.height) + 'px';
        }
    });
    
    // 点击菜单项
    menu.onclick = (e) => {
        const item = e.target.closest('[data-action]');
        if (!item) return;
        
        const action = item.dataset.action;
        
        if (action === 'hide-col' && targetColIdx !== null) {
            hiddenCols.add(targetColIdx);
            applyVisibility();
        } else if (action === 'hide-row' && targetRowIdx !== null) {
            hiddenRows.add(targetRowIdx);
            applyVisibility();
        } else if (action === 'show-all') {
            hiddenCols.clear();
            hiddenRows.clear();
            applyVisibility();
        }
        
        menu.style.display = 'none';
    };
    
    // 点击其他区域关闭菜单
    document.addEventListener('mousedown', (e) => {
        if (!menu.contains(e.target)) {
            menu.style.display = 'none';
        }
    });
    
    // 工具栏的显示全部按钮
    if (btnShowAll) {
        btnShowAll.onclick = () => {
            hiddenCols.clear();
            hiddenRows.clear();
            applyVisibility();
        };
    }
    
    function applyVisibility() {
        const tbl = document.getElementById('result-table');
        if (!tbl) return;
        
        // 隐藏列
        tbl.querySelectorAll('[data-col-idx]').forEach(cell => {
            const colIdx = parseInt(cell.dataset.colIdx);
            cell.style.display = hiddenCols.has(colIdx) ? 'none' : '';
        });
        
        // 隐藏行
        tbl.querySelectorAll('tbody tr[data-row-idx]').forEach(tr => {
            const rowIdx = parseInt(tr.dataset.rowIdx);
            tr.style.display = hiddenRows.has(rowIdx) ? 'none' : '';
        });
        
        // 更新分组表头 colspan
        updateGroupHeaderColspan(tbl);
        
        // 更新计数显示
        const totalHidden = hiddenCols.size + hiddenRows.size;
        if (btnShowAll) btnShowAll.style.display = totalHidden > 0 ? '' : 'none';
        if (hiddenCountEl) {
            hiddenCountEl.textContent = totalHidden > 0 ? `已隐藏 ${hiddenCols.size} 列、${hiddenRows.size} 行` : '';
        }
    }
    
    function updateGroupHeaderColspan(tbl) {
        const headerGroupRow = tbl.querySelector('.header-group');
        if (!headerGroupRow) return;
        
        const groupThs = Array.from(headerGroupRow.querySelectorAll('th')).filter(th => !th.classList.contains('th-id'));
        
        let colStart = 1;
        groupThs.forEach(groupTh => {
            const originalSpan = parseInt(groupTh.getAttribute('data-original-colspan') || groupTh.colSpan);
            if (!groupTh.getAttribute('data-original-colspan')) {
                groupTh.setAttribute('data-original-colspan', groupTh.colSpan);
            }
            
            let visibleCount = 0;
            for (let i = colStart; i < colStart + originalSpan; i++) {
                if (!hiddenCols.has(i)) visibleCount++;
            }
            
            if (visibleCount === 0) {
                groupTh.style.display = 'none';
            } else {
                groupTh.style.display = '';
                groupTh.colSpan = visibleCount;
            }
            
            colStart += originalSpan;
        });
    }
}

function escapeHtml(str) {
    const div = document.createElement('div');
    div.textContent = str;
    return div.innerHTML;
}

// ============ 导出功能 ============
$btnExport.addEventListener('click', exportResults);

function exportResults() {
    if (!AppState.lastResults) return;
    
    const results = AppState.lastResults.filter(r => r.found);
    const primaryTable = AppState.lastPrimaryTable;
    const lookupMaps = AppState.lastLookupMaps;
    
    // 和页面一样，只导出有数据的列
    const primaryColHasData = {};
    results.forEach(r => {
        primaryTable.headers.forEach(h => {
            const val = r.primaryData[h];
            if (val !== '' && val !== null && val !== undefined) primaryColHasData[h] = true;
        });
    });
    const primaryVisibleCols = primaryTable.headers.filter(h => primaryColHasData[h]);
    
    const lookupColHasData = {};
    results.forEach(r => {
        r.lookupResults.forEach(lr => {
            if (lr.matchedRow) {
                const lm = lookupMaps.find(l => l.table.name === lr.targetTable);
                if (lm) {
                    lm.table.headers.forEach(h => {
                        const val = lr.matchedRow[h];
                        if (val !== '' && val !== null && val !== undefined) {
                            lookupColHasData[`${lr.targetTable}::${h}`] = true;
                        }
                    });
                }
            }
        });
    });
    const lookupVisibleCols = {};
    lookupMaps.forEach(({ table }) => {
        lookupVisibleCols[table.name] = table.headers.filter(h => lookupColHasData[`${table.name}::${h}`]);
    });
    
    // 构建表头（两行：分组行 + 列名行）
    const headerRow1 = [''];  // 分组行
    const headerRow2 = ['筛选ID']; // 列名行
    
    // 主表列
    primaryVisibleCols.forEach((h, i) => {
        headerRow1.push(i === 0 ? `主表: ${primaryTable.name}` : '');
        headerRow2.push(h);
    });
    
    // 关联表列
    lookupMaps.forEach(({ table }) => {
        const visCols = lookupVisibleCols[table.name];
        visCols.forEach((h, i) => {
            headerRow1.push(i === 0 ? `关联表: ${table.name}` : '');
            headerRow2.push(h);
        });
    });
    
    // 标注列
    headerRow1.push('');
    headerRow2.push('匹配来源列');
    
    // 构建数据行
    const dataRows = [];
    
    results.forEach(result => {
        const lookupHitsPerTable = {};
        lookupMaps.forEach(({ table }) => {
            lookupHitsPerTable[table.name] = [];
        });
        result.lookupResults.forEach(lr => {
            lookupHitsPerTable[lr.targetTable].push(lr);
        });
        
        const maxHits = Math.max(1, ...Object.values(lookupHitsPerTable).map(arr => arr.length));
        
        for (let subRow = 0; subRow < maxHits; subRow++) {
            const row = [];
            
            // 筛选ID（只在第一子行显示，避免重复）
            row.push(subRow === 0 ? result.id : '');
            
            // 主表数据（只在第一子行显示）
            primaryVisibleCols.forEach(h => {
                row.push(subRow === 0 ? (result.primaryData[h] ?? '') : '');
            });
            
            // 关联表数据
            let matchSource = '';
            lookupMaps.forEach(({ table }) => {
                const visCols = lookupVisibleCols[table.name];
                const hits = lookupHitsPerTable[table.name];
                const hit = hits[subRow];
                
                visCols.forEach(h => {
                    if (hit && hit.matchedRow) {
                        row.push(hit.matchedRow[h] ?? '');
                    } else {
                        row.push('');
                    }
                });
                
                if (hit && !matchSource) {
                    matchSource = hit.sourceCol || '';
                }
            });
            
            row.push(matchSource);
            dataRows.push(row);
        }
    });
    
    // 组装完整数据（表头 + 数据）
    const allRows = [headerRow1, headerRow2, ...dataRows];
    
    const ws = XLSX.utils.aoa_to_sheet(allRows);
    
    // 设置列宽自适应
    const colWidths = headerRow2.map((h, i) => {
        let maxLen = String(h).length;
        dataRows.forEach(row => {
            const cellLen = String(row[i] || '').length;
            if (cellLen > maxLen) maxLen = cellLen;
        });
        return { wch: Math.min(Math.max(maxLen + 2, 8), 40) };
    });
    ws['!cols'] = colWidths;
    
    // 合并分组表头的单元格
    const merges = [];
    let mergeStart = null;
    let mergeLabel = null;
    for (let i = 0; i < headerRow1.length; i++) {
        if (headerRow1[i] !== '') {
            // 关闭上一个合并
            if (mergeStart !== null && i - 1 > mergeStart) {
                merges.push({ s: { r: 0, c: mergeStart }, e: { r: 0, c: i - 1 } });
            }
            mergeStart = i;
            mergeLabel = headerRow1[i];
        }
    }
    // 关闭最后一个合并
    if (mergeStart !== null && headerRow1.length - 1 > mergeStart) {
        merges.push({ s: { r: 0, c: mergeStart }, e: { r: 0, c: headerRow1.length - 1 } });
    }
    ws['!merges'] = merges;
    
    // 将数字长度超过11位的设为文本格式，避免科学计数法
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = range.s.r; R <= range.e.r; R++) {
        for (let C = range.s.c; C <= range.e.c; C++) {
            const addr = XLSX.utils.encode_cell({ r: R, c: C });
            const cell = ws[addr];
            if (cell && cell.v !== undefined) {
                const val = String(cell.v);
                // 纯数字且长度>=10，强制为文本
                if (/^\d{10,}$/.test(val)) {
                    cell.t = 's'; // 文本类型
                    cell.v = val;
                }
            }
        }
    }
    
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '对照结果');
    XLSX.writeFile(wb, `对照结果_${new Date().toISOString().slice(0,10)}.xlsx`);
}

// 清除缓存按钮
document.getElementById('btn-clear-cache').addEventListener('click', async () => {
    if (confirm('确定清除所有缓存数据？将回到初始状态。')) {
        await clearCache();
        AppState.tables = [];
        AppState.lookupConfigs = [];
        AppState.primaryTableIdx = 0;
        renderUploadedFiles();
        updateStep1Button();
        goToStep(1);
    }
});

// ============ 缓存机制（IndexedDB，支持大数据） ============
const DB_NAME = 'TableCompareToolDB';
const DB_VERSION = 1;
const STORE_NAME = 'appState';

function openDB() {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open(DB_NAME, DB_VERSION);
        request.onupgradeneeded = (e) => {
            const db = e.target.result;
            if (!db.objectStoreNames.contains(STORE_NAME)) {
                db.createObjectStore(STORE_NAME);
            }
        };
        request.onsuccess = (e) => resolve(e.target.result);
        request.onerror = (e) => reject(e.target.error);
    });
}

async function saveToCache() {
    try {
        const db = await openDB();
        const tx = db.transaction(STORE_NAME, 'readwrite');
        const store = tx.objectStore(STORE_NAME);
        
        const cacheData = {
            tables: AppState.tables,
            primaryTableIdx: AppState.primaryTableIdx,
            lookupConfigs: AppState.lookupConfigs,
            currentStep: AppState.currentStep
        };
        
        store.put(cacheData, 'main');
        
        return new Promise((resolve, reject) => {
            tx.oncomplete = () => { db.close(); resolve(); };
            tx.onerror = (e) => { db.close(); reject(e.target.error); };
        });
    } catch (e) {
        console.warn('缓存保存失败:', e.message || e);
    }
}

async function loadFromCache() {
    try {
        const db = await openDB();
        const tx = db.transaction(STORE_NAME, 'readonly');
        const store = tx.objectStore(STORE_NAME);
        
        return new Promise((resolve, reject) => {
            const request = store.get('main');
            request.onsuccess = () => {
                db.close();
                const cacheData = request.result;
                if (!cacheData || !cacheData.tables || cacheData.tables.length === 0) {
                    resolve(false);
                    return;
                }
                AppState.tables = cacheData.tables;
                AppState.primaryTableIdx = cacheData.primaryTableIdx || 0;
                AppState.lookupConfigs = cacheData.lookupConfigs || [];
                resolve(true);
            };
            request.onerror = () => { db.close(); resolve(false); };
        });
    } catch (e) {
        console.warn('缓存读取失败:', e.message || e);
        return false;
    }
}

async function clearCache() {
    try {
        const db = await openDB();
        const tx = db.transaction(STORE_NAME, 'readwrite');
        const store = tx.objectStore(STORE_NAME);
        store.delete('main');
        return new Promise((resolve) => {
            tx.oncomplete = () => { db.close(); resolve(); };
            tx.onerror = () => { db.close(); resolve(); };
        });
    } catch (e) {
        console.warn('缓存清除失败:', e.message || e);
    }
}

function autosave() {
    saveToCache();
}

// ============ 初始化 ============
(async function init() {
    const hasCache = await loadFromCache();
    
    if (hasCache) {
        renderUploadedFiles();
        updateStep1Button();
        
        const targetStep = AppState.tables.length >= 2 ? 2 : 1;
        goToStep(targetStep);
    } else {
        goToStep(1);
    }
})();
