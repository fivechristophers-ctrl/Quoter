let partsData = {
  Belts: [], Electrical: [], Filters: [], HVAC: [], MegaPress: [],
  Refrigerant: [], Misc: [], Plumbing: [], Kitchen: [], IceMachine: []
};

let config = {
  companyName: '',
  companyAddress: '',
  companyPhone: '',
  companyTagline: '',
  companyLogo: '', // Base64 image
  markup: 1.85,
  enableTiers: true,
  markupTiers: [
    { min: 0, max: 10, markup: 2.50 },     // 0 - $10 -> 250%
    { min: 10.01, max: 50, markup: 2.00 }, // $10.01 - $50 -> 200%
    { min: 50.01, max: 200, markup: 1.75 },// $50.01 - $200 -> 175%
    { min: 200.01, max: 99999, markup: 1.40 } // $200.01+ -> 140%
  ],
  tax: 0.07,
  rates: { tech: 0, crew: 0, twoTechs: 0, nightTech: 0, nightCrew: 0 },
  specialtyCharges: []
};

let activeSpecialties = new Set();
let activeSortBy = 'name';
let activeSortOrder = 'asc';

let customOrderItems = [];
let quotes = [];
let userTemplates = {};
let currentCategory = 'Belts';
let searchFilter = '';
let rawMatrix = [];
let activeHeaderRowIdx = 0;

// APP ALERT (Native Toast Fallback)
function appAlert(message) {
  if (window.AndroidPrint && typeof window.AndroidPrint.showToast === 'function') {
    window.AndroidPrint.showToast(message);
  } else {
    // Only used on desktop/browser. Native app will always use Toast
    console.log("App Alert:", message);
  }
}

// PROMPT OVERRIDE (Re-routes native JS prompt through Android layer if available)
function appPrompt(message, defaultValue, callback) {
  if (window.AndroidPrint && typeof window.AndroidPrint.showPrompt === 'function') {
    // Generate a unique ID for this callback
    const callbackId = 'cb_' + Date.now();
    window[callbackId] = function(result) {
      delete window[callbackId];
      callback(result);
    };
    window.AndroidPrint.showPrompt(message, defaultValue || "", callbackId);
  } else {
    const result = prompt(message, defaultValue);
    callback(result);
  }
}

// CONFIRM OVERRIDE (Re-routes native JS confirm through Android layer if available)
function appConfirm(message, callback) {
  if (window.AndroidPrint && typeof window.AndroidPrint.showConfirm === 'function') {
    const callbackId = 'cb_' + Date.now();
    window[callbackId] = function(result) {
      delete window[callbackId];
      callback(result === 'true' || result === true);
    };
    window.AndroidPrint.showConfirm(message, callbackId);
  } else {
    const result = confirm(message);
    callback(result);
  }
}

// MARKUP TIER CALCULATION ENGINE
function getMarkupForPrice(price) {
  const baseCost = parseFloat(price) || 0;
  if (config.enableTiers && Array.isArray(config.markupTiers) && config.markupTiers.length > 0) {
    const matchingTier = config.markupTiers.find(tier => baseCost >= tier.min && baseCost <= tier.max);
    if (matchingTier) {
      return matchingTier.markup;
    }
  }
  return config.markup || 1.85;
}

function openModal(id) {
  const el = document.getElementById(id);
  if (el) {
    el.classList.add('active');
    if (id === 'templateModal') onTemplateCategoryChange();
    if (id === 'settingsModal') populateSettingsInputs();
  }
}

function closeModal(id) {
  const el = document.getElementById(id);
  if (el) el.classList.remove('active');
}

// ANDROID BACK BUTTON HANDLER (Returns true if back press was handled by closing sub-menu/modal)
window.handleAndroidBack = function() {
  const catalogMapper = document.getElementById('catalogMapperModal');
  if (catalogMapper && catalogMapper.classList.contains('active')) {
    catalogMapper.classList.remove('active');
    const settingsModal = document.getElementById('settingsModal');
    if (settingsModal) {
      settingsModal.classList.add('active');
    }
    return true;
  }

  const activeModals = document.querySelectorAll('.modal.active');
  if (activeModals.length > 0) {
    activeModals.forEach(modal => modal.classList.remove('active'));
    return true;
  }

  return false;
};

function openSettings() { openModal('settingsModal'); }
function openStockReqModal() { renderStockReqTable(); openModal('stockReqModal'); }
function openOrderReqModal() { renderOrderReqTable(); openModal('orderReqModal'); }
function openTemplateModal() { openModal('templateModal'); }

function detectCategory(itemId) {
  if (!itemId) return 'Misc';
  const id = itemId.trim().toUpperCase();
  if (id.startsWith('MP')) return 'MegaPress';
  if (id.startsWith('M')) return 'Misc';
  if (id.startsWith('B')) return 'Belts';
  if (id.startsWith('E')) return 'Electrical';
  if (id.startsWith('F')) return 'Filters';
  if (id.startsWith('H')) return 'HVAC';
  if (id.startsWith('R') || id.startsWith('RG')) return 'Refrigerant';
  if (id.startsWith('P') || id.startsWith('PF')) return 'Plumbing';
  if (id.startsWith('K')) return 'Kitchen';
  if (id.startsWith('I')) return 'IceMachine';
  return 'Misc';
}

function handleCatalogFileSelect(evt) {
  const file = evt.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      rawMatrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
      rawMatrix = rawMatrix.map(row => row.map(cell => String(cell != null ? cell : '').trim()));
      if (rawMatrix.length === 0) { appAlert('Selected file is empty.'); return; }
      openCatalogMapper();
    } catch(err) {
      appAlert('Error parsing file: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function openCatalogMapper() {
  activeHeaderRowIdx = autoDetectHeaderRow(rawMatrix);
  document.getElementById('headerRowInput').value = activeHeaderRowIdx + 1;
  document.getElementById('headerDetectStatus').textContent = `Auto-detected Row ${activeHeaderRowIdx + 1}`;
  renderRawPreviewTable();
  populateColumnMappingDropdowns();
  updateLiveMappingPreview();
  closeModal('settingsModal');
  openModal('catalogMapperModal');
}

function closeCatalogMapper() {
  closeModal('catalogMapperModal');
  document.getElementById('catalogFileInput').value = '';
}

function autoDetectHeaderRow(matrix) {
  let bestIdx = 0;
  let maxScore = 0;
  const keywords = ['id', 'sku', 'description', 'desription', 'part', 'cost', 'price', 'on hand', 'qty', 'unit'];
  for (let r = 0; r < Math.min(30, matrix.length); r++) {
    const row = matrix[r];
    let score = 0;
    for (let c = 0; c < row.length; c++) {
      const val = row[c].toLowerCase();
      if (keywords.some(kw => val.includes(kw))) score++;
    }
    if (score > maxScore) { maxScore = score; bestIdx = r; }
  }
  return bestIdx;
}

function renderRawPreviewTable() {
  const table = document.getElementById('rawPreviewTable');
  let html = '';
  const displayLimit = Math.min(20, rawMatrix.length);
  for (let r = 0; r < displayLimit; r++) {
    const isSelected = (r === activeHeaderRowIdx);
    html += `<tr class="${isSelected ? 'selected-header' : ''}" onclick="setHeaderRow(${r})">`;
    html += `<td style="font-weight:bold; background:#eee; width:40px;">Row ${r+1}</td>`;
    for (let c = 0; c < Math.min(12, rawMatrix[r].length); c++) {
      html += `<td>${rawMatrix[r][c] || ''}</td>`;
    }
    html += '</tr>';
  }
  table.innerHTML = html;
}

function setHeaderRow(r) {
  activeHeaderRowIdx = r;
  document.getElementById('headerRowInput').value = r + 1;
  document.getElementById('headerDetectStatus').textContent = `Selected Row ${r + 1}`;
  renderRawPreviewTable();
  populateColumnMappingDropdowns();
  updateLiveMappingPreview();
}

function onHeaderRowInputChange(val) {
  const rowIdx = (parseInt(val, 10) || 1) - 1;
  if (rowIdx >= 0 && rowIdx < rawMatrix.length) {
    activeHeaderRowIdx = rowIdx;
    document.getElementById('headerDetectStatus').textContent = `Selected Row ${rowIdx + 1}`;
    renderRawPreviewTable();
    populateColumnMappingDropdowns();
    updateLiveMappingPreview();
  }
}

function populateColumnMappingDropdowns() {
  const headerRow = rawMatrix[activeHeaderRowIdx] || [];
  let optionsHtml = '<option value="-1">-- None / Skip --</option>';
  for (let c = 0; c < headerRow.length; c++) {
    const label = headerRow[c] ? `Col ${c+1}: ${headerRow[c]}` : `Col ${c+1}: (Blank)`;
    optionsHtml += `<option value="${c}">${label}</option>`;
  }
  ['mapItemId', 'mapPartName', 'mapPartNum', 'mapUnitCost', 'mapQty'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.innerHTML = optionsHtml;
  });
}

function updateLiveMappingPreview() {
  const colId = parseInt(document.getElementById('mapItemId').value, 10);
  const colName = parseInt(document.getElementById('mapPartName').value, 10);
  const colPartNum = parseInt(document.getElementById('mapPartNum').value, 10);
  const colCost = parseInt(document.getElementById('mapUnitCost').value, 10);
  const colQty = parseInt(document.getElementById('mapQty').value, 10);
  const tbody = document.getElementById('mappedPreviewBody');
  let html = '', count = 0;
  for (let r = activeHeaderRowIdx + 1; r < rawMatrix.length; r++) {
    const row = rawMatrix[r];
    const itemVal = colId >= 0 ? (row[colId] || '') : '';
    const nameVal = colName >= 0 ? (row[colName] || '') : '';
    if (!itemVal && !nameVal) continue;
    const partNumVal = colPartNum >= 0 ? (row[colPartNum] || '') : '';
    const costVal = colCost >= 0 ? (parseFloat(String(row[colCost]).replace(/[^0-9.]/g, '')) || 0) : 0;
    const qtyVal = colQty >= 0 ? (parseFloat(String(row[colQty]).replace(/[^0-9.]/g, '')) || 0) : 0;
    html += `<tr><td>${itemVal || 'N/A'}</td><td>${nameVal || 'N/A'}</td><td>${partNumVal || 'N/A'}</td><td>$${costVal.toFixed(2)}</td><td>${qtyVal}</td></tr>`;
    count++;
    if (count >= 5) break;
  }
  tbody.innerHTML = html || '<tr><td colspan="5" style="text-align:center; color:#777;">No data rows found.</td></tr>';
}

async function executeCatalogImport() {
  const colId = parseInt(document.getElementById('mapItemId').value, 10);
  const colName = parseInt(document.getElementById('mapPartName').value, 10);
  const colPartNum = parseInt(document.getElementById('mapPartNum').value, 10);
  const colCost = parseInt(document.getElementById('mapUnitCost').value, 10);
  const colQty = parseInt(document.getElementById('mapQty').value, 10);
  if (colId < 0 && colName < 0) { appAlert('Please map at least Item ID or Part Description.'); return; }
  Object.keys(partsData).forEach(cat => partsData[cat] = []);
  let importedCount = 0;
  for (let r = activeHeaderRowIdx + 1; r < rawMatrix.length; r++) {
    const row = rawMatrix[r];
    const itemId = colId >= 0 ? (row[colId] || '').trim() : '';
    const partName = colName >= 0 ? (row[colName] || '').trim() : '';
    if (!itemId && !partName) continue;
    if (itemId.toLowerCase() === 'id' || partName.toLowerCase() === 'description') continue;
    const partId = colPartNum >= 0 ? (row[colPartNum] || '').trim() : '';
    const costStr = colCost >= 0 ? String(row[colCost]).replace(/[^0-9.]/g, '') : '0';
    const qtyStr = colQty >= 0 ? String(row[colQty]).replace(/[^0-9.]/g, '') : '0';
    const parsed = {
      uid: 'uid_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5),
      id: itemId || ('ITEM-' + (importedCount + 1)),
      name: partName || 'Unspecified Part',
      partId: partId || itemId || '',
      price: parseFloat(costStr) || 0,
      onHand: parseFloat(qtyStr) || 0,
      qty: 0
    };
    const cat = detectCategory(parsed.id);
    partsData[cat].push(parsed);
    importedCount++;
  }

  await dbSetState('deatonsPartsData', partsData);
  showCategory('Belts');
  calculateTotals();
  closeCatalogMapper();
  appAlert(`Inventory catalog imported! Loaded ${importedCount} items.`);
}

async function initializeAppStorage() {
  try {
    const savedParts = await dbGetState('deatonsPartsData');
    if (savedParts) {
      partsData = savedParts;
      Object.keys(partsData).forEach(cat => {
        (partsData[cat] || []).forEach(item => {
          item.qty = 0;
          if (!item.uid) item.uid = 'uid_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5);
        });
      });
      const totalCount = Object.values(partsData).reduce((s, a) => s + a.length, 0);
      const statusEl = document.getElementById('masterLoadStatus');
      if (statusEl) statusEl.textContent = 'Loaded ' + totalCount + ' parts (IndexedDB)';
    } else {
      document.getElementById('masterLoadStatus').textContent = 'No catalog loaded';
    }

    const savedSortBy = await dbGetState('deatonsPartSortBy');
    const savedSortOrder = await dbGetState('deatonsPartSortOrder');
    if (savedSortBy) {
      activeSortBy = savedSortBy;
      document.getElementById('partSortBy').value = savedSortBy;
    }
    if (savedSortOrder) {
      activeSortOrder = savedSortOrder;
      document.getElementById('partSortOrder').value = savedSortOrder;
    }

    await loadSettings();
    await loadTemplates();
    await loadQuotes();
    renderPartsTable();
  } catch(err) {
    console.error("IndexedDB initialization error:", err);
  }
}

async function loadSettings() {
  const savedConfig = await dbGetState('deatonsConfig');
  if (savedConfig) {
    config = Object.assign(config, savedConfig);
  } else {
    // First time opening app: prompt setup & open settings
    setTimeout(() => {
      openSettings();
      appAlert("Welcome! Please configure your company details and prices, or import a company configuration file.");
    }, 500);
  }

  if (!config.specialtyCharges) {
    config.specialtyCharges = [];
  }

  updateSettingDisplays();
}

function updateSettingDisplays() {
  const setIf = (id, text) => { if (document.getElementById(id)) document.getElementById(id).textContent = text; };
  setIf('taxRateDisplay', (config.tax * 100).toFixed(1));
  setIf('headerCompanyName', config.companyName || 'Quoting System');
  setIf('headerCompanyTagline', config.companyTagline || '');

  const logoEl = document.getElementById('headerLogo');
  if (logoEl) {
    if (config.companyLogo) {
      logoEl.src = config.companyLogo;
      logoEl.style.display = 'block';
    } else {
      logoEl.style.display = 'none';
      logoEl.src = '';
    }
  }

  renderSpecialtyToggles();
}

function renderSpecialtyToggles() {
  const container = document.getElementById('specialtyTogglesContainer');
  if (!container) return;

  container.innerHTML = config.specialtyCharges.map(charge => {
    const isActive = activeSpecialties.has(charge.id) ? 'active' : '';
    const displayVal = isActive ? 'Yes' : 'No';
    return `<button id="toggle_${charge.id}" class="toggle-btn ${isActive}" onclick="toggleSpecialty('${charge.id}')">
              ${charge.name} ($${charge.price}): <span id="disp_${charge.id}">${displayVal}</span>
            </button>`;
  }).join('');
}

function toggleSpecialty(id) {
  if (activeSpecialties.has(id)) {
    activeSpecialties.delete(id);
  } else {
    activeSpecialties.add(id);
  }
  renderSpecialtyToggles();
  calculateTotals();
}

function populateSettingsInputs() {
  const setVal = (id, val) => { if(document.getElementById(id)) document.getElementById(id).value = val; };
  setVal('settingCompanyName', config.companyName || '');
  setVal('settingCompanyAddress', config.companyAddress || '');
  setVal('settingCompanyPhone', config.companyPhone || '');
  setVal('settingCompanyTagline', config.companyTagline || '');

  const preview = document.getElementById('logoPreview');
  if (preview) {
    if (config.companyLogo) {
      preview.src = config.companyLogo;
      preview.style.display = 'block';
    } else {
      preview.src = '';
      preview.style.display = 'none';
    }
  }

  document.getElementById('settingMarkup').value = (config.markup * 100).toFixed(0);
  document.getElementById('enableMarkupTiers').checked = !!config.enableTiers;
  document.getElementById('settingTax').value = (config.tax * 100).toFixed(1);

  document.getElementById('settingTechRate').value = config.rates.tech || '';
  document.getElementById('settingCrewRate').value = config.rates.crew || '';
  document.getElementById('setting2TechRate').value = config.rates.twoTechs || '';
  document.getElementById('settingNightTech').value = config.rates.nightTech || '';
  document.getElementById('settingNightCrew').value = config.rates.nightCrew || '';

  renderMarkupTierTable();
  toggleMarkupTierUI();
  renderSpecialtySettingsTable();
}

function handleLogoUpload(evt) {
  const file = evt.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(e) {
    config.companyLogo = e.target.result;
    const preview = document.getElementById('logoPreview');
    if (preview) {
      preview.src = config.companyLogo;
      preview.style.display = 'block';
    }
  };
  reader.readAsDataURL(file);
}

function clearLogo() {
  config.companyLogo = '';
  document.getElementById('settingCompanyLogo').value = '';
  const preview = document.getElementById('logoPreview');
  if (preview) {
    preview.style.display = 'none';
    preview.src = '';
  }
}

function renderSpecialtySettingsTable() {
  const tbody = document.getElementById('specialtySettingsTableBody');
  if (!tbody) return;

  if (!config.specialtyCharges || config.specialtyCharges.length === 0) {
    tbody.innerHTML = '<tr><td colspan="3" style="text-align:center; color:#777;">No specialty charges defined.</td></tr>';
    return;
  }

  tbody.innerHTML = config.specialtyCharges.map((charge, idx) => `
    <tr>
      <td><input type="text" value="${charge.name}" onchange="updateSpecialtyChargeValue(${idx}, 'name', this.value)" style="padding:4px; width:100%;"></td>
      <td><input type="number" value="${charge.price}" step="0.01" min="0" onchange="updateSpecialtyChargeValue(${idx}, 'price', this.value)" style="padding:4px; width:100%;"></td>
      <td style="text-align:center;"><button type="button" class="btn-secondary" style="background:#dc3545; padding:2px 8px; border:none;" onclick="deleteSpecialtyChargeRow(${idx})">X</button></td>
    </tr>
  `).join('');
}

function updateSpecialtyChargeValue(idx, field, val) {
  if (!config.specialtyCharges[idx]) return;
  if (field === 'price') {
    config.specialtyCharges[idx][field] = parseFloat(val) || 0;
  } else {
    config.specialtyCharges[idx][field] = val;
  }
}

function addSpecialtyChargeRow() {
  if (!config.specialtyCharges) config.specialtyCharges = [];
  config.specialtyCharges.push({
    id: 'spec_' + Date.now(),
    name: 'New Charge',
    price: 0
  });
  renderSpecialtySettingsTable();
}

function deleteSpecialtyChargeRow(idx) {
  appConfirm("Delete this specialty charge?", (confirmed) => {
    if (confirmed) {
      config.specialtyCharges.splice(idx, 1);
      renderSpecialtySettingsTable();
    }
  });
}

function renderMarkupTierTable() {
  const tbody = document.getElementById('markupTiersTableBody');
  if (!tbody) return;

  if (!config.markupTiers || config.markupTiers.length === 0) {
    tbody.innerHTML = '<tr><td colspan="4" style="text-align:center; color:#777;">No tiers defined. Add one below.</td></tr>';
    return;
  }

  tbody.innerHTML = config.markupTiers.map((tier, idx) => `
    <tr>
      <td><input type="number" value="${tier.min}" step="0.01" min="0" onchange="updateTierValue(${idx}, 'min', this.value)" style="padding:4px; width:100%;"></td>
      <td><input type="number" value="${tier.max}" step="0.01" min="0" onchange="updateTierValue(${idx}, 'max', this.value)" style="padding:4px; width:100%;"></td>
      <td><input type="number" value="${(tier.markup * 100).toFixed(0)}" step="1" min="0" onchange="updateTierValue(${idx}, 'markup', this.value)" style="padding:4px; width:100%;"></td>
      <td style="text-align:center;"><button type="button" class="btn-secondary" style="background:#dc3545; padding:2px 8px; border:none;" onclick="deleteMarkupTierRow(${idx})">X</button></td>
    </tr>
  `).join('');
}

function toggleMarkupTierUI() {
  const isEnabled = document.getElementById('enableMarkupTiers').checked;
  const wrapper = document.getElementById('markupTiersWrapper');
  if (wrapper) wrapper.style.opacity = isEnabled ? '1' : '0.5';
}

function updateTierValue(idx, field, val) {
  if (!config.markupTiers[idx]) return;
  const parsed = parseFloat(val) || 0;
  if (field === 'markup') {
    config.markupTiers[idx][field] = parsed / 100;
  } else {
    config.markupTiers[idx][field] = parsed;
  }
}

function addMarkupTierRow() {
  if (!config.markupTiers) config.markupTiers = [];
  config.markupTiers.push({ min: 0, max: 100, markup: 1.85 });
  renderMarkupTierTable();
}

function deleteMarkupTierRow(idx) {
  config.markupTiers.splice(idx, 1);
  renderMarkupTierTable();
}

async function saveSettings() {
  const getVal = (id) => document.getElementById(id) ? document.getElementById(id).value : '';
  config.companyName = getVal('settingCompanyName');
  config.companyAddress = getVal('settingCompanyAddress');
  config.companyPhone = getVal('settingCompanyPhone');
  config.companyTagline = getVal('settingCompanyTagline');

  config.markup = parseFloat(document.getElementById('settingMarkup').value) / 100 || 1.85;
  config.enableTiers = document.getElementById('enableMarkupTiers').checked;
  config.tax = parseFloat(document.getElementById('settingTax').value) / 100 || 0.07;

  config.rates.tech = parseFloat(document.getElementById('settingTechRate').value) || 0;
  config.rates.crew = parseFloat(document.getElementById('settingCrewRate').value) || 0;
  config.rates.twoTechs = parseFloat(document.getElementById('setting2TechRate').value) || 0;
  config.rates.nightTech = parseFloat(document.getElementById('settingNightTech').value) || 0;
  config.rates.nightCrew = parseFloat(document.getElementById('settingNightCrew').value) || 0;

  await dbSetState('deatonsConfig', config);
  updateSettingDisplays();
  renderPartsTable();
  calculateTotals();
  closeModal('settingsModal');
  appAlert('Settings have been updated.');
}

function exportCompanyConfig() {
  const getVal = (id) => document.getElementById(id) ? document.getElementById(id).value : '';
  if (document.getElementById('settingCompanyName')) {
    config.companyName = getVal('settingCompanyName');
    config.companyAddress = getVal('settingCompanyAddress');
    config.companyPhone = getVal('settingCompanyPhone');
    config.companyTagline = getVal('settingCompanyTagline');
    config.markup = parseFloat(getVal('settingMarkup')) / 100 || 1.85;
    config.enableTiers = document.getElementById('enableMarkupTiers').checked;
    config.tax = parseFloat(getVal('settingTax')) / 100 || 0.07;
    config.rates = {
      tech: parseFloat(getVal('settingTechRate')) || 0,
      crew: parseFloat(getVal('settingCrewRate')) || 0,
      twoTechs: parseFloat(getVal('setting2TechRate')) || 0,
      nightTech: parseFloat(getVal('settingNightTech')) || 0,
      nightCrew: parseFloat(getVal('settingNightCrew')) || 0
    };
  }

  const exportData = {
    type: 'quoter_company_config',
    version: 1,
    timestamp: new Date().toISOString(),
    config: {
      companyName: config.companyName || '',
      companyAddress: config.companyAddress || '',
      companyPhone: config.companyPhone || '',
      companyTagline: config.companyTagline || '',
      companyLogo: config.companyLogo || '',
      markup: config.markup || 1.85,
      enableTiers: !!config.enableTiers,
      markupTiers: config.markupTiers || [],
      tax: config.tax || 0.07,
      rates: config.rates || { tech: 0, crew: 0, twoTechs: 0, nightTech: 0, nightCrew: 0 },
      specialtyCharges: config.specialtyCharges || []
    }
  };

  const jsonStr = JSON.stringify(exportData, null, 2);
  const blob = new Blob([jsonStr], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeName = (config.companyName || 'Company').replace(/[^a-z0-9]/gi, '_');
  a.href = url;
  a.download = `Company_Config_${safeName}.json`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
  appAlert('Company configuration exported successfully!');
}

function importCompanyConfig(evt) {
  const file = evt.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = async function(e) {
    try {
      const data = JSON.parse(e.target.result);
      const importedConfig = data.config || data;

      if (!importedConfig || typeof importedConfig !== 'object') {
        appAlert('Invalid configuration file format.');
        return;
      }

      config = Object.assign(config, importedConfig);
      await dbSetState('deatonsConfig', config);
      updateSettingDisplays();
      populateSettingsInputs();
      renderPartsTable();
      calculateTotals();
      appAlert(`Company configuration imported successfully${config.companyName ? ' for ' + config.companyName : ''}!`);
    } catch(err) {
      appAlert('Error importing configuration file: ' + err.message);
    }
    evt.target.value = '';
  };
  reader.readAsText(file);
}

function showCategory(cat, evt) {
  currentCategory = cat;
  document.querySelectorAll('.part-tab').forEach(t => t.classList.remove('active'));
  const targetBtn = evt ? evt.target : document.querySelector('.part-tab');
  if (targetBtn) targetBtn.classList.add('active');
  renderPartsTable();
}

function filterParts() {
  searchFilter = document.getElementById('partSearch').value.toLowerCase();
  renderPartsTable();
}

async function changePartSort() {
  activeSortBy = document.getElementById('partSortBy').value;
  activeSortOrder = document.getElementById('partSortOrder').value;

  await dbSetState('deatonsPartSortBy', activeSortBy);
  await dbSetState('deatonsPartSortOrder', activeSortOrder);

  renderPartsTable();
}

function renderPartsTable() {
  const items = partsData[currentCategory] || [];
  const terms = searchFilter.trim().split(/\s+/).filter(Boolean);

  // 1. Search Filter
  let filtered = items.filter(item => {
    if (terms.length === 0) return true;
    const fullTarget = (item.name + ' ' + item.id + ' ' + item.partId).toLowerCase();
    return terms.every(term => fullTarget.includes(term));
  });

  // 2. Dynamic Sort Engine
  filtered.sort((a, b) => {
    let valA = a[activeSortBy];
    let valB = b[activeSortBy];

    if (valA == null) valA = '';
    if (valB == null) valB = '';

    let comparison = 0;
    if (typeof valA === 'number' && typeof valB === 'number') {
      comparison = valA - valB;
    } else {
      comparison = String(valA).localeCompare(String(valB), undefined, { numeric: true, sensitivity: 'base' });
    }

    return activeSortOrder === 'desc' ? -comparison : comparison;
  });

  let html = `<div class="parts-wrapper"><table class="part-table">
    <thead>
      <tr>
        <th style="min-width: 140px;">Item SKU</th>
        <th>Part Name (Description)</th>
        <th style="min-width: 140px;">Part ID</th>
        <th style="width:60px;">On Hand</th>
        <th style="width:70px;">Req. Qty</th>
        <th style="width:85px;">Base ($)</th>
        <th style="width:85px;">Marked ($)</th>
        <th style="width:85px;">Total ($)</th>
        <th style="width:60px;">Action</th>
      </tr>
    </thead><tbody>`;

  if (filtered.length === 0) {
    html += `<tr><td colspan="9" style="text-align:center; color:#777; padding:20px;">No parts in this category. Import a catalog in Settings or add items.</td></tr>`;
  } else {
    filtered.forEach((item) => {
      const realIdx = items.indexOf(item);
      const appliedMarkupMultiplier = getMarkupForPrice(item.price);
      const markedUpUnitPrice = (item.price || 0) * appliedMarkupMultiplier;
      const extendedPrice = (item.qty || 0) * markedUpUnitPrice;
      const stockShortage = (item.qty || 0) > (item.onHand || 0);
      const remainingStock = (item.onHand || 0) - (item.qty || 0);
      const isLowStockWarning = !stockShortage && (item.qty > 0) && (remainingStock <= 2);

      let highlightClass = '';
      if (stockShortage) highlightClass = 'style="background:#ffe6e6;"';
      else if (isLowStockWarning) highlightClass = 'style="background:#fff9c4;"';
      else if (item.price === 0) highlightClass = 'style="background:#fff3cd;"';

      html += `<tr ${highlightClass}>
        <td><input type="text" value="${item.id}" style="width:100%; border:none; background:transparent; font-weight:bold;" onchange="updatePartValue('${currentCategory}', ${realIdx}, 'id', this.value)"></td>
        <td><input type="text" value="${item.name}" style="width:100%; border:none; background:transparent;" onchange="updatePartValue('${currentCategory}', ${realIdx}, 'name', this.value)"></td>
        <td><input type="text" value="${item.partId}" style="width:100%; border:none; background:transparent;" onchange="updatePartValue('${currentCategory}', ${realIdx}, 'partId', this.value)"></td>
        <td><strong>${item.onHand != null ? item.onHand : 0}</strong></td>
        <td><input type="number" value="${item.qty || 0}" min="0" step="1" style="width:60px;" oninput="updatePartValue('${currentCategory}', ${realIdx}, 'qty', this.value)"></td>
        <td><input type="number" value="${item.price || 0}" min="0" step="0.01" style="width:75px;" oninput="updatePartValue('${currentCategory}', ${realIdx}, 'price', this.value)"></td>
        <td id="marked-${currentCategory}-${realIdx}">$${markedUpUnitPrice.toFixed(2)} <small style="color:#777;">(${(appliedMarkupMultiplier * 100).toFixed(0)}%)</small></td>
        <td id="ext-${currentCategory}-${realIdx}">$${extendedPrice.toFixed(2)}</td>
        <td><button class="btn-outline" style="padding:2px 6px; font-size:0.75rem;" onclick="duplicatePartRow('${currentCategory}', ${realIdx})">+ Copy</button></td>
      </tr>`;
    });
  }
  html += '</tbody></table></div>';
  const container = document.getElementById('partsContainer');
  if (container) container.innerHTML = html;
}

async function duplicatePartRow(cat, idx) {
  const original = partsData[cat][idx];
  const copy = {
    uid: 'uid_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5),
    id: original.id,
    name: original.name + ' (Copy)',
    partId: original.partId,
    price: original.price,
    onHand: original.onHand,
    qty: 1
  };
  partsData[cat].splice(idx + 1, 0, copy);
  await dbSetState('deatonsPartsData', partsData);
  renderPartsTable();
  calculateTotals();
}

async function updatePartValue(cat, idx, field, val) {
  if (field === 'qty' || field === 'price') {
    partsData[cat][idx][field] = parseFloat(val) || 0;
  } else {
    partsData[cat][idx][field] = val;
  }
  await dbSetState('deatonsPartsData', partsData);
  if (field === 'price') renderPartsTable();
  calculateTotals();
}

function toggleField(type) {
  const el = document.getElementById(type + 'Toggle');
  if (!el) return;
  el.classList.toggle('active');
  const disp = document.getElementById(type + 'Display');
  if (disp) disp.textContent = el.classList.contains('active') ? 'Yes' : 'No';
  calculateTotals();
}

function getSelectedParts() {
  let selected = [];
  Object.keys(partsData).forEach(cat => {
    (partsData[cat] || []).forEach(item => {
      if ((item.qty || 0) > 0) {
        selected.push({ ...item, category: cat });
      }
    });
  });
  return selected;
}

function renderSelectedPartsSummary() {
  const container = document.getElementById('selectedPartsContainer');
  const countSpan = document.getElementById('selectedPartsCount');
  const selected = getSelectedParts();

  if (countSpan) countSpan.textContent = selected.length;
  if (!container) return;

  if (selected.length === 0) {
    container.innerHTML = '<p style="font-size:0.85rem; color:#777; font-style:italic;">No items selected yet. Choose quantities in the tabs above or load a template.</p>';
    return;
  }

  let html = `<div style="max-height: 220px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px;">
    <table class="part-table">
      <thead>
        <tr>
          <th>Category</th>
          <th>SKU / ID</th>
          <th>Description</th>
          <th>Qty</th>
          <th>Unit Price</th>
          <th>Total</th>
        </tr>
      </thead>
      <tbody>`;

  selected.forEach(item => {
    const markupMultiplier = getMarkupForPrice(item.price);
    const unitPrice = (item.price || 0) * markupMultiplier;
    const total = (item.qty || 0) * unitPrice;
    html += `<tr>
      <td><span style="font-size:0.75rem; background:#1a5f7a; color:white; padding:2px 6px; border-radius:3px;">${item.category}</span></td>
      <td><strong>${item.id}</strong></td>
      <td>${item.name}</td>
      <td><strong>${item.qty}</strong></td>
      <td>$${unitPrice.toFixed(2)}</td>
      <td>$${total.toFixed(2)}</td>
    </tr>`;
  });

  html += `</tbody></table></div>`;
  container.innerHTML = html;
}

function calculateTotals() {
  const selected = getSelectedParts();
  let materialsTotal = 0;

  selected.forEach(item => {
    const markupMultiplier = getMarkupForPrice(item.price);
    materialsTotal += (item.qty || 0) * (item.price || 0) * markupMultiplier;
  });

  let vehicleCharge = 0;
  activeSpecialties.forEach(id => {
    const chargeItem = config.specialtyCharges.find(c => c.id === id);
    if (chargeItem) {
      vehicleCharge += chargeItem.price;
    }
  });

  const crewSelect = document.getElementById('crewType');
  const crewType = crewSelect ? crewSelect.value : 'Tech';
  const hoursInput = document.getElementById('laborHours');
  const hours = hoursInput ? (parseFloat(hoursInput.value) || 0) : 0;
  let laborRate = 0;
  switch(crewType) {
    case 'Tech': laborRate = config.rates.tech; break;
    case 'Crew': laborRate = config.rates.crew; break;
    case '2 Techs': laborRate = config.rates.twoTechs * 2; break;
    case 'Night Job - Tech': laborRate = config.rates.nightTech; break;
    case 'Night Job - Crew': laborRate = config.rates.nightCrew; break;
  }

  const laborTotal = hours * laborRate;
  const taxTotal = laborTotal * config.tax;
  const grandTotal = materialsTotal + laborTotal + taxTotal + vehicleCharge;

  const setText = (id, text) => {
    const el = document.getElementById(id);
    if (el) el.textContent = text;
  };

  setText('materialsTotal', '$' + materialsTotal.toFixed(2));
  setText('laborTotal', '$' + laborTotal.toFixed(2));
  setText('taxTotal', '$' + taxTotal.toFixed(2));
  setText('vehicleTotal', '$' + vehicleCharge.toFixed(2));
  setText('grandTotal', '$' + grandTotal.toFixed(2));

  renderSelectedPartsSummary();
}

function buildActiveQuoteObject() {
  const safeVal = (id) => document.getElementById(id) ? document.getElementById(id).value : '';

  return {
    id: Date.now(),
    ticketNumber: safeVal('ticketNumber'),
    date: safeVal('quoteDate'),
    customer: {
      name: safeVal('customerName'),
      address: safeVal('customerAddress'),
      phone: safeVal('customerPhone'),
      contact: safeVal('customerContact')
    },
    jobSetup: {
      activeSpecialties: Array.from(activeSpecialties),
      crewType: safeVal('crewType'),
      laborHours: parseFloat(safeVal('laborHours')) || 0
    },
    scopeOfWork: safeVal('scopeOfWork'),
    parts: JSON.parse(JSON.stringify(partsData)),
    totals: {
      materials: parseFloat(document.getElementById('materialsTotal') ? document.getElementById('materialsTotal').textContent.replace('$','') : '0') || 0,
      labor: parseFloat(document.getElementById('laborTotal') ? document.getElementById('laborTotal').textContent.replace('$','') : '0') || 0,
      tax: parseFloat(document.getElementById('taxTotal') ? document.getElementById('taxTotal').textContent.replace('$','') : '0') || 0,
      vehicle: parseFloat(document.getElementById('vehicleTotal') ? document.getElementById('vehicleTotal').textContent.replace('$','') : '0') || 0,
      grand: parseFloat(document.getElementById('grandTotal') ? document.getElementById('grandTotal').textContent.replace('$','') : '0') || 0
    }
  };
}

async function saveQuote() {
  try {
    const quote = buildActiveQuoteObject();
    await dbSaveQuote(quote);
    await loadQuotes();
    appAlert('Quote data saved successfully!');
  } catch (err) {
    console.error(err);
    appAlert('Failed to save quote: ' + err.message);
  }
}

function exportQuoteToFile() {
  const quote = buildActiveQuoteObject();
  const woNum = quote.ticketNumber ? quote.ticketNumber.replace(/[^a-zA-Z0-9_-]/g, '_') : 'Draft';
  const clientName = quote.customer.name ? quote.customer.name.replace(/[^a-zA-Z0-9_-]/g, '_') : 'Quote';

  let defaultFileName = `Quote_${woNum}_${clientName}_${quote.date}.json`;
  appPrompt("Enter a filename to export this quote:", defaultFileName, (fileName) => {
    if (!fileName) return;

    if (!fileName.endsWith('.json')) fileName += '.json';

    const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(quote, null, 2));
    const downloadAnchor = document.createElement('a');
    downloadAnchor.setAttribute("href", dataStr);
    downloadAnchor.setAttribute("download", fileName);
    document.body.appendChild(downloadAnchor);
    downloadAnchor.click();
    downloadAnchor.remove();
  });
}

function importQuoteFromFile(evt) {
  const file = evt.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = async function(e) {
    try {
      const quote = JSON.parse(e.target.result);
      if (!quote || typeof quote !== 'object') throw new Error("Invalid quote format.");

      await loadQuoteIntoApp(quote);
      document.getElementById('quoteFileInput').value = '';
    } catch(err) {
      appAlert("Error importing quote file: " + err.message);
    }
  };
  reader.readAsText(file);
}

async function loadQuotes() {
  quotes = await dbGetAllQuotes();
  renderQuoteList();
}

function renderQuoteList() {
  const list = document.getElementById('quoteList');
  if (!list) return;

  if (quotes.length === 0) {
    list.innerHTML = '<p style="color:#777; font-style:italic; padding: 10px;">No saved quotes yet.</p>';
    return;
  }

  list.innerHTML = quotes.slice().reverse().map(q => `
    <div style="display:flex; justify-content:space-between; align-items:center; background:#fff; padding:10px 14px; border:1px solid #ddd; border-radius:4px; margin-bottom:8px;">
      <div>
        <strong>${q.customer?.name || 'Unnamed Client'}</strong>  WO#: ${q.ticketNumber || 'N/A'}<br>
        <small style="color:#666;">Date: ${q.date} | Grand Total: $${(q.totals?.grand || 0).toFixed(2)}</small>
      </div>
      <div>
        <button class="btn-primary" style="padding:4px 10px; font-size:0.8rem; background:#ffc107; color:#333; border:none;" onclick="loadQuoteIntoAppById(${q.id})">Load</button>
        <button class="btn-secondary" style="padding:4px 10px; font-size:0.8rem; background:#dc3545; border:none;" onclick="deleteQuote(${q.id})">Delete</button>
      </div>
    </div>
  `).join('');
}

function loadQuoteIntoAppById(id) {
  const quote = quotes.find(q => q.id === id);
  if (quote) loadQuoteIntoApp(quote);
}

async function loadQuoteIntoApp(quote) {
  const setSafe = (id, val) => { if(document.getElementById(id)) document.getElementById(id).value = val; };
  setSafe('ticketNumber', quote.ticketNumber || '');
  setSafe('quoteDate', quote.date || new Date().toISOString().split('T')[0]);
  setSafe('customerName', quote.customer?.name || '');
  setSafe('customerAddress', quote.customer?.address || '');
  setSafe('customerPhone', quote.customer?.phone || '');
  setSafe('customerContact', quote.customer?.contact || '');

  const setup = quote.jobSetup || {};

  activeSpecialties.clear();
  if (setup.activeSpecialties) {
    setup.activeSpecialties.forEach(id => activeSpecialties.add(id));
  } else {
    // Migration for older quotes
    if (setup.truck) activeSpecialties.add('truck');
    if (setup.bucket) activeSpecialties.add('bucket');
    if (setup.crane) activeSpecialties.add('crane');
    if (setup.service) activeSpecialties.add('service');
    if (setup.auger) activeSpecialties.add('auger');
    if (setup.camera) activeSpecialties.add('camera');
    if (setup.jetter) activeSpecialties.add('jetter');
    if (setup.proPress) activeSpecialties.add('proPress');
  }

  renderSpecialtyToggles();

  setSafe('crewType', setup.crewType || 'Tech');
  setSafe('laborHours', setup.laborHours || 0);
  setSafe('scopeOfWork', quote.scopeOfWork || '');

  if (quote.parts) {
    partsData = JSON.parse(JSON.stringify(quote.parts));
  }

  await dbSetState('deatonsPartsData', partsData);
  showCategory(currentCategory);
  calculateTotals();
  appAlert('Quote #' + (quote.ticketNumber || quote.id) + ' loaded successfully!');
}

async function deleteQuote(id) {
  appConfirm('Delete this saved quote?', async (confirmed) => {
    if (!confirmed) return;
    await dbDeleteQuote(id);
    await loadQuotes();
  });
}

function newQuote() {
  appConfirm('Start new quote / work order? This will clear active selections.', (confirmed) => {
    if (!confirmed) return;
    const setSafe = (id, val) => { if(document.getElementById(id)) document.getElementById(id).value = val; };
    setSafe('customerName', '');
    setSafe('ticketNumber', '');
    setSafe('customerAddress', '');
    setSafe('customerPhone', '');
    setSafe('customerContact', '');
    setSafe('scopeOfWork', '');
    setSafe('laborHours', '0');
    setSafe('crewType', 'Tech');
    setSafe('quoteDate', new Date().toISOString().split('T')[0]);

    activeSpecialties.clear();
    renderSpecialtyToggles();

    customOrderItems = [];
    Object.keys(partsData).forEach(cat => partsData[cat].forEach(item => item.qty = 0));

    calculateTotals();
    renderPartsTable();
  });
}

// CUSTOMER-FACING CLEAN PDF EXPORT ENGINE
function exportQuotePDF() {
  const safeVal = (id) => document.getElementById(id) ? document.getElementById(id).value : 'N/A';
  const wo = safeVal('ticketNumber');
  const date = safeVal('quoteDate');
  const customer = safeVal('customerName');
  const address = safeVal('customerAddress');
  const phone = safeVal('customerPhone');
  const contact = safeVal('customerContact');
  const scopeRaw = document.getElementById('scopeOfWork') ? document.getElementById('scopeOfWork').value.trim() : '';
  const scope = scopeRaw || 'General mechanical service and installation as requested.';

  const selected = getSelectedParts();

  const getSafeNum = (id) => document.getElementById(id) ? parseFloat(document.getElementById(id).textContent.replace('$','')) : 0;

  const materialsTotal = getSafeNum('materialsTotal');
  const laborTotal = getSafeNum('laborTotal');
  const vehicleTotal = getSafeNum('vehicleTotal');
  const taxTotal = getSafeNum('taxTotal');
  const grandTotal = getSafeNum('grandTotal');

  const activeServices = [];
  activeSpecialties.forEach(id => {
    const item = config.specialtyCharges.find(c => c.id === id);
    if (item) {
      activeServices.push(`${item.name} ($${item.price.toFixed(2)})`);
    }
  });

  const servicesListHtml = activeServices.length > 0    ? activeServices.map(s => `<div style="padding: 6px 0; border-bottom: 1px solid #f0f0f0;"> <strong>${s}</strong></div>`).join('')
    : '<div style="color:#777; font-style:italic;">Standard service rates apply.</div>';

  const partsListHtml = selected.length > 0 ? selected.map(i => {
    const markupMultiplier = getMarkupForPrice(i.price);
    const unitPrice = (i.price || 0) * markupMultiplier;
    const lineTotal = (i.qty || 0) * unitPrice;
    return `
      <div style="display: flex; justify-content: space-between; padding: 8px 0; border-bottom: 1px solid #eee; font-size: 13px;">
        <div style="flex: 2;">
          <strong>${i.name}</strong> <span style="color:#666; font-size:12px;">(Part #: ${i.partId || i.id})</span>
        </div>
        <div style="flex: 1; text-align: center;">Qty: <strong>${i.qty}</strong> @ $${unitPrice.toFixed(2)}</div>
        <div style="flex: 1; text-align: right; font-weight: bold;">$${lineTotal.toFixed(2)}</div>
      </div>`;
  }).join('') : `<div style="padding: 10px 0; color: #777; font-style: italic;">No specific parts required for this quote.</div>`;

  const html = `
    <div style="font-family: Arial, sans-serif; padding: 40px; color: #333; background: #ffffff; max-width: 800px; margin: 0 auto;">

      <!-- Company Header -->
      <div style="display: flex; justify-content: space-between; border-bottom: 3px solid #1a5f7a; padding-bottom: 15px; margin-bottom: 25px;">
        <div style="display: flex; align-items: center; gap: 15px;">
          ${config.companyLogo ? `<img src="${config.companyLogo}" style="max-height: 60px; max-width: 150px; object-fit: contain;" />` : ''}
          <div>
            <h1 style="color: #1a5f7a; margin: 0; font-size: 26px; text-transform: uppercase;">${config.companyName || 'Quoting System'}</h1>
            <p style="margin: 4px 0 0 0; color: #555; font-size: 13px; line-height: 1.4;">
              ${config.companyAddress || ''}<br>
              Phone: ${config.companyPhone || ''} | ${config.companyTagline || ''}
            </p>
          </div>
        </div>
        <div style="text-align: right;">
          <h2 style="margin: 0; color: #1a5f7a; font-size: 22px;">SERVICE QUOTE</h2>
          <p style="margin: 6px 0 0 0; font-size: 14px;">Work Order #: <strong>${wo}</strong></p>
          <p style="margin: 2px 0 0 0; font-size: 13px; color: #555;">Date: ${date}</p>
        </div>
      </div>

      <!-- Customer Summary Box -->
      <div style="background: #f8f9fa; border-left: 4px solid #1a5f7a; padding: 15px 20px; margin-bottom: 25px; border-radius: 4px;">
        <div style="display: flex; justify-content: space-between;">
          <div>
            <span style="font-size: 11px; color: #1a5f7a; font-weight: bold; text-transform: uppercase;">Customer / Prepared For</span>
            <div style="font-size: 16px; font-weight: bold; margin-top: 2px;">${customer}</div>
            <div style="font-size: 13px; color: #555; margin-top: 2px;">Attn: ${contact} | Phone: ${phone}</div>
          </div>
          <div style="text-align: right;">
            <span style="font-size: 11px; color: #1a5f7a; font-weight: bold; text-transform: uppercase;">Job Location</span>
            <div style="font-size: 14px; margin-top: 2px;">${address}</div>
          </div>
        </div>
      </div>

      <!-- Description of Service to be Performed -->
      <div style="margin-bottom: 25px;">
        <h3 style="color: #1a5f7a; font-size: 14px; border-bottom: 1px solid #ddd; padding-bottom: 6px; margin-bottom: 10px; text-transform: uppercase;">Description of Service to be Performed</h3>
        <div style="font-size: 13px; line-height: 1.6; color: #444; background: #fafafa; padding: 12px; border-radius: 4px; border: 1px solid #eee;">
          ${scope}
        </div>
      </div>

      <!-- Service Charges & Equipment Needed -->
      <div style="margin-bottom: 25px;">
        <h3 style="color: #1a5f7a; font-size: 14px; border-bottom: 1px solid #ddd; padding-bottom: 6px; margin-bottom: 10px; text-transform: uppercase;">Service & Specialty Charges</h3>
        <div style="font-size: 13px;">
          ${servicesListHtml}
        </div>
      </div>

      <!-- Parts Needed Summary -->
      <div style="margin-bottom: 25px;">
        <h3 style="color: #1a5f7a; font-size: 14px; border-bottom: 1px solid #ddd; padding-bottom: 6px; margin-bottom: 10px; text-transform: uppercase;">Parts & Materials Needed</h3>
        ${partsListHtml}
      </div>

      <!-- Total Charges Breakdown -->
      <div style="display: flex; justify-content: space-between; margin-bottom: 35px; background: #fafafa; padding: 15px; border-radius: 6px; border: 1px solid #eee;">
        <div style="font-size: 11px; color: #666; max-width: 50%; line-height: 1.4;">
          * Quote is valid for 30 days from date of issue.<br>
          * Price includes standard labor, required materials, and service charges.
        </div>
        <div style="width: 40%; font-size: 13px;">
          <div style="display: flex; justify-content: space-between; padding: 3px 0;"><span>Parts Total:</span><strong>$${materialsTotal.toFixed(2)}</strong></div>
          <div style="display: flex; justify-content: space-between; padding: 3px 0;"><span>Labor Charge:</span><strong>$${laborTotal.toFixed(2)}</strong></div>
          <div style="display: flex; justify-content: space-between; padding: 3px 0;"><span>Service Charges:</span><strong>$${vehicleTotal.toFixed(2)}</strong></div>
          <div style="display: flex; justify-content: space-between; padding: 3px 0;"><span>Estimated Tax:</span><strong>$${taxTotal.toFixed(2)}</strong></div>
          <div style="display: flex; justify-content: space-between; border-top: 2px solid #1a5f7a; margin-top: 6px; padding-top: 6px; font-size: 16px; color: #1a5f7a;">
            <strong>GRAND TOTAL:</strong><strong>$${grandTotal.toFixed(2)}</strong>
          </div>
        </div>
      </div>

      <!-- Customer Authorization Block -->
      <div style="border: 1px solid #1a5f7a; border-radius: 6px; padding: 20px; background: #ffffff; page-break-inside: avoid;">
        <h4 style="margin: 0 0 8px 0; color: #1a5f7a; font-size: 13px; text-transform: uppercase;">Customer Approval & Authorization</h4>
        <p style="margin: 0 0 25px 0; font-size: 11px; color: #555; line-height: 1.4;">
          By signing below, the customer approves this quote and authorizes ${config.companyName || 'the contractor'} to perform the service described above for the grand total listed.
        </p>

        <div style="display: flex; justify-content: space-between; gap: 30px; margin-bottom: 25px;">
          <div style="flex: 2;">
            <div style="border-bottom: 1px solid #333; height: 30px;"></div>
            <div style="font-size: 11px; font-weight: bold; color: #555; margin-top: 5px;">Customer Signature</div>
          </div>
          <div style="flex: 1;">
            <div style="border-bottom: 1px solid #333; height: 30px;"></div>
            <div style="font-size: 11px; font-weight: bold; color: #555; margin-top: 5px;">Date</div>
          </div>
        </div>

        <div>
          <div style="border-bottom: 1px solid #333; height: 25px;"></div>
          <div style="font-size: 11px; font-weight: bold; color: #555; margin-top: 5px;">Printed Name</div>
        </div>
      </div>

    </div>
  `;

  document.getElementById('printable-doc').innerHTML = html;

  document.getElementById('printable-doc').style.display = 'block';
  setTimeout(() => {
    triggerPrint();
    setTimeout(() => {
      document.getElementById('printable-doc').style.display = 'none';
    }, 1000);
  }, 100);
}

function triggerPrint() {
  if (window.AndroidPrint && typeof window.AndroidPrint.printPage === 'function') {
    window.AndroidPrint.printPage();
  } else {
    window.print();
  }
}

function printDocHTML(title, subtitle, tableHeaders, tableRows) {
  const wo = document.getElementById('ticketNumber').value || 'N/A';
  const date = document.getElementById('quoteDate').value;
  const customer = document.getElementById('customerName').value || 'N/A';
  const address = document.getElementById('customerAddress').value || 'N/A';

  const html = `
    <div style="font-family: Arial, sans-serif; padding: 25px; color: #333; background: #ffffff;">
      <table style="width: 100%; border-bottom: 3px solid #1a5f7a; padding-bottom: 12px; margin-bottom: 18px;">
        <tr>
          <td style="vertical-align: top; display: flex; align-items: center; gap: 10px;">
            ${config.companyLogo ? `<img src="${config.companyLogo}" style="max-height: 40px; max-width: 100px; object-fit: contain;" />` : ''}
            <div>
              <h1 style="color: #1a5f7a; margin: 0; font-size: 22px;">${config.companyName || 'Quoting System'}</h1>
              <p style="margin: 3px 0 0 0; color: #555; font-size: 12px;">${config.companyAddress || ''}</p>
            </div>
          </td>
          <td style="text-align: right; vertical-align: top;">
            <h2 style="margin: 0; color: #1a5f7a; font-size: 18px;">${title}</h2>
            <p style="margin: 3px 0 0 0; font-weight: bold; font-size: 13px;">WO#: ${wo}</p>
            <p style="margin: 2px 0 0 0; font-size: 12px; color: #555;">Date: ${date}</p>
          </td>
        </tr>
      </table>

      <table style="width: 100%; background: #f8f9fa; border-radius: 6px; padding: 12px; margin-bottom: 18px; font-size: 12px;">
        <tr>
          <td style="width: 50%;"><strong>Customer:</strong> ${customer}</td>
          <td style="width: 50%;"><strong>Job Location / Address:</strong> ${address}</td>
        </tr>
      </table>

      <h3 style="color: #1a5f7a; font-size: 14px; border-bottom: 1px solid #ddd; padding-bottom: 4px; margin-bottom: 10px;">${subtitle}</h3>
      <table style="width: 100%; border-collapse: collapse; font-size: 12px;">
        <thead>
          <tr style="background: #1a5f7a; color: white;">
            ${tableHeaders.map(h => `<th style="padding: 8px; text-align: left; border: 1px solid #1a5f7a;">${h}</th>`).join('')}
          </tr>
        </thead>
        <tbody>
          ${tableRows}
        </tbody>
      </table>
    </div>
  `;
  document.getElementById('printable-doc').innerHTML = html;

  document.getElementById('printable-doc').style.display = 'block';
  setTimeout(() => {
    triggerPrint();
    setTimeout(() => {
      document.getElementById('printable-doc').style.display = 'none';
    }, 1000);
  }, 100);
}

function printStockReqPDF() {
  const selected = getSelectedParts();
  const stockItems = selected.filter(i => (i.onHand || 0) > 0);
  const rows = stockItems.map(i => `<tr>
    <td style="padding:8px; border:1px solid #ddd;">${i.id}</td>
    <td style="padding:8px; border:1px solid #ddd;">${i.name}</td>
    <td style="padding:8px; border:1px solid #ddd;">${i.partId || 'N/A'}</td>
    <td style="padding:8px; border:1px solid #ddd; text-align:center;"><strong>${i.qty}</strong></td>
    <td style="padding:8px; border:1px solid #ddd; text-align:center;">${i.onHand}</td>
  </tr>`).join('');

  printDocHTML('STOCK REQUISITION', 'Parts to Pull From Inventory', ['SKU / ID', 'Description', 'Part #', 'Req Qty', 'In Stock'], rows || '<tr><td colspan="5" style="text-align:center;">No items.</td></tr>');
}

function printOrderReqPDF() {
  const selected = getSelectedParts();
  const orderAll = document.getElementById('orderAllToggle') ? document.getElementById('orderAllToggle').checked : false;

  let orderItems = [];
  if (orderAll) {
    orderItems = selected;
  } else {
    orderItems = selected.filter(i => i.qty > (i.onHand || 0));
  }

  const rows = orderItems.map(i => {
    const orderQty = orderAll ? i.qty : (i.qty - Math.max(0, i.onHand || 0));
    return `<tr>
      <td style="padding:8px; border:1px solid #ddd;">${i.id}</td>
      <td style="padding:8px; border:1px solid #ddd;">${i.name}</td>
      <td style="padding:8px; border:1px solid #ddd;">${i.partId || 'N/A'}</td>
      <td style="padding:8px; border:1px solid #ddd; text-align:center;"><strong>${orderQty}</strong></td>
    </tr>`;
  }).join('');

  const subtitle = orderAll ? 'Vendor Order (ALL ITEMS)' : 'Vendor Order Required (Shortages Only)';
  printDocHTML('PURCHASE ORDER REQUISITION', subtitle, ['SKU / ID', 'Description', 'Part #', 'Order Qty'], rows || '<tr><td colspan="4" style="text-align:center;">No items to order.</td></tr>');
}

function renderStockReqTable() {
  const selected = getSelectedParts();
  const tbody = document.getElementById('stockReqBody');
  if (!tbody) return;

  tbody.innerHTML = selected.map(i => `
    <tr>
      <td>${i.id}</td>
      <td>${i.name}</td>
      <td>${i.partId}</td>
      <td><strong>${i.qty}</strong></td>
      <td>${i.onHand || 0}</td>
    </tr>
  `).join('') || '<tr><td colspan="5" style="text-align:center; color:#777;">No parts selected.</td></tr>';
}

function renderOrderReqTable() {
  const selected = getSelectedParts();
  const tbody = document.getElementById('orderReqBody');
  if (!tbody) return;

  const orderAll = document.getElementById('orderAllToggle') ? document.getElementById('orderAllToggle').checked : false;

  let orderItems = [];
  if (orderAll) {
    orderItems = selected;
  } else {
    orderItems = selected.filter(i => i.qty > (i.onHand || 0));
  }

  tbody.innerHTML = orderItems.map(i => {
    const orderQty = orderAll ? i.qty : (i.qty - Math.max(0, i.onHand || 0));
    return `
      <tr>
        <td>${i.id}</td>
        <td>${i.name}</td>
        <td>${i.partId}</td>
        <td><strong>${orderQty}</strong></td>
      </tr>
    `;
  }).join('') || '<tr><td colspan="4" style="text-align:center; color:#777;">No items require purchasing.</td></tr>';
}

// ASSEMBLY TEMPLATES ENGINE
async function loadTemplates() {
  const saved = await dbGetState('deatonsUserTemplates');
  if (saved) {
    userTemplates = saved;
  } else {
    userTemplates = {
      "Ice Machine": {
        "Manitowoc 1400 Series": [
          { sku: "M0048", name: "4x4x4' treated lumber", qty: 2, cat: "IceMachine", location: "Warehouse", quoteNum: "N/A", price: 15 },
          { sku: "PL137", name: "3/4 PVC TEES", qty: 1, cat: "IceMachine", location: "Warehouse", quoteNum: "N/A", price: 2.5 }
        ]
      },
      "Water Heater": {},
      "Walk-In Freezer": {},
      "Walk-In Cooler": {}
    };
  }
  populateEquipmentTypeDropdown();
}

function exportTemplatesToFile() {
  if (Object.keys(userTemplates).length === 0) {
    appAlert("No templates available to export.");
    return;
  }

  let defaultFileName = "Assembly_Templates_" + new Date().toISOString().split('T')[0];
  appPrompt("Enter a file name for your saved templates:", defaultFileName, (fileName) => {
    if (!fileName) return;
    if (!fileName.endsWith('.json')) fileName += '.json';

    const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(userTemplates, null, 2));
    const downloadAnchor = document.createElement('a');
    downloadAnchor.setAttribute("href", dataStr);
    downloadAnchor.setAttribute("download", fileName);
    document.body.appendChild(downloadAnchor);
    downloadAnchor.click();
    downloadAnchor.remove();
  });
}

function loadTemplatesFromFile(evt) {
  const file = evt.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = async function(e) {
    try {
      const importedData = JSON.parse(e.target.result);
      if (typeof importedData !== 'object') throw new Error("Invalid template structure.");

      userTemplates = importedData;
      await dbSetState('deatonsUserTemplates', userTemplates);

      populateEquipmentTypeDropdown();
      onTemplateCategoryChange();
      appAlert(`Successfully loaded assembly templates file: ${file.name}`);
    } catch(err) {
      appAlert("Error reading template file: " + err.message);
    }
  };
  reader.readAsText(file);
}

function populateEquipmentTypeDropdown() {
  const select = document.getElementById('templateCategorySelect');
  if (!select) return;

  const currentVal = select.value;
  select.innerHTML = '';

  const types = Object.keys(userTemplates);
  types.forEach(type => {
    const opt = document.createElement('option');
    opt.value = type;
    opt.textContent = type;
    select.appendChild(opt);
  });

  if (types.includes(currentVal)) select.value = currentVal;
}

async function addCustomEquipmentType() {
  const name = prompt("Enter new Equipment Category name (e.g. RTU, Boiler, Walk-In):");
  if (!name) return;

  if (!userTemplates[name]) userTemplates[name] = {};
  await dbSetState('deatonsUserTemplates', userTemplates);

  populateEquipmentTypeDropdown();
  document.getElementById('templateCategorySelect').value = name;
  onTemplateCategoryChange();
}

async function renameEquipmentType() {
  const oldName = document.getElementById('templateCategorySelect').value;
  if (!oldName) { appAlert("Select a Category to rename."); return; }

  const newName = prompt(`Rename Category "${oldName}" to:`, oldName);
  if (!newName || newName === oldName) return;

  if (userTemplates[newName]) {
    appAlert("A category with that name already exists!");
    return;
  }

  userTemplates[newName] = userTemplates[oldName];
  delete userTemplates[oldName];

  await dbSetState('deatonsUserTemplates', userTemplates);
  populateEquipmentTypeDropdown();
  document.getElementById('templateCategorySelect').value = newName;
  onTemplateCategoryChange();
}

async function deleteEquipmentType() {
  const name = document.getElementById('templateCategorySelect').value;
  if (!name) { appAlert("Select a Category to delete."); return; }

  if (!confirm(`Are you sure you want to permanently delete the entire "${name}" Category AND all templates inside it?`)) return;

  delete userTemplates[name];
  await dbSetState('deatonsUserTemplates', userTemplates);

  populateEquipmentTypeDropdown();
  onTemplateCategoryChange();
}

async function addBlankTemplate() {
  const cat = document.getElementById('templateCategorySelect').value;
  if (!cat) {
    appAlert("Please select or create an Equipment Category first.");
    return;
  }

  const name = prompt(`Enter new Assembly Template name for ${cat}:`);
  if (!name) return;

  if (!userTemplates[cat]) userTemplates[cat] = {};

  if (userTemplates[cat][name]) {
    appAlert("A template with that name already exists in this category!");
    return;
  }

  userTemplates[cat][name] = [];
  await dbSetState('deatonsUserTemplates', userTemplates);

  onTemplateCategoryChange();
  document.getElementById('templateSelect').value = name;
  renderTemplatePreview();
  appAlert(`Created empty template "${name}" under ${cat}. You can now add non-stock parts or save active quote items to it.`);
}

function onTemplateCategoryChange() {
  const cat = document.getElementById('templateCategorySelect').value;
  const dropdown = document.getElementById('templateSelect');
  dropdown.innerHTML = '<option value="">-- Choose Assembly Template --</option>';

  const catTemplates = userTemplates[cat] || {};
  for (let name in catTemplates) {
    const opt = document.createElement('option');
    opt.value = name;
    opt.textContent = name;
    dropdown.appendChild(opt);
  }
  renderTemplatePreview();
}

function renderTemplatePreview() {
  const cat = document.getElementById('templateCategorySelect').value;
  const selectedName = document.getElementById('templateSelect').value;
  const previewDiv = document.getElementById('templatePreviewBody');

  if (!selectedName || !userTemplates[cat] || !userTemplates[cat][selectedName]) {
    previewDiv.innerHTML = '<tr><td colspan="6" style="text-align:center; color:#777; padding: 15px;">Select a template above to view item list.</td></tr>';
    return;
  }

  const items = userTemplates[cat][selectedName];
  previewDiv.innerHTML = items.map((item, idx) => `
    <tr>
      <td><strong>${item.sku || 'NS-ITEM'}</strong></td>
      <td>${item.name}</td>
      <td><input type="text" value="${item.location || ''}" onchange="updateTemplateItem(${idx}, 'location', this.value)" style="width:100%; padding: 4px; border: 1px solid #ccc; font-size: 0.8rem;"></td>
      <td><input type="text" value="${item.quoteNum || ''}" onchange="updateTemplateItem(${idx}, 'quoteNum', this.value)" style="width:100%; padding: 4px; border: 1px solid #ccc; font-size: 0.8rem;"></td>
      <td>$<input type="number" step="0.01" value="${(item.price || 0).toFixed(2)}" onchange="updateTemplateItem(${idx}, 'price', this.value)" style="width:60px; padding: 4px; border: 1px solid #ccc; font-size: 0.8rem;"></td>
      <td style="text-align: center; display: flex; gap: 4px; align-items: center;">
        <input type="number" min="1" step="1" value="${item.qty}" onchange="updateTemplateItem(${idx}, 'qty', this.value)" style="width:50px; padding: 4px; border: 1px solid #ccc; font-size: 0.8rem;">
        <button type="button" class="btn-secondary" style="background:#dc3545; padding:2px 6px; border:none;" onclick="deleteTemplateItem(${idx})">X</button>
      </td>
    </tr>
  `).join('');
}

async function updateTemplateItem(idx, field, val) {
  const cat = document.getElementById('templateCategorySelect').value;
  const selectedName = document.getElementById('templateSelect').value;
  if (!userTemplates[cat] || !userTemplates[cat][selectedName]) return;

  const item = userTemplates[cat][selectedName][idx];
  if (!item) return;

  if (field === 'price' || field === 'qty') {
    item[field] = parseFloat(val) || 0;
  } else {
    item[field] = val;
  }
  await dbSetState('deatonsUserTemplates', userTemplates);
}

async function deleteTemplateItem(idx) {
  const cat = document.getElementById('templateCategorySelect').value;
  const selectedName = document.getElementById('templateSelect').value;
  if (!userTemplates[cat] || !userTemplates[cat][selectedName]) return;

  appConfirm("Delete this item from the template?", async (confirmed) => {
    if (confirmed) {
      userTemplates[cat][selectedName].splice(idx, 1);
      await dbSetState('deatonsUserTemplates', userTemplates);
      renderTemplatePreview();
    }
  });
}

async function addNonStockToTemplate() {
  const cat = document.getElementById('templateCategorySelect').value;
  const selectedName = document.getElementById('templateSelect').value;

  if (!selectedName) {
    appAlert("Please select or create an Assembly Template first before adding non-stock parts.");
    return;
  }

  const partNum = document.getElementById('nsPartNum').value.trim();
  const description = document.getElementById('nsDescription').value.trim();
  const price = parseFloat(document.getElementById('nsPrice').value) || 0;
  const location = document.getElementById('nsLocation').value.trim();
  const quoteNum = document.getElementById('nsQuoteNum').value.trim();
  const qty = parseFloat(document.getElementById('nsQty').value) || 1;

  if (!partNum && !description) {
    appAlert("Please enter at least a Part Number or Part Description.");
    return;
  }

  const nonStockPart = {
    uid: 'uid_ns_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5),
    sku: partNum || ('NS-' + Date.now().toString().slice(-4)),
    name: description || 'Non-Stock Part',
    price: price,
    qty: qty,
    location: location || 'Special Order',
    quoteNum: quoteNum || 'N/A',
    isNonStock: true,
    cat: 'Misc'
  };

  userTemplates[cat][selectedName].push(nonStockPart);
  await dbSetState('deatonsUserTemplates', userTemplates);

  document.getElementById('nsPartNum').value = '';
  document.getElementById('nsDescription').value = '';
  document.getElementById('nsPrice').value = '';
  document.getElementById('nsLocation').value = '';
  document.getElementById('nsQuoteNum').value = '';
  document.getElementById('nsQty').value = '1';

  renderTemplatePreview();
  appAlert(`Added non-stock part "${nonStockPart.name}" to template "${selectedName}"!`);
}

async function importExcelToTemplate(evt) {
  const cat = document.getElementById('templateCategorySelect').value;

  if (!cat) {
    appAlert("Please select or create an Equipment Category first.");
    evt.target.value = '';
    return;
  }

  const file = evt.target.files[0];
  if (!file) return;

  const defaultName = file.name.split('.').slice(0, -1).join('.') || file.name;

  appPrompt("Enter a name for the new template from this file:", defaultName, (templateName) => {
    if (!templateName) {
      evt.target.value = '';
      return;
    }

    const processImport = () => {
      const reader = new FileReader();
      reader.onload = async function(e) {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const matrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });

          if (matrix.length === 0) { appAlert('Selected file is empty.'); return; }

          let headerIdx = 0;
          let maxScore = 0;
          const keywords = ['id', 'sku', 'description', 'part', 'cost', 'price', 'qty', 'quantity'];
          for (let r = 0; r < Math.min(30, matrix.length); r++) {
            let score = 0;
            for (let c = 0; c < matrix[r].length; c++) {
              if (keywords.some(kw => String(matrix[r][c]).toLowerCase().includes(kw))) score++;
            }
            if (score > maxScore) { maxScore = score; headerIdx = r; }
          }

          const headers = matrix[headerIdx].map(h => String(h).toLowerCase());

          let colSku = headers.findIndex(h => h.includes('sku') || h.includes('part number') || h.includes('part') || h === 'item no' || h === 'item #');
          let colDesc = headers.findIndex(h => h.includes('desc') || h.includes('name') || h === 'item');
          let colQty = headers.findIndex(h => h.includes('qty') || h.includes('quantity'));
          let colPrice = headers.findIndex(h => h.includes('cost') || h.includes('price') || h.includes('unit'));

          if (colDesc === -1 && colSku === -1) {
            appAlert("Could not auto-detect Description or Part columns in Excel. Import failed.");
            evt.target.value = '';
            return;
          }

          if (!userTemplates[cat]) userTemplates[cat] = {};
          userTemplates[cat][templateName] = []; // Initialize fresh template array

          let imported = 0;
          for (let r = headerIdx + 1; r < matrix.length; r++) {
            const row = matrix[r];
            const descVal = colDesc >= 0 ? String(row[colDesc] || '').trim() : '';
            const skuVal = colSku >= 0 ? String(row[colSku] || '').trim() : '';

            if (!descVal && !skuVal) continue;

            const qtyVal = colQty >= 0 ? (parseFloat(String(row[colQty]).replace(/[^0-9.]/g, '')) || 1) : 1;
            const priceVal = colPrice >= 0 ? (parseFloat(String(row[colPrice]).replace(/[^0-9.]/g, '')) || 0) : 0;

            let matchedPart = null;
            if (skuVal || descVal) {
              for (let category in partsData) {
                matchedPart = partsData[category].find(p =>
                  (skuVal && (p.id.toLowerCase() === skuVal.toLowerCase() || p.partId.toLowerCase() === skuVal.toLowerCase())) ||
                  (!skuVal && descVal && p.name.toLowerCase() === descVal.toLowerCase())
                );
                if (matchedPart) {
                  matchedPart.cat = category;
                  break;
                }
              }
            }

            let templateItem;
            if (matchedPart) {
              templateItem = {
                uid: 'uid_tpl_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5),
                sku: matchedPart.id,
                name: matchedPart.name,
                price: priceVal > 0 ? priceVal : (matchedPart.price || 0),
                qty: qtyVal,
                location: '',
                quoteNum: '',
                isNonStock: false,
                cat: matchedPart.cat
              };
            } else {
              templateItem = {
                uid: 'uid_ns_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5),
                sku: skuVal || ('NS-' + Date.now().toString().slice(-4)),
                name: descVal || 'Imported Part',
                price: priceVal,
                qty: qtyVal,
                location: '',
                quoteNum: '',
                isNonStock: true,
                cat: 'Misc'
              };
            }

            userTemplates[cat][templateName].push(templateItem);
            imported++;
          }

          await dbSetState('deatonsUserTemplates', userTemplates);
          onTemplateCategoryChange();
          document.getElementById('templateSelect').value = templateName;
          renderTemplatePreview();
          appAlert(`Imported ${imported} items from Excel into new template "${templateName}"!`);
        } catch(err) {
          appAlert("Error parsing Excel file: " + err.message);
        }
        evt.target.value = '';
      };
      reader.readAsArrayBuffer(file);
    };

    if (userTemplates[cat] && userTemplates[cat][templateName]) {
      appConfirm(`Template "${templateName}" already exists. Overwrite it?`, (confirmed) => {
        if (confirmed) processImport();
        else evt.target.value = '';
      });
    } else {
      processImport();
    }
  });
}

async function saveCurrentCategoryAsTemplate() {
  const equipmentType = document.getElementById('templateCategorySelect').value;
  const selectedParts = getSelectedParts();

  if (selectedParts.length === 0) {
    appAlert("No parts currently have quantities set on the main order screen. Please set required quantities first.");
    return;
  }

  const templateName = prompt(`Enter template name for ${equipmentType} (${selectedParts.length} items):`, "New " + equipmentType + " Kit");
  if (!templateName) return;

  if (!userTemplates[equipmentType]) userTemplates[equipmentType] = {};

  userTemplates[equipmentType][templateName] = selectedParts.map(i => ({
    uid: i.uid,
    sku: i.id || i.partId,
    name: i.name,
    qty: i.qty,
    price: i.price || 0,
    cat: i.category,
    location: i.location || 'Stock',
    quoteNum: i.quoteNum || 'N/A'
  }));

  await dbSetState('deatonsUserTemplates', userTemplates);
  appAlert(`Template "${templateName}" saved under ${equipmentType}!`);

  onTemplateCategoryChange();
  document.getElementById('templateSelect').value = templateName;
  renderTemplatePreview();
}

async function renameTemplate() {
  const cat = document.getElementById('templateCategorySelect').value;
  const oldName = document.getElementById('templateSelect').value;

  if (!oldName || !userTemplates[cat] || !userTemplates[cat][oldName]) {
    appAlert("Select a Template to rename.");
    return;
  }

  const newName = prompt(`Rename Template "${oldName}" to:`, oldName);
  if (!newName || newName === oldName) return;

  userTemplates[cat][newName] = userTemplates[cat][oldName];
  delete userTemplates[cat][oldName];

  await dbSetState('deatonsUserTemplates', userTemplates);

  onTemplateCategoryChange();
  document.getElementById('templateSelect').value = newName;
  renderTemplatePreview();
}

async function deleteTemplate() {
  const cat = document.getElementById('templateCategorySelect').value;
  const name = document.getElementById('templateSelect').value;

  if (!name || !userTemplates[cat] || !userTemplates[cat][name]) {
    appAlert("Select a Template to delete.");
    return;
  }

  if (!confirm(`Are you sure you want to delete the Template "${name}"?`)) return;

  delete userTemplates[cat][name];
  await dbSetState('deatonsUserTemplates', userTemplates);

  onTemplateCategoryChange();
}

async function applySelectedTemplateToQuote() {
  const cat = document.getElementById('templateCategorySelect').value;
  const selectedName = document.getElementById('templateSelect').value;

  if (!selectedName || !userTemplates[cat] || !userTemplates[cat][selectedName]) {
    appAlert("Please select a valid template from the dropdown.");
    return;
  }

  const templateItems = userTemplates[cat][selectedName];
  let addedCount = 0;

  templateItems.forEach(item => {
    let targetCat = item.cat || detectCategory(item.sku);
    let categoryList = partsData[targetCat] || partsData.Misc;

    let match = categoryList.find(p => (item.uid && p.uid === item.uid) || (p.id === item.sku && p.name === item.name));

    if (match) {
      match.qty = (parseFloat(match.qty) || 0) + parseFloat(item.qty);
    } else {
      categoryList.push({
        uid: item.uid || ('uid_' + Date.now() + '_' + Math.random().toString(36).substr(2, 5)),
        id: item.sku,
        name: item.name + (item.location ? ` [${item.location}]` : ''),
        partId: item.sku,
        price: item.price || 0,
        onHand: 0,
        qty: parseFloat(item.qty),
        location: item.location || '',
        quoteNum: item.quoteNum || ''
      });
    }
    addedCount++;
  });

  await dbSetState('deatonsPartsData', partsData);
  showCategory(currentCategory);
  calculateTotals();

  appAlert(`Loaded "${selectedName}" (${addedCount} items) into quote!`);
  closeModal('templateModal');
}

// INITIALIZE STORAGE & RUN ON PAGE LOAD
initializeAppStorage();
const dateInput = document.getElementById('quoteDate');
if (dateInput) dateInput.value = new Date().toISOString().split('T')[0];
