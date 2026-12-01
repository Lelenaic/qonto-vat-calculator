const fs = require('fs');
const path = require('path');

const xlsxMinPath = path.join(__dirname, 'node_modules', 'xlsx', 'dist', 'xlsx.full.min.js');
let xlsxScriptContent = '';

if (fs.existsSync(xlsxMinPath)) {
  xlsxScriptContent = fs.readFileSync(xlsxMinPath, 'utf8');
} else {
  console.error('XLSX package dist not found!');
  process.exit(1);
}

const htmlContent = `<!DOCTYPE html>
<html lang="fr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Calculateur TVA Mensuelle Qonto</title>
  <style>
    :root {
      --font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      --bg: #f8fafc;
      --card-bg: #ffffff;
      --text-main: #0f172a;
      --text-muted: #64748b;
      --border: #e2e8f0;
      --primary: #5925dc; /* Qonto purple */
      --primary-hover: #4a1fb8;
      --primary-light: #f4f0fd;
      --success: #10b981;
      --success-light: #ecfdf5;
      --danger: #ef4444;
      --danger-light: #fef2f2;
      --warning: #f59e0b;
      --warning-light: #fffbeb;
      --radius: 12px;
      --shadow: 0 4px 6px -1px rgb(0 0 0 / 0.07), 0 2px 4px -2px rgb(0 0 0 / 0.05);
      --shadow-lg: 0 10px 15px -3px rgb(0 0 0 / 0.08), 0 4px 6px -4px rgb(0 0 0 / 0.04);
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    body {
      font-family: var(--font-family);
      background-color: var(--bg);
      color: var(--text-main);
      line-height: 1.5;
      padding: 24px 16px;
      min-height: 100vh;
    }

    .container {
      max-width: 1200px;
      margin: 0 auto;
      display: flex;
      flex-direction: column;
      gap: 24px;
    }

    /* Header */
    header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 16px;
      padding-bottom: 8px;
    }

    .brand {
      display: flex;
      align-items: center;
      gap: 14px;
    }

    .brand-icon {
      width: 44px;
      height: 44px;
      background: linear-gradient(135deg, #7c3aed 0%, #5925dc 100%);
      color: white;
      border-radius: 10px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-weight: 800;
      font-size: 20px;
      box-shadow: 0 4px 10px rgba(89, 37, 220, 0.3);
    }

    .brand h1 {
      font-size: 1.4rem;
      font-weight: 700;
      color: #1e1b4b;
    }

    .brand p {
      font-size: 0.875rem;
      color: var(--text-muted);
    }

    /* Dropzone */
    .dropzone {
      background: var(--card-bg);
      border: 2px dashed #cbd5e1;
      border-radius: var(--radius);
      padding: 36px 20px;
      text-align: center;
      cursor: pointer;
      transition: all 0.2s ease-in-out;
      box-shadow: var(--shadow);
      position: relative;
    }

    .dropzone:hover, .dropzone.dragover {
      border-color: var(--primary);
      background: var(--primary-light);
      transform: translateY(-1px);
    }

    .dropzone-icon {
      width: 48px;
      height: 48px;
      margin: 0 auto 12px;
      color: var(--primary);
    }

    .dropzone h3 {
      font-size: 1.1rem;
      font-weight: 600;
      margin-bottom: 6px;
    }

    .dropzone p {
      font-size: 0.875rem;
      color: var(--text-muted);
    }

    .file-input {
      display: none;
    }

    .btn {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      padding: 8px 16px;
      border-radius: 8px;
      font-size: 0.875rem;
      font-weight: 600;
      cursor: pointer;
      border: 1px solid transparent;
      transition: all 0.15s ease;
      text-decoration: none;
    }

    .btn-primary {
      background-color: var(--primary);
      color: white;
    }

    .btn-primary:hover {
      background-color: var(--primary-hover);
    }

    .btn-outline {
      background-color: white;
      border-color: var(--border);
      color: var(--text-main);
    }

    .btn-outline:hover {
      background-color: #f1f5f9;
      border-color: #cbd5e1;
    }

    .btn-sm {
      padding: 4px 10px;
      font-size: 0.75rem;
    }

    /* Period Selector Toolbar */
    .controls-card {
      background: var(--card-bg);
      border-radius: var(--radius);
      padding: 20px;
      box-shadow: var(--shadow);
      border: 1px solid var(--border);
      display: flex;
      flex-direction: column;
      gap: 16px;
    }

    .controls-top {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 16px;
    }

    .period-picker {
      display: flex;
      align-items: center;
      gap: 12px;
      flex-wrap: wrap;
    }

    .form-group {
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .form-group label {
      font-size: 0.875rem;
      font-weight: 600;
      color: var(--text-main);
    }

    select, input[type="number"], input[type="text"] {
      padding: 8px 12px;
      border: 1px solid var(--border);
      border-radius: 8px;
      font-size: 0.875rem;
      font-family: inherit;
      background: #ffffff;
      color: var(--text-main);
      outline: none;
      transition: border-color 0.15s;
    }

    select:focus, input:focus {
      border-color: var(--primary);
      box-shadow: 0 0 0 2px rgba(89, 37, 220, 0.15);
    }

    .quick-months {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }

    .month-badge {
      background: #f1f5f9;
      color: #334155;
      padding: 6px 12px;
      border-radius: 20px;
      font-size: 0.8rem;
      font-weight: 500;
      cursor: pointer;
      border: 1px solid var(--border);
      transition: all 0.15s;
    }

    .month-badge:hover {
      background: var(--primary-light);
      color: var(--primary);
      border-color: var(--primary);
    }

    .month-badge.active {
      background: var(--primary);
      color: white;
      border-color: var(--primary);
      font-weight: 600;
    }

    .options-row {
      display: flex;
      align-items: center;
      gap: 20px;
      padding-top: 12px;
      border-top: 1px solid #f1f5f9;
      flex-wrap: wrap;
      font-size: 0.85rem;
    }

    .checkbox-label {
      display: flex;
      align-items: center;
      gap: 8px;
      cursor: pointer;
      user-select: none;
    }

    .checkbox-label input[type="checkbox"] {
      width: 16px;
      height: 16px;
      accent-color: var(--primary);
      cursor: pointer;
    }

    /* KPI Cards Grid */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
      gap: 16px;
    }

    .kpi-card {
      background: var(--card-bg);
      border-radius: var(--radius);
      padding: 20px;
      box-shadow: var(--shadow);
      border: 1px solid var(--border);
      position: relative;
      overflow: hidden;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
    }

    .kpi-card::before {
      content: '';
      position: absolute;
      top: 0;
      left: 0;
      right: 0;
      height: 4px;
      background: #cbd5e1;
    }

    .kpi-card.net::before {
      background: linear-gradient(90deg, #7c3aed, #5925dc);
    }
    .kpi-card.credit::before {
      background: linear-gradient(90deg, #10b981, #059669);
    }
    .kpi-card.recettes::before {
      background: #0ea5e9;
    }
    .kpi-card.depenses::before {
      background: #f43f5e;
    }

    .kpi-header {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      margin-bottom: 8px;
    }

    .kpi-title {
      font-size: 0.825rem;
      font-weight: 600;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      color: var(--text-muted);
    }

    .kpi-badge {
      font-size: 0.7rem;
      font-weight: 600;
      padding: 2px 8px;
      border-radius: 12px;
      text-transform: uppercase;
    }

    .badge-purple {
      background: var(--primary-light);
      color: var(--primary);
    }

    .badge-green {
      background: var(--success-light);
      color: #047857;
    }

    .badge-blue {
      background: #e0f2fe;
      color: #0369a1;
    }

    .badge-red {
      background: var(--danger-light);
      color: #b91c1c;
    }

    .badge-amber {
      background: var(--warning-light);
      color: #b45309;
    }

    .kpi-main-val {
      font-size: 1.85rem;
      font-weight: 800;
      color: var(--text-main);
      margin: 4px 0 8px;
      letter-spacing: -0.02em;
    }

    .kpi-subdetails {
      font-size: 0.825rem;
      color: var(--text-muted);
      display: flex;
      flex-direction: column;
      gap: 4px;
      border-top: 1px dashed #f1f5f9;
      padding-top: 8px;
    }

    .kpi-sub-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
    }

    .kpi-sub-row strong {
      color: var(--text-main);
    }

    /* Impots declaration box */
    .impots-card {
      background: linear-gradient(135deg, #1e1b4b 0%, #0f172a 100%);
      color: #ffffff;
      border-radius: var(--radius);
      padding: 24px;
      box-shadow: var(--shadow-lg);
      display: flex;
      flex-direction: column;
      gap: 16px;
    }

    .impots-top {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
    }

    .impots-top h2 {
      font-size: 1.15rem;
      font-weight: 700;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .impots-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
      gap: 16px;
    }

    .impots-cell {
      background: rgba(255, 255, 255, 0.08);
      border: 1px solid rgba(255, 255, 255, 0.12);
      border-radius: 8px;
      padding: 14px;
      position: relative;
    }

    .impots-cell .code {
      font-size: 0.725rem;
      color: #94a3b8;
      text-transform: uppercase;
      font-weight: 600;
      letter-spacing: 0.05em;
      margin-bottom: 4px;
      display: flex;
      justify-content: space-between;
    }

    .impots-cell .label {
      font-size: 0.85rem;
      color: #e2e8f0;
      margin-bottom: 8px;
      line-height: 1.3;
    }

    .impots-cell .val {
      font-size: 1.45rem;
      font-weight: 700;
      color: #38bdf8;
      font-feature-settings: "tnum";
    }

    .copy-btn {
      background: rgba(255, 255, 255, 0.15);
      border: none;
      color: white;
      padding: 2px 6px;
      border-radius: 4px;
      font-size: 0.7rem;
      cursor: pointer;
      transition: background 0.15s;
    }

    .copy-btn:hover {
      background: rgba(255, 255, 255, 0.3);
    }

    /* Fuel Notice Alert */
    .alert-fuel {
      background-color: var(--warning-light);
      border-left: 4px solid var(--warning);
      padding: 12px 16px;
      border-radius: 0 8px 8px 0;
      font-size: 0.85rem;
      color: #92400e;
      display: flex;
      align-items: center;
      gap: 12px;
    }

    .alert-fuel strong {
      font-weight: 600;
    }

    /* Tabs & Tables */
    .tabs-container {
      background: var(--card-bg);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      border: 1px solid var(--border);
      overflow: hidden;
    }

    .tabs-header {
      display: flex;
      border-bottom: 1px solid var(--border);
      background: #f8fafc;
      padding: 0 16px;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
    }

    .tabs-list {
      display: flex;
      gap: 4px;
    }

    .tab-btn {
      padding: 14px 16px;
      font-size: 0.875rem;
      font-weight: 600;
      color: var(--text-muted);
      border: none;
      background: none;
      cursor: pointer;
      border-bottom: 2px solid transparent;
      transition: all 0.15s;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .tab-btn:hover {
      color: var(--text-main);
    }

    .tab-btn.active {
      color: var(--primary);
      border-bottom-color: var(--primary);
      background: white;
    }

    .search-input {
      padding: 6px 12px;
      width: 220px;
      font-size: 0.8rem;
    }

    .tab-content {
      display: none;
      padding: 0;
      overflow-x: auto;
    }

    .tab-content.active {
      display: block;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.85rem;
      text-align: left;
    }

    th {
      background: #f8fafc;
      padding: 12px 16px;
      font-weight: 600;
      color: #475569;
      border-bottom: 1px solid var(--border);
      white-space: nowrap;
    }

    td {
      padding: 12px 16px;
      border-bottom: 1px solid #f1f5f9;
      vertical-align: middle;
    }

    tr:hover td {
      background-color: #f8fafc;
    }

    tr.row-zero-tva td {
      background-color: #fafafa;
    }

    .text-right {
      text-align: right;
    }

    .text-center {
      text-align: center;
    }

    .num {
      font-feature-settings: "tnum";
      font-variant-numeric: tabular-nums;
    }

    /* Interactive Fuel Checkbox Button */
    .fuel-checkbox-btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      cursor: pointer;
      padding: 4px 10px;
      border-radius: 8px;
      font-size: 0.75rem;
      font-weight: 600;
      user-select: none;
      transition: all 0.15s ease;
      border: 1px solid var(--border);
      background: #f8fafc;
      color: #64748b;
    }

    .fuel-checkbox-btn:hover {
      border-color: #f59e0b;
      background: #fffbeb;
      color: #b45309;
    }

    .fuel-checkbox-btn.checked {
      background: #fef3c7;
      border-color: #f59e0b;
      color: #92400e;
      box-shadow: 0 1px 2px rgba(245, 158, 11, 0.15);
    }

    .fuel-checkbox-btn input[type="checkbox"] {
      width: 15px;
      height: 15px;
      cursor: pointer;
      accent-color: #d97706;
      margin: 0;
    }

    /* Interactive Receipt VAT Checkbox Button */
    .vat-checkbox-btn {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      cursor: pointer;
      padding: 4px 10px;
      border-radius: 8px;
      font-size: 0.75rem;
      font-weight: 600;
      user-select: none;
      transition: all 0.15s ease;
      border: 1px solid var(--border);
      background: #f8fafc;
      color: #64748b;
    }

    .vat-checkbox-btn:hover {
      border-color: #10b981;
      background: #ecfdf5;
      color: #047857;
    }

    .vat-checkbox-btn.checked {
      background: #ecfdf5;
      border-color: #10b981;
      color: #065f46;
      box-shadow: 0 1px 2px rgba(16, 185, 129, 0.15);
    }

    .vat-checkbox-btn input[type="checkbox"] {
      width: 15px;
      height: 15px;
      cursor: pointer;
      accent-color: #059669;
      margin: 0;
    }

    .status-badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 12px;
      font-size: 0.725rem;
      font-weight: 600;
    }

    .table-footer {
      padding: 12px 16px;
      background: #f8fafc;
      border-top: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.825rem;
      color: var(--text-muted);
    }

    /* Empty state */
    .empty-state {
      padding: 48px 24px;
      text-align: center;
      color: var(--text-muted);
    }

    .empty-icon {
      font-size: 2.5rem;
      margin-bottom: 12px;
    }

    /* Toast notification */
    #toast {
      position: fixed;
      bottom: 24px;
      right: 24px;
      background: #1e1b4b;
      color: white;
      padding: 12px 20px;
      border-radius: 8px;
      box-shadow: var(--shadow-lg);
      font-size: 0.875rem;
      font-weight: 500;
      opacity: 0;
      pointer-events: none;
      transform: translateY(10px);
      transition: all 0.25s ease;
      z-index: 100;
    }

    #toast.show {
      opacity: 1;
      transform: translateY(0);
    }
  </style>
</head>
<body>

  <div class="container">
    <!-- Header -->
    <header>
      <div class="brand">
        <div class="brand-icon">Q</div>
        <div>
          <h1>Calculateur TVA Mensuelle Qonto</h1>
          <p>TVA exacte selon Qonto (avec déduction 80% carburant CGI)</p>
        </div>
      </div>
    </header>

    <!-- Dropzone -->
    <div class="dropzone" id="dropzone">
      <input type="file" id="fileInput" class="file-input" accept=".xls,.xlsx,.csv,.zip">
      <svg class="dropzone-icon" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.8" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12"></path>
      </svg>
      <h3 id="dropzoneTitle">Glissez-déposez votre relevé Qonto (.xls, .xlsx ou .zip)</h3>
      <p id="dropzoneDesc">ou cliquez pour sélectionner le fichier (les archives .zip sont décompressées automatiquement)</p>
      <div id="fileLoadedInfo" style="display:none; margin-top: 10px;">
        <span class="status-badge badge-green" id="fileNameBadge">Fichier chargé</span>
      </div>
    </div>

    <!-- Controls (Month / Year & Filters) -->
    <div class="controls-card" id="controlsCard" style="display: none;">
      <div class="controls-top">
        <div class="period-picker">
          <div class="form-group">
            <label for="monthSelect">Mois :</label>
            <select id="monthSelect">
              <option value="1">Janvier (01)</option>
              <option value="2">Février (02)</option>
              <option value="3">Mars (03)</option>
              <option value="4">Avril (04)</option>
              <option value="5">Mai (05)</option>
              <option value="6">Juin (06)</option>
              <option value="7">Juillet (07)</option>
              <option value="8">Août (08)</option>
              <option value="9">Septembre (09)</option>
              <option value="10">Octobre (10)</option>
              <option value="11">Novembre (11)</option>
              <option value="12">Décembre (12)</option>
            </select>
          </div>
          <div class="form-group">
            <label for="yearInput">Année :</label>
            <input type="number" id="yearInput" style="width: 90px;" min="2020" max="2035">
          </div>
          <button class="btn btn-primary btn-sm" id="applyPeriodBtn">Actualiser</button>
        </div>

        <div class="quick-months">
          <span style="font-size: 0.8rem; color: var(--text-muted); font-weight: 600;">Mois détectés dans le relevé :</span>
          <div id="quickMonthBadges" style="display: flex; gap: 6px; flex-wrap: wrap;"></div>
        </div>
      </div>

      <div class="options-row">
        <label class="checkbox-label">
          <input type="checkbox" id="enforceFuelRule" checked>
          <span>Appliquer la règle fiscale de déductibilité à <strong>80% sur le carburant</strong></span>
        </label>
      </div>
    </div>

    <!-- KPI Cards -->
    <div class="kpi-grid" id="kpiGrid" style="display: none;">
      <!-- Main Net VAT Card -->
      <div class="kpi-card net" id="netVatCard">
        <div class="kpi-header">
          <span class="kpi-title" id="netVatTitle">TVA Nette à déclarer</span>
          <span class="kpi-badge badge-purple" id="netVatBadge">Résultat</span>
        </div>
        <div class="kpi-main-val num" id="netVatAmount">0,00 €</div>
        <div class="kpi-subdetails">
          <div class="kpi-sub-row">
            <span>TVA Encaissée (selon Qonto) :</span>
            <strong class="num" id="kpiSubCollected">+0,00 €</strong>
          </div>
          <div class="kpi-sub-row">
            <span>TVA Déductible (achats) :</span>
            <strong class="num" id="kpiSubDeductible">-0,00 €</strong>
          </div>
        </div>
      </div>

      <!-- Encaissements (Recettes) Card -->
      <div class="kpi-card recettes">
        <div class="kpi-header">
          <span class="kpi-title">Montants Encaissés</span>
          <span class="kpi-badge badge-blue">Recettes TTC</span>
        </div>
        <div class="kpi-main-val num" id="totalIncomeTTC" style="color: #0284c7;">0,00 €</div>
        <div class="kpi-subdetails">
          <div class="kpi-sub-row">
            <span style="font-weight: 600; color: #0284c7;">TVA Encaissée liée (Qonto) :</span>
            <strong class="num" style="color: #0284c7; font-size: 0.95rem;" id="incomeVatQonto">0,00 €</strong>
          </div>
          <div class="kpi-sub-row">
            <span>Total Encaissé HT :</span>
            <strong class="num" id="totalIncomeHT">0,00 €</strong>
          </div>
          <div class="kpi-sub-row">
            <span>Base HT soumise à TVA (20%) :</span>
            <strong class="num" id="totalIncomeTaxableHT">0,00 €</strong>
          </div>
        </div>
      </div>

      <!-- Dépenses Card -->
      <div class="kpi-card depenses">
        <div class="kpi-header">
          <span class="kpi-title">Montants Payés</span>
          <span class="kpi-badge badge-red">Accumulation des moins TTC</span>
        </div>
        <div class="kpi-main-val num" id="totalExpensesTTC" style="color: #e11d48;">0,00 €</div>
        <div class="kpi-subdetails">
          <div class="kpi-sub-row">
            <span style="font-weight: 600; color: #e11d48;">TVA Déductible associée :</span>
            <strong class="num" style="color: #e11d48; font-size: 0.95rem;" id="expensesVatDeductible">0,00 €</strong>
          </div>
          <div class="kpi-sub-row">
            <span>Total Dépenses HT :</span>
            <strong class="num" id="totalExpensesHT">0,00 €</strong>
          </div>
          <div class="kpi-sub-row">
            <span>TVA brute totale Qonto :</span>
            <strong class="num" id="rawExpensesTVA">0,00 €</strong>
          </div>
        </div>
      </div>
    </div>

    <!-- Fuel Alert Box if applicable -->
    <div class="alert-fuel" id="fuelAlertBox" style="display: none;">
      <svg width="20" height="20" fill="currentColor" viewBox="0 0 20 20">
        <path fill-rule="evenodd" d="M18 10a8 8 0 11-16 0 8 8 0 0116 0zm-7-4a1 1 0 11-2 0 1 1 0 012 0zM9 9a1 1 0 000 2v3a1 1 0 001 1h1a1 1 0 100-2v-3a1 1 0 00-1-1H9z" clip-rule="evenodd"></path>
      </svg>
      <div>
        <strong>Règle fiscale carburant appliquée :</strong>
        <span id="fuelAlertText">Opération(s) de sous-catégorie Carburant détectée(s) : seule 80% de la TVA Qonto est comptabilisée dans la TVA déductible conformément à l'art. 298 du CGI.</span>
      </div>
    </div>

    <!-- Impôts Report Assistant -->
    <div class="impots-card" id="impotsCard" style="display: none;">
      <div class="impots-top">
        <h2>
          <span>🏛️</span> Chiffres pour votre télédéclaration de TVA (impots.gouv.fr)
        </h2>
        <span style="font-size: 0.8rem; color: #94a3b8;">À reporter directement sur votre déclaration mensuelle (arrondi à l'euro)</span>
      </div>

      <div class="impots-grid">
        <div class="impots-cell">
          <div class="code">
            <span>Opérations imposables (HT)</span>
            <button class="copy-btn" onclick="copyValue('impotsBaseHT')">Copier</button>
          </div>
          <div class="label">Base Hors Taxe à TVA 20%</div>
          <div class="val num" id="impotsBaseHT">0 €</div>
        </div>

        <div class="impots-cell">
          <div class="code">
            <span>TVA à déduire / récupérer</span>
            <button class="copy-btn" onclick="copyValue('impotsTvaDeductible')">Copier</button>
          </div>
          <div class="label">TVA déductible (règle 80% carburant incluse)</div>
          <div class="val num" id="impotsTvaDeductible" style="color: #4ade80;">0 €</div>
        </div>
      </div>
    </div>

    <!-- Detail Tables -->
    <div class="tabs-container" id="tablesContainer" style="display: none;">
      <div class="tabs-header">
        <div class="tabs-list">
          <button class="tab-btn active" data-tab="depensesTab">
            Dépenses / Moins (<span id="countDepenses">0</span>)
          </button>
          <button class="tab-btn" data-tab="recettesTab">
            Encaissements / Plus (<span id="countRecettes">0</span>)
          </button>
          <button class="tab-btn" data-tab="allTab">
            Toutes les opérations (<span id="countAll">0</span>)
          </button>
        </div>

        <div>
          <input type="text" id="tableSearch" class="search-input" placeholder="Filtrer (nom, catégorie...)">
        </div>
      </div>

      <!-- Dépenses Content -->
      <div class="tab-content active" id="depensesTab">
        <table>
          <thead>
            <tr>
              <th>Date valeur</th>
              <th>Contrepartie</th>
              <th>Catégorie / Sous-catégorie</th>
              <th class="text-right">Montant TTC</th>
              <th class="text-right">Montant HT</th>
              <th class="text-right">TVA Qonto</th>
              <th class="text-right">TVA Déductible Retenue</th>
              <th class="text-center">Carburant (80%)</th>
            </tr>
          </thead>
          <tbody id="depensesTableBody"></tbody>
        </table>
        <div class="table-footer">
          <span id="depensesFooterCount">0 opération(s)</span>
          <span id="depensesFooterTotals">Total TTC: 0,00 € | TVA Déductible: 0,00 €</span>
        </div>
      </div>

      <!-- Encaissements Content -->
      <div class="tab-content" id="recettesTab">
        <table>
          <thead>
            <tr>
              <th>Date valeur</th>
              <th>Contrepartie</th>
              <th>Catégorie</th>
              <th class="text-right">Montant TTC</th>
              <th class="text-right">Montant HT</th>
              <th class="text-right">TVA Qonto</th>
              <th class="text-center">Statut TVA</th>
            </tr>
          </thead>
          <tbody id="recettesTableBody"></tbody>
        </table>
        <div class="table-footer">
          <span id="recettesFooterCount">0 opération(s)</span>
          <span id="recettesFooterTotals">Total TTC: 0,00 € | TVA Encaissée: 0,00 €</span>
        </div>
      </div>

      <!-- All Transactions Content -->
      <div class="tab-content" id="allTab">
        <table>
          <thead>
            <tr>
              <th>Date</th>
              <th>Contrepartie</th>
              <th>Type</th>
              <th>Catégorie</th>
              <th class="text-right">Montant TTC</th>
              <th class="text-right">TVA Retenue</th>
              <th class="text-center">Règle</th>
            </tr>
          </thead>
          <tbody id="allTableBody"></tbody>
        </table>
        <div class="table-footer">
          <span id="allFooterCount">0 opération(s)</span>
        </div>
      </div>
    </div>

  </div>

  <div id="toast">Copié dans le presse-papier !</div>

  <!-- Embedded SheetJS Library -->
  <script>
  ${xlsxScriptContent}
  </script>

  <!-- Application Logic -->
  <script>
    // State
    let rawTransactions = [];
    let currentFiltered = { expenses: [], receipts: [], all: [] };
    let fuelManualOverrides = new Map(); // id -> boolean
    let receiptVatOverrides = new Map(); // id -> boolean

    // Formatting helpers
    const formatEUR = (num) => {
      return new Intl.NumberFormat('fr-FR', {
        style: 'currency',
        currency: 'EUR',
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
      }).format(num || 0);
    };

    const formatImpots = (num) => {
      return Math.round(num || 0).toLocaleString('fr-FR') + ' €';
    };

    function showToast(msg) {
      const toast = document.getElementById('toast');
      toast.innerText = msg;
      toast.classList.add('show');
      setTimeout(() => toast.classList.remove('show'), 2000);
    }

    function copyValue(elementId) {
      const el = document.getElementById(elementId);
      if (!el) return;
      const text = el.innerText.replace(/[^0-9,-]/g, '').replace(',', '.').trim();
      navigator.clipboard.writeText(text).then(() => {
        showToast('Montant copié : ' + text);
      }).catch(() => {
        showToast('Copié : ' + el.innerText);
      });
    }

    // Date parsing
    function parseQontoDate(val) {
      if (!val) return null;
      if (val instanceof Date) {
        return {
          day: val.getDate(),
          month: val.getMonth() + 1,
          year: val.getFullYear(),
          formatted: String(val.getDate()).padStart(2, '0') + '/' + String(val.getMonth() + 1).padStart(2, '0') + '/' + val.getFullYear()
        };
      }
      if (typeof val === 'number') {
        const d = new Date(Math.round((val - 25569) * 86400 * 1000));
        return {
          day: d.getDate(),
          month: d.getMonth() + 1,
          year: d.getFullYear(),
          formatted: String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth() + 1).padStart(2, '0') + '/' + d.getFullYear()
        };
      }
      const str = String(val).trim();
      // DD-MM-YYYY or DD/MM/YYYY
      const m1 = str.match(/^(\\d{1,2})[-/](\\d{1,2})[-/](\\d{4})/);
      if (m1) {
        return {
          day: parseInt(m1[1], 10),
          month: parseInt(m1[2], 10),
          year: parseInt(m1[3], 10),
          formatted: m1[1].padStart(2, '0') + '/' + m1[2].padStart(2, '0') + '/' + m1[3]
        };
      }
      // YYYY-MM-DD
      const m2 = str.match(/^(\\d{4})[-/](\\d{1,2})[-/](\\d{1,2})/);
      if (m2) {
        return {
          day: parseInt(m2[3], 10),
          month: parseInt(m2[2], 10),
          year: parseInt(m2[1], 10),
          formatted: m2[3].padStart(2, '0') + '/' + m2[2].padStart(2, '0') + '/' + m2[1]
        };
      }
      return null;
    }

    function initDefaultDate() {
      const now = new Date();
      let prevMonth = now.getMonth(); // 0 is Jan, so getMonth() is index of previous month (1-indexed)
      let prevYear = now.getFullYear();
      if (prevMonth === 0) {
        prevMonth = 12;
        prevYear -= 1;
      }
      document.getElementById('monthSelect').value = prevMonth;
      document.getElementById('yearInput').value = prevYear;
    }

    // Fuel detection: check if subcategory = 'carburant' (case-insensitive)
    function isFuelTransaction(row, id) {
      if (fuelManualOverrides.has(id)) {
        return fuelManualOverrides.get(id);
      }
      const subcat = String(row['Sous-catégorie de trésorerie'] || row['Sous-catégorie'] || row.subcat || '').trim().toLowerCase();
      const cat = String(row['Catégorie de trésorerie'] || row['Catégorie'] || row.cat || '').trim().toLowerCase();
      return subcat === 'carburant' || subcat.includes('carburant') || cat === 'carburant';
    }

    // Detect receipts that should NOT carry VAT by default (internal transfers, bank interest, etc.)
    function getReceiptNonVatReason(t) {
      if (t.isOwnIban || (t.reference && t.reference.toLowerCase().includes('virement interne'))) {
        return 'Virement interne';
      }
      if (t.paymentMethod && t.paymentMethod.toLowerCase() === 'rémunération') {
        return 'Rémunération';
      }
      const catLower = (t.cat || '').toLowerCase();
      if (catLower === 'frais bancaires' || catLower === 'placements') {
        return 'Hors TVA';
      }
      return '';
    }

    function isReceiptVatEnabled(t) {
      if (receiptVatOverrides.has(t.id)) {
        return receiptVatOverrides.get(t.id);
      }
      if (Math.abs(Number(t.tva) || 0) <= 0) {
        return false;
      }
      return getReceiptNonVatReason(t) === '';
    }

    // Process file (supports .xls, .xlsx, .csv, and .zip)
    function handleFile(file) {
      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const data = new Uint8Array(e.target.result);
          let workbook;
          let displayName = file.name;

          // Check if file is a ZIP archive (.zip or magic bytes PK = 0x50 0x4B)
          const isZip = file.name.toLowerCase().endsWith('.zip') || (data.length > 4 && data[0] === 0x50 && data[1] === 0x4B);

          if (isZip) {
            try {
              const cfb = XLSX.CFB.read(data, { type: 'array' });
              // Look for spreadsheet files in zip
              const validEntries = (cfb.FileIndex || []).filter(f => {
                const name = (f.name || '').toLowerCase();
                return !name.startsWith('__macosx') && !name.startsWith('.') &&
                       (name.endsWith('.xls') || name.endsWith('.xlsx') || name.endsWith('.csv'));
              });

              if (validEntries.length === 0) {
                alert('L\\'archive ZIP ne contient aucun fichier Excel (.xls, .xlsx) ou CSV.');
                return;
              }

              const targetEntry = validEntries[0];
              displayName = targetEntry.name + ' (extrait de ' + file.name + ')';
              workbook = XLSX.read(targetEntry.content, { type: 'array' });
            } catch (zipErr) {
              console.warn('Tentative de lecture directe XLSX pour archive :', zipErr);
              workbook = XLSX.read(data, { type: 'array' });
            }
          } else {
            workbook = XLSX.read(data, { type: 'array' });
          }

          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const json = XLSX.utils.sheet_to_json(worksheet);

          if (!json || json.length === 0) {
            alert('Le fichier sélectionné ne contient aucune ligne de données.');
            return;
          }

          fuelManualOverrides.clear();
          receiptVatOverrides.clear();

          const ownIbans = new Set();
          json.forEach(r => {
            const acctIban = String(r['IBAN du compte'] || r['ID du compte'] || '').trim();
            if (acctIban) ownIbans.add(acctIban);
          });

          rawTransactions = json.map((r, index) => {
            const dateParsed = parseQontoDate(r['Date de la valeur (local)'] || r['Date de l\\'opération (local)'] || r['Date de la valeur (UTC)'] || r['Date']);
            const ttc = Number(r['Montant total (TTC)'] ?? r['Montant (TTC)'] ?? r['Montant'] ?? 0);
            const ht = Number(r['Montant total (HT)'] ?? r['Montant (HT)'] ?? 0);
            
            // STRICTLY TRUST QONTO FOR TVA: If empty or 0 or undefined, TVA is 0!
            const rawTvaVal = r['Montant total de la TVA'] ?? r['Montant de la TVA'] ?? 0;
            const tva = (rawTvaVal !== '' && rawTvaVal !== null && rawTvaVal !== undefined) ? Number(rawTvaVal) : 0;

            const counterparty = r['Nom de la contrepartie'] || r['Contrepartie'] || 'Sans nom';
            const counterpartyIban = String(r['IBAN de la contrepartie'] || '').trim();
            const paymentMethod = String(r['Méthode de paiement'] || '').trim();
            const reference = String(r['Référence'] || '').trim();
            const cat = r['Catégorie de trésorerie'] || r['Catégorie'] || '';
            const subcat = r['Sous-catégorie de trésorerie'] || r['Sous-catégorie'] || '';
            const status = r['Statut'] || 'Exécuté';
            const id = r['Identifiant de transaction'] || ('tx_' + index);

            return {
              id,
              raw: r,
              dateParsed,
              ttc,
              ht,
              tva,
              counterparty,
              counterpartyIban,
              isOwnIban: counterpartyIban !== '' && ownIbans.has(counterpartyIban),
              paymentMethod,
              reference,
              cat,
              subcat,
              status
            };
          });

          // Show info in UI
          document.getElementById('fileNameBadge').innerText = displayName + ' (' + rawTransactions.length + ' opérations)';
          document.getElementById('fileLoadedInfo').style.display = 'block';
          document.getElementById('dropzoneTitle').innerText = 'Fichier chargé : ' + displayName;
          document.getElementById('dropzoneDesc').innerText = 'Glissez un autre fichier pour remplacer';

          // Detect months
          buildQuickMonthButtons();

          // Display controls and cards
          document.getElementById('controlsCard').style.display = 'flex';
          document.getElementById('kpiGrid').style.display = 'grid';
          document.getElementById('impotsCard').style.display = 'flex';
          document.getElementById('tablesContainer').style.display = 'block';

          // Auto-select best matching month
          autoSelectBestMonth();

          // Calculate
          calculateAndRender();

        } catch (err) {
          console.error(err);
          alert('Erreur lors de la lecture du fichier : ' + err.message);
        }
      };
      reader.readAsArrayBuffer(file);
    }

    function buildQuickMonthButtons() {
      const monthsMap = new Map();
      rawTransactions.forEach(t => {
        if (t.dateParsed && t.status === 'Exécuté') {
          const key = t.dateParsed.year + '-' + String(t.dateParsed.month).padStart(2, '0');
          monthsMap.set(key, (monthsMap.get(key) || 0) + 1);
        }
      });

      const container = document.getElementById('quickMonthBadges');
      container.innerHTML = '';

      const monthNames = ['', 'Jan', 'Fév', 'Mars', 'Avr', 'Mai', 'Juin', 'Juil', 'Août', 'Sept', 'Oct', 'Nov', 'Déc'];

      Array.from(monthsMap.keys()).sort().reverse().forEach(key => {
        const [yr, mo] = key.split('-').map(Number);
        const count = monthsMap.get(key);
        const badge = document.createElement('button');
        badge.className = 'month-badge';
        badge.innerText = monthNames[mo] + ' ' + yr + ' (' + count + ')';
        badge.dataset.year = yr;
        badge.dataset.month = mo;
        badge.onclick = function() {
          document.getElementById('monthSelect').value = mo;
          document.getElementById('yearInput').value = yr;
          updateActiveBadge();
          calculateAndRender();
        };
        container.appendChild(badge);
      });
    }

    function updateActiveBadge() {
      const selMo = parseInt(document.getElementById('monthSelect').value, 10);
      const selYr = parseInt(document.getElementById('yearInput').value, 10);
      document.querySelectorAll('.month-badge').forEach(b => {
        const bMo = parseInt(b.dataset.month, 10);
        const bYr = parseInt(b.dataset.year, 10);
        if (bMo === selMo && bYr === selYr) {
          b.classList.add('active');
        } else {
          b.classList.remove('active');
        }
      });
    }

    function autoSelectBestMonth() {
      const selMo = parseInt(document.getElementById('monthSelect').value, 10);
      const selYr = parseInt(document.getElementById('yearInput').value, 10);

      // Check if current selection has transactions
      const hasCurrent = rawTransactions.some(t => t.dateParsed && t.dateParsed.month === selMo && t.dateParsed.year === selYr && t.status === 'Exécuté');
      if (!hasCurrent) {
        const months = [];
        rawTransactions.forEach(t => {
          if (t.dateParsed && t.status === 'Exécuté') {
            months.push(t.dateParsed.year * 100 + t.dateParsed.month);
          }
        });
        if (months.length > 0) {
          months.sort((a, b) => b - a);
          const best = months[0];
          const bestYr = Math.floor(best / 100);
          const bestMo = best % 100;
          document.getElementById('monthSelect').value = bestMo;
          document.getElementById('yearInput').value = bestYr;
        }
      }
      updateActiveBadge();
    }

    // Calculation engine
    function calculateAndRender() {
      if (!rawTransactions || rawTransactions.length === 0) return;

      const targetMonth = parseInt(document.getElementById('monthSelect').value, 10);
      const targetYear = parseInt(document.getElementById('yearInput').value, 10);
      const fuelRule = document.getElementById('enforceFuelRule').checked;

      updateActiveBadge();

      // Filter transactions for chosen month/year and executed status
      const monthOps = rawTransactions.filter(t => {
        if (t.status !== 'Exécuté') return false;
        return t.dateParsed && t.dateParsed.month === targetMonth && t.dateParsed.year === targetYear;
      });

      let totalExpensesTTC = 0;
      let totalExpensesHT = 0;
      let rawExpensesTVA = 0;
      let totalDeductibleTVA = 0;
      let fuelTvaExcludedTotal = 0;
      let fuelCount = 0;

      let totalIncomeTTC = 0;
      let totalIncomeHT = 0;
      let totalTaxableIncomeHT = 0;
      let totalCollectedTVA = 0;

      const expensesList = [];
      const receiptsList = [];
      const allList = [];

      monthOps.forEach(t => {
        const isFuel = isFuelTransaction(t, t.id);

        if (t.ttc < 0) {
          // Dépense
          const absTtc = Math.abs(t.ttc);
          // Strictly trust Qonto for TVA!
          const absTva = Math.abs(Number(t.tva) || 0);
          const absHt = (t.ht && t.ht !== 0) ? Math.abs(t.ht) : (absTtc - absTva);

          let dedTva = absTva;
          let isFuelApplied = false;

          // Fuel rule: count only 80% of fuel VAT
          if (isFuel) {
            fuelCount++;
            if (fuelRule) {
              dedTva = absTva * 0.8;
              fuelTvaExcludedTotal += (absTva * 0.2);
              isFuelApplied = true;
            }
          }

          totalExpensesTTC += absTtc;
          totalExpensesHT += absHt;
          rawExpensesTVA += absTva;
          totalDeductibleTVA += dedTva;

          const item = {
            ...t,
            absTtc,
            absHt,
            absTva,
            dedTva,
            isFuel,
            isFuelApplied
          };
          expensesList.push(item);
          allList.push({ ...item, type: 'expense' });

        } else if (t.ttc > 0) {
          // Encaissement
          const absTtc = t.ttc;
          const rawAbsTva = Math.abs(Number(t.tva) || 0);
          const vatEnabled = isReceiptVatEnabled(t);
          const absTva = vatEnabled ? rawAbsTva : 0;
          const absHt = vatEnabled
            ? ((t.ht && t.ht > 0) ? t.ht : (absTtc - absTva))
            : absTtc;
          const nonVatReason = getReceiptNonVatReason(t);

          totalIncomeTTC += absTtc;
          totalIncomeHT += absHt;
          totalCollectedTVA += absTva;

          if (absTva > 0) {
            totalTaxableIncomeHT += absHt;
          }

          const item = {
            ...t,
            absTtc,
            absHt,
            absTva,
            rawAbsTva,
            vatEnabled,
            nonVatReason,
            hasTva: absTva > 0
          };
          receiptsList.push(item);
          allList.push({ ...item, type: 'receipt' });
        }
      });

      currentFiltered = {
        expenses: expensesList,
        receipts: receiptsList,
        all: allList
      };

      // Calculate Net VAT
      const netVat = totalCollectedTVA - totalDeductibleTVA;

      // Update KPI Cards
      const netVatCard = document.getElementById('netVatCard');
      const netVatTitle = document.getElementById('netVatTitle');
      const netVatBadge = document.getElementById('netVatBadge');
      const netVatAmount = document.getElementById('netVatAmount');

      if (netVat > 0) {
        netVatCard.className = 'kpi-card net';
        netVatTitle.innerText = 'TVA nette à payer';
        netVatBadge.className = 'kpi-badge badge-purple';
        netVatBadge.innerText = 'À payer';
        netVatAmount.innerText = formatEUR(netVat);
        netVatAmount.style.color = '#5925dc';
      } else if (netVat < 0) {
        netVatCard.className = 'kpi-card credit';
        netVatTitle.innerText = 'Crédit de TVA';
        netVatBadge.className = 'kpi-badge badge-green';
        netVatBadge.innerText = 'Crédit à reporter';
        netVatAmount.innerText = formatEUR(Math.abs(netVat));
        netVatAmount.style.color = '#10b981';
      } else {
        netVatCard.className = 'kpi-card net';
        netVatTitle.innerText = 'TVA nette';
        netVatBadge.className = 'kpi-badge';
        netVatBadge.innerText = 'Nulle';
        netVatAmount.innerText = '0,00 €';
        netVatAmount.style.color = 'inherit';
      }

      document.getElementById('kpiSubCollected').innerText = '+' + formatEUR(totalCollectedTVA);
      document.getElementById('kpiSubDeductible').innerText = '-' + formatEUR(totalDeductibleTVA);

      // Recettes Card: MAIN NUMBER IS TOTAL INCOME TTC!
      document.getElementById('totalIncomeTTC').innerText = formatEUR(totalIncomeTTC);
      document.getElementById('incomeVatQonto').innerText = formatEUR(totalCollectedTVA);
      document.getElementById('totalIncomeHT').innerText = formatEUR(totalIncomeHT);
      document.getElementById('totalIncomeTaxableHT').innerText = formatEUR(totalTaxableIncomeHT);

      // Dépenses Card: MAIN NUMBER IS TOTAL EXPENSES TTC (accumulation des moins)!
      document.getElementById('totalExpensesTTC').innerText = formatEUR(totalExpensesTTC);
      document.getElementById('expensesVatDeductible').innerText = formatEUR(totalDeductibleTVA);
      document.getElementById('totalExpensesHT').innerText = formatEUR(totalExpensesHT);
      document.getElementById('rawExpensesTVA').innerText = formatEUR(rawExpensesTVA);

      // Fuel Notice Alert
      const fuelAlert = document.getElementById('fuelAlertBox');
      if (fuelCount > 0 && fuelRule) {
        fuelAlert.style.display = 'flex';
        document.getElementById('fuelAlertText').innerHTML = 
          '<strong>' + fuelCount + ' opération(s) de sous-catégorie Carburant détectée(s) :</strong> ' +
          'Seule <strong>80% de la TVA</strong> a été comptabilisée dans la TVA déductible (-' + formatEUR(fuelTvaExcludedTotal) + ' exclus conformément au CGI).';
      } else {
        fuelAlert.style.display = 'none';
      }

      // Impôts Report Card
      const baseHTForImpots = totalTaxableIncomeHT > 0 ? totalTaxableIncomeHT : (totalCollectedTVA > 0 ? totalCollectedTVA * 5 : 0);
      document.getElementById('impotsBaseHT').innerText = formatImpots(baseHTForImpots);
      document.getElementById('impotsTvaDeductible').innerText = formatImpots(totalDeductibleTVA);

      // Counts in tabs
      document.getElementById('countDepenses').innerText = expensesList.length;
      document.getElementById('countRecettes').innerText = receiptsList.length;
      document.getElementById('countAll').innerText = allList.length;

      // Render Tables
      renderTables();
    }

    function renderTables() {
      const search = (document.getElementById('tableSearch').value || '').toLowerCase().trim();

      // Dépenses Table
      const dBody = document.getElementById('depensesTableBody');
      dBody.innerHTML = '';
      let sumD_TTC = 0;
      let sumD_TVA = 0;

      const filteredExpenses = currentFiltered.expenses.filter(item => {
        if (!search) return true;
        return (item.counterparty || '').toLowerCase().includes(search) ||
               (item.cat || '').toLowerCase().includes(search) ||
               (item.subcat || '').toLowerCase().includes(search);
      });

      if (filteredExpenses.length === 0) {
        dBody.innerHTML = '<tr><td colspan="8" class="empty-state"><div class="empty-icon">🧾</div>Aucune dépense pour ce mois</td></tr>';
      } else {
        filteredExpenses.forEach(item => {
          sumD_TTC += item.absTtc;
          sumD_TVA += item.dedTva;

          const tr = document.createElement('tr');
          const catDisplay = item.cat + (item.subcat ? ' / ' + item.subcat : '');
          
          const fuelCheckboxHtml = \`
            <label class="fuel-checkbox-btn \${item.isFuel ? 'checked' : ''}" title="Cliquer pour (dé)cocher la règle carburant 80%">
              <input type="checkbox" \${item.isFuel ? 'checked' : ''} onchange="toggleFuel('\${item.id}', this.checked)">
              <span>\${item.isFuel ? '⛽ Carburant' : 'Non carburant'}</span>
            </label>
          \`;

          let tvaRetenueDetail = formatEUR(item.dedTva);
          if (item.isFuel && item.isFuelApplied) {
            tvaRetenueDetail += ' <span style="font-size:0.75rem; color:var(--text-muted);">(80% de ' + formatEUR(item.absTva) + ')</span>';
          }

          tr.innerHTML = \`
            <td>\${item.dateParsed ? item.dateParsed.formatted : '-'}</td>
            <td><strong>\${escapeHtml(item.counterparty)}</strong></td>
            <td><span style="color:var(--text-muted);">\${escapeHtml(catDisplay || '-')}</span></td>
            <td class="text-right num" style="color:var(--danger); font-weight:600;">-\${formatEUR(item.absTtc)}</td>
            <td class="text-right num">\${formatEUR(item.absHt)}</td>
            <td class="text-right num">\${formatEUR(item.absTva)}</td>
            <td class="text-right num" style="font-weight:600; color: #b91c1c;">\${tvaRetenueDetail}</td>
            <td class="text-center">\${fuelCheckboxHtml}</td>
          \`;
          dBody.appendChild(tr);
        });
      }

      document.getElementById('depensesFooterCount').innerText = filteredExpenses.length + ' opération(s) trouvée(s)';
      document.getElementById('depensesFooterTotals').innerText = 'Total TTC : ' + formatEUR(sumD_TTC) + ' | Total TVA Déductible : ' + formatEUR(sumD_TVA);

      // Recettes Table
      const rBody = document.getElementById('recettesTableBody');
      rBody.innerHTML = '';
      let sumR_TTC = 0;
      let sumR_HT = 0;
      let sumR_TVA = 0;

      const filteredReceipts = currentFiltered.receipts.filter(item => {
        if (!search) return true;
        return (item.counterparty || '').toLowerCase().includes(search) ||
               (item.cat || '').toLowerCase().includes(search);
      });

      if (filteredReceipts.length === 0) {
        rBody.innerHTML = '<tr><td colspan="7" class="empty-state"><div class="empty-icon">💰</div>Aucun encaissement pour ce mois</td></tr>';
      } else {
        filteredReceipts.forEach(item => {
          sumR_TTC += item.absTtc;
          sumR_HT += item.absHt;
          sumR_TVA += item.absTva;

          const tr = document.createElement('tr');
          if (!item.hasTva) {
            tr.className = 'row-zero-tva';
          }

          let tvaCellHtml = formatEUR(item.absTva);
          if (!item.vatEnabled && item.rawAbsTva > 0) {
            tvaCellHtml = '<span style="text-decoration:line-through; color:var(--text-muted); font-size:0.75rem; margin-right:6px;">' + formatEUR(item.rawAbsTva) + '</span>' + formatEUR(0);
          }

          let statusControlHtml = '';
          if (item.rawAbsTva > 0) {
            let vatLabel = '';
            if (item.vatEnabled) {
              const rate = item.absHt > 0 ? Math.round((item.absTva / item.absHt) * 1000) / 10 : 0;
              vatLabel = 'TVA ' + (rate > 0 ? String(rate).replace('.', ',') + '%' : '') + ' (' + formatEUR(item.absTva) + ')';
            } else {
              vatLabel = (item.nonVatReason || 'Hors TVA') + ' (0 €)';
            }
            statusControlHtml = \`
              <label class="vat-checkbox-btn \${item.vatEnabled ? 'checked' : ''}" title="Cliquer pour inclure ou exclure la TVA de cet encaissement">
                <input type="checkbox" \${item.vatEnabled ? 'checked' : ''} onchange="toggleReceiptVat('\${item.id}', this.checked)">
                <span>\${vatLabel}</span>
              </label>
            \`;
          } else {
            statusControlHtml = '<span class="status-badge badge-amber">TVA 0 € (Qonto)</span>';
          }

          tr.innerHTML = \`
            <td>\${item.dateParsed ? item.dateParsed.formatted : '-'}</td>
            <td><strong>\${escapeHtml(item.counterparty)}</strong></td>
            <td><span style="color:var(--text-muted);">\${escapeHtml(item.cat || '-')}</span></td>
            <td class="text-right num" style="color:var(--success); font-weight:600;">+\${formatEUR(item.absTtc)}</td>
            <td class="text-right num">\${formatEUR(item.absHt)}</td>
            <td class="text-right num" style="font-weight:600; color: \${item.hasTva ? '#0284c7' : 'var(--text-muted)'};">\${tvaCellHtml}</td>
            <td class="text-center">\${statusControlHtml}</td>
          \`;
          rBody.appendChild(tr);
        });
      }

      document.getElementById('recettesFooterCount').innerText = filteredReceipts.length + ' opération(s) trouvée(s)';
      document.getElementById('recettesFooterTotals').innerText = 'Total TTC : ' + formatEUR(sumR_TTC) + ' | TVA Encaissée : ' + formatEUR(sumR_TVA);

      // All Transactions Table
      const aBody = document.getElementById('allTableBody');
      aBody.innerHTML = '';
      const filteredAll = currentFiltered.all.filter(item => {
        if (!search) return true;
        return (item.counterparty || '').toLowerCase().includes(search) ||
               (item.cat || '').toLowerCase().includes(search);
      });

      if (filteredAll.length === 0) {
        aBody.innerHTML = '<tr><td colspan="7" class="empty-state">Aucune opération</td></tr>';
      } else {
        filteredAll.forEach(item => {
          const tr = document.createElement('tr');
          const isExp = item.type === 'expense';
          const typeBadge = isExp 
            ? '<span class="status-badge badge-red">Dépense</span>'
            : '<span class="status-badge badge-blue">Recette</span>';

          const tvaVal = isExp ? item.dedTva : item.absTva;

          tr.innerHTML = \`
            <td>\${item.dateParsed ? item.dateParsed.formatted : '-'}</td>
            <td><strong>\${escapeHtml(item.counterparty)}</strong></td>
            <td>\${typeBadge}</td>
            <td><span style="color:var(--text-muted);">\${escapeHtml(item.cat || '-')}</span></td>
            <td class="text-right num" style="font-weight:600; color:\${isExp ? 'var(--danger)' : 'var(--success)'}">
              \${isExp ? '-' : '+'}\${formatEUR(item.absTtc)}
            </td>
            <td class="text-right num">\${formatEUR(tvaVal)}</td>
            <td class="text-center">
              \${item.isFuel ? '<span class="status-badge badge-amber">80% Carburant</span>' : (tvaVal === 0 ? '<span class="status-badge" style="background:#f1f5f9;color:#64748b;">TVA 0 €</span>' : '<span class="status-badge badge-green">TVA retenue</span>')}
            </td>
          \`;
          aBody.appendChild(tr);
        });
      }
      document.getElementById('allFooterCount').innerText = filteredAll.length + ' opération(s)';
    }

    function toggleFuel(id, forceValue) {
      if (typeof forceValue === 'boolean') {
        fuelManualOverrides.set(id, forceValue);
      } else {
        const item = currentFiltered.expenses.find(e => e.id === id);
        const currentVal = item ? item.isFuel : false;
        fuelManualOverrides.set(id, !currentVal);
      }
      calculateAndRender();
      const isNow = fuelManualOverrides.get(id);
      showToast(isNow ? '⛽ Ligne cochée en Carburant (TVA 80%)' : 'Ligne décochée (TVA standard 100%)');
    }

    function toggleReceiptVat(id, forceValue) {
      if (typeof forceValue === 'boolean') {
        receiptVatOverrides.set(id, forceValue);
      } else {
        const item = currentFiltered.receipts.find(r => r.id === id);
        const currentVal = item ? item.vatEnabled : false;
        receiptVatOverrides.set(id, !currentVal);
      }
      calculateAndRender();
      const isNow = receiptVatOverrides.get(id);
      showToast(isNow ? '✓ TVA incluse sur cet encaissement' : 'TVA exclue (0 €) sur cet encaissement');
    }

    function escapeHtml(str) {
      return String(str || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }

    // Event listeners
    document.addEventListener('DOMContentLoaded', () => {
      initDefaultDate();

      const dropzone = document.getElementById('dropzone');
      const fileInput = document.getElementById('fileInput');

      dropzone.addEventListener('click', () => fileInput.click());

      dropzone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropzone.classList.add('dragover');
      });

      dropzone.addEventListener('dragleave', () => {
        dropzone.classList.remove('dragover');
      });

      dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.classList.remove('dragover');
        if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
          handleFile(e.dataTransfer.files[0]);
        }
      });

      fileInput.addEventListener('change', (e) => {
        if (e.target.files && e.target.files.length > 0) {
          handleFile(e.target.files[0]);
        }
      });

      document.getElementById('applyPeriodBtn').addEventListener('click', () => {
        calculateAndRender();
      });

      document.getElementById('monthSelect').addEventListener('change', () => {
        calculateAndRender();
      });

      document.getElementById('yearInput').addEventListener('change', () => {
        calculateAndRender();
      });

      document.getElementById('enforceFuelRule').addEventListener('change', () => {
        calculateAndRender();
      });

      document.getElementById('tableSearch').addEventListener('input', () => {
        renderTables();
      });

      // Tabs
      document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.addEventListener('click', () => {
          document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
          document.querySelectorAll('.tab-content').forEach(c => c.classList.remove('active'));
          btn.classList.add('active');
          const target = document.getElementById(btn.dataset.tab);
          if (target) target.classList.add('active');
        });
      });

      // Try auto-loading existing sample file if present
      fetch('2026-09-19_10-19-10_ei_-_grolleau_lenaic_0.xls')
        .then(res => {
          if (!res.ok) throw new Error('Not found');
          return res.arrayBuffer();
        })
        .then(ab => {
          const fakeFile = new File([ab], '2026-09-19_10-19-10_ei_-_grolleau_lenaic_0.xls');
          handleFile(fakeFile);
        })
        .catch(() => {
          // If opened locally via file:// protocol
        });
    });
  </script>
</body>
</html>
`;

fs.writeFileSync(path.join(__dirname, 'index.html'), htmlContent, 'utf8');
console.log('Successfully updated index.html with subcategory carburant checkbox button!');
