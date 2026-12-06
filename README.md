<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>APPL Min-Max Inventory Tracker</title>
  <!-- Tailwind CSS CDN -->
  <script src="https://cdn.tailwindcss.com"></script>
  <!-- SheetJS (xlsx) CDN for Excel/CSV Import & Export -->
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <!-- jsPDF & AutoTable CDN for direct PDF generation on Print PO List -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js"></script>
  <!-- Google Fonts: Inter -->
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <script>
    tailwind.config = {
      theme: {
        extend: {
          fontFamily: {
            sans: ['Inter', 'system-ui', '-apple-system', 'sans-serif'],
          },
        }
      }
    };
  </script>
  <style>
    body {
      font-family: 'Inter', system-ui, -apple-system, sans-serif;
    }
    .tabular-nums {
      font-variant-numeric: tabular-nums;
    }
    .table-scroll::-webkit-scrollbar {
      height: 8px;
      width: 8px;
    }
    .table-scroll::-webkit-scrollbar-track {
      background: #f1f5f9;
      border-radius: 4px;
    }
    .table-scroll::-webkit-scrollbar-thumb {
      background: #cbd5e1;
      border-radius: 4px;
    }
    .table-scroll::-webkit-scrollbar-thumb:hover {
      background: #94a3b8;
    }
    input[type=number]::-webkit-inner-spin-button,
    input[type=number]::-webkit-outer-spin-button {
      -webkit-appearance: none;
      margin: 0;
    }
    input[type=number] {
      -moz-appearance: textfield;
    }
    @media print {
      body * {
        visibility: hidden;
      }
      #printArea, #printArea * {
        visibility: visible;
      }
      #printArea {
        position: absolute;
        left: 0;
        top: 0;
        width: 100%;
        background: white !important;
        padding: 0 !important;
        margin: 0 !important;
        box-shadow: none !important;
      }
      .no-print {
        display: none !important;
      }
    }
  </style>
</head>
<body class="bg-slate-50 text-slate-800 min-h-screen flex flex-col">

  <!-- Top Navigation Header -->
  <header class="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm no-print">
    <div class="max-w-[1600px] mx-auto px-4 sm:px-6 py-3.5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
      <!-- Brand / Title -->
      <div class="flex items-center gap-3">
        <div class="w-10 h-10 rounded-xl bg-teal-600 text-white flex items-center justify-center shadow-sm shrink-0">
          <svg class="w-6 h-6" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24">
            <path stroke-linecap="round" stroke-linejoin="round" d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-3 7h3m-3 4h3m-6-4h.01M9 16h.01" />
          </svg>
        </div>
        <div>
          <h1 class="text-lg sm:text-xl font-bold text-slate-900 leading-tight tracking-tight">APPL Min-Max Inventory Tracker</h1>
          <p class="text-xs sm:text-sm text-slate-500">Pharmacy Stock Control &amp; Reorder Planning &bull; <span id="sheetBadge" class="font-medium text-teal-700">P4 26 FINAL</span></p>
        </div>
      </div>

      <!-- Quick Action Buttons -->
      <div class="flex flex-wrap items-center gap-2">
        <button type="button" onclick="openItemModal()" class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-teal-600 hover:bg-teal-700 text-white text-sm font-medium shadow-sm transition cursor-pointer">
          <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M12 4v16m8-8H4"/></svg>
          <span>Add Item</span>
        </button>

        <label class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-300 text-sm font-semibold shadow-sm transition cursor-pointer" title="Import PhIS Stock Balance Excel to review &amp; update stock or include new items">
          <svg class="w-4 h-4 text-amber-600" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12"/></svg>
          <span>Import Stock Excel</span>
          <input type="file" id="excelImportInput" accept=".xlsx,.xls,.csv" class="hidden" onchange="handleExcelImport(event)" />
        </label>

        <label class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-800 border border-indigo-300 text-sm font-semibold shadow-sm transition cursor-pointer" title="Import Usage Excel (e.g. JAN TO APR) to review &amp; update Monthly Usage from Average Usage Quantity">
          <svg class="w-4 h-4 text-indigo-600" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 19v-6a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2a2 2 0 002-2zm0 0V9a2 2 0 012-2h2a2 2 0 012 2v10m-6 0a2 2 0 002 2h2a2 2 0 002-2m0 0V5a2 2 0 012-2h2a2 2 0 012 2v14a2 2 0 01-2 2h-2a2 2 0 01-2-2z"/></svg>
          <span>Import Usage Excel</span>
          <input type="file" id="usageExcelImportInput" accept=".xlsx,.xls,.csv" class="hidden" onchange="handleUsageExcelImport(event)" />
        </label>

        <button type="button" onclick="exportToExcel(false)" class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-medium shadow-sm transition cursor-pointer">
          <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/></svg>
          <span>Export Excel</span>
        </button>

        <button type="button" onclick="pushStateToGithub(true)" id="githubQuickPushBtn" title="Commit current inventory snapshot to GitHub now" class="hidden items-center gap-1.5 px-3 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer">
          <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12"/></svg>
          <span>Save to GitHub</span>
        </button>

        <button type="button" onclick="manualSaveNow()" id="manualSaveBtn" title="Save changes to browser storage and sync to GitHub if connected" class="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-slate-800 hover:bg-slate-900 text-white text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer">
          <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M8 7H5a2 2 0 00-2 2v9a2 2 0 002 2h14a2 2 0 002-2V9a2 2 0 00-2-2h-3m-1 4l-3 3m0 0l-3-3m3 3V4"/></svg>
          <span id="saveStatusText">Saved</span>
        </button>

        <button type="button" onclick="openGithubModal()" id="githubStatusBtn" title="Configure GitHub repository JSON persistence" class="inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-slate-100 hover:bg-slate-200/80 text-slate-700 border border-slate-300 text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer">
          <span id="githubStatusDot" class="w-2.5 h-2.5 rounded-full bg-slate-400 shrink-0"></span>
          <span id="githubStatusLabel">Local Mode</span>
        </button>
      </div>
    </div>
  </header>

  <!-- Main Content Container -->
  <main class="max-w-[1600px] w-full mx-auto px-4 sm:px-6 py-5 flex-1 space-y-5">

    <!-- KPI Summary Bar (5 clickable filter cards) -->
    <section class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3 sm:gap-4 no-print">
      <button type="button" onclick="applyKpiFilter('all')" id="kpi-all" class="kpi-card text-left bg-white p-4 rounded-xl border-2 border-slate-200 hover:border-teal-400 shadow-sm transition cursor-pointer">
        <div class="flex items-center justify-between">
          <span class="text-xs font-semibold uppercase tracking-wider text-slate-500">Total Items</span>
          <span class="w-7 h-7 rounded-lg bg-slate-100 text-slate-600 flex items-center justify-center">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M19 11H5m14 0a2 2 0 012 2v6a2 2 0 01-2 2H5a2 2 0 01-2-2v-6a2 2 0 012-2m14 0V9a2 2 0 00-2-2M5 11V9a2 2 0 012-2m0 0V5a2 2 0 012-2h6a2 2 0 012 2v2M7 7h10"/></svg>
          </span>
        </div>
        <div class="mt-2 flex items-baseline gap-2">
          <span id="statTotal" class="text-2xl font-bold text-slate-900 tabular-nums">0</span>
          <span class="text-xs text-slate-500">SKUs tracked</span>
        </div>
      </button>

      <button type="button" onclick="applyKpiFilter('critical')" id="kpi-critical" class="kpi-card text-left bg-white p-4 rounded-xl border-2 border-slate-200 hover:border-rose-400 shadow-sm transition cursor-pointer">
        <div class="flex items-center justify-between">
          <span class="text-xs font-semibold uppercase tracking-wider text-rose-600">Critical (&lt;1 mo / TB)</span>
          <span class="w-7 h-7 rounded-lg bg-rose-100 text-rose-600 flex items-center justify-center">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"/></svg>
          </span>
        </div>
        <div class="mt-2 flex items-baseline gap-2">
          <span id="statCritical" class="text-2xl font-bold text-rose-600 tabular-nums">0</span>
          <span class="text-xs text-rose-500 font-medium">Immediate action</span>
        </div>
      </button>

      <button type="button" onclick="applyKpiFilter('low')" id="kpi-low" class="kpi-card text-left bg-white p-4 rounded-xl border-2 border-slate-200 hover:border-amber-400 shadow-sm transition cursor-pointer">
        <div class="flex items-center justify-between">
          <span class="text-xs font-semibold uppercase tracking-wider text-amber-600">Below Buffer (1–2 mo)</span>
          <span class="w-7 h-7 rounded-lg bg-amber-100 text-amber-600 flex items-center justify-center">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>
          </span>
        </div>
        <div class="mt-2 flex items-baseline gap-2">
          <span id="statLow" class="text-2xl font-bold text-amber-600 tabular-nums">0</span>
          <span class="text-xs text-slate-500">Monitor closely</span>
        </div>
      </button>

      <button type="button" onclick="applyKpiFilter('healthy_over')" id="kpi-healthy_over" class="kpi-card text-left bg-white p-4 rounded-xl border-2 border-slate-200 hover:border-emerald-400 shadow-sm transition cursor-pointer">
        <div class="flex items-center justify-between">
          <span class="text-xs font-semibold uppercase tracking-wider text-emerald-600">Healthy / Overstock</span>
          <span class="w-7 h-7 rounded-lg bg-emerald-100 text-emerald-600 flex items-center justify-center">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>
          </span>
        </div>
        <div class="mt-2 flex items-baseline gap-2">
          <span id="statHealthy" class="text-2xl font-bold text-emerald-600 tabular-nums">0</span>
          <span id="statOverstockSub" class="text-xs text-blue-600 font-medium">(0 overstock)</span>
        </div>
      </button>

      <button type="button" onclick="applyKpiFilter('has_order')" id="kpi-has_order" class="kpi-card text-left bg-white p-4 rounded-xl border-2 border-slate-200 hover:border-teal-500 shadow-sm transition cursor-pointer col-span-2 sm:col-span-1">
        <div class="flex items-center justify-between">
          <span class="text-xs font-semibold uppercase tracking-wider text-teal-700">Active Reorder List</span>
          <span class="w-7 h-7 rounded-lg bg-teal-100 text-teal-700 flex items-center justify-center">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M3 3h2l.4 2M7 13h10l4-8H5.4M7 13L5.4 5M7 13l-2.293 2.293c-.63.63-.184 1.707.707 1.707H17m0 0a2 2 0 100 4 2 2 0 000-4zm-8 2a2 2 0 11-4 0 2 2 0 014 0z"/></svg>
          </span>
        </div>
        <div class="mt-2 flex items-baseline gap-2">
          <span id="statReorder" class="text-2xl font-bold text-teal-700 tabular-nums">0</span>
          <span class="text-xs text-slate-500">items to order</span>
        </div>
      </button>
    </section>

    <!-- View Tabs & Toolbar -->
    <section class="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
      <div class="border-b border-slate-200 px-4 sm:px-5 pt-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 no-print">
        <div class="flex items-center gap-1">
          <button type="button" id="tab-inventory" onclick="switchView('inventory')" class="px-4 py-2.5 text-sm font-semibold border-b-2 border-teal-600 text-teal-700 transition cursor-pointer">
            Inventory Table
          </button>
          <button type="button" id="tab-reorder" onclick="switchView('reorder')" class="px-4 py-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-800 transition cursor-pointer flex items-center gap-2">
            <span>Reorder / PO List</span>
            <span id="tabReorderBadge" class="px-2 py-0.5 text-xs rounded-full bg-teal-100 text-teal-800 tabular-nums">0</span>
          </button>
        </div>

        <!-- Target Months Settings -->
        <div class="flex flex-wrap items-center gap-3 pb-2.5 sm:pb-2 text-xs">
          <div class="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5">
            <span class="font-medium text-slate-600">Stor Target:</span>
            <input type="number" id="targetSPP" step="0.5" min="1" max="12" value="3.5" onchange="updateTargets()" class="w-12 text-center font-semibold text-teal-700 bg-white border border-slate-300 rounded px-1 py-0.5 tabular-nums focus:outline-none focus:ring-2 focus:ring-teal-500" />
            <span class="text-slate-500">mo</span>
          </div>
          <div class="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5">
            <span class="font-medium text-slate-600">Kaunter Target:</span>
            <input type="number" id="targetDC" step="0.5" min="1" max="12" value="4.5" onchange="updateTargets()" class="w-12 text-center font-semibold text-purple-700 bg-white border border-slate-300 rounded px-1 py-0.5 tabular-nums focus:outline-none focus:ring-2 focus:ring-purple-500" />
            <span class="text-slate-500">mo</span>
          </div>
        </div>
      </div>

      <!-- VIEW 1: INVENTORY TABLE -->
      <div id="view-inventory">
        <div class="p-4 bg-slate-50/70 border-b border-slate-200 flex flex-col xl:flex-row xl:items-center justify-between gap-3 no-print">
          <div class="flex flex-wrap items-center gap-2.5">
            <div class="relative flex-1 min-w-[220px] sm:w-72 sm:flex-none">
              <svg class="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z"/></svg>
              <input type="text" id="searchInput" oninput="renderAll()" placeholder="Search code, drug name, packaging..." class="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500 focus:border-teal-500" />
            </div>

            <div class="inline-flex rounded-lg bg-slate-200/70 p-1 text-xs font-semibold">
              <button type="button" onclick="setTypeFilter('ALL')" id="type-ALL" class="type-pill px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer">All</button>
              <button type="button" onclick="setTypeFilter('Stor')" id="type-Stor" class="type-pill px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">Stor</button>
              <button type="button" onclick="setTypeFilter('Kaunter')" id="type-Kaunter" class="type-pill px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">Kaunter</button>
            </div>

            <select id="statusFilter" onchange="renderAll()" class="text-sm bg-white border border-slate-300 rounded-lg px-3 py-2 text-slate-700 focus:outline-none focus:ring-2 focus:ring-teal-500 cursor-pointer">
              <option value="all">All Status</option>
              <option value="critical">Critical (&lt; 1 mo / TB)</option>
              <option value="low">Below Buffer (1–2 mo)</option>
              <option value="healthy">Healthy (2–3.5 mo)</option>
              <option value="overstock">Overstock (&gt; 3.5 mo)</option>
              <option value="healthy_over">Healthy &amp; Overstock</option>
              <option value="has_order">Has Order (&gt; 0)</option>
            </select>
          </div>

          <div class="flex flex-wrap items-center gap-2">
            <span id="showingCount" class="text-xs text-slate-500 mr-1 tabular-nums">Showing 0 of 0</span>
            <button type="button" onclick="confirmAutoFill()" class="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-teal-50 hover:bg-teal-100 text-teal-700 border border-teal-200 text-xs font-semibold transition cursor-pointer">
              <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M13 10V3L4 14h7v7l9-11h-7z"/></svg>
              <span>Auto-Fill Orders</span>
            </button>
            <button type="button" onclick="confirmClearOrders()" class="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg bg-white hover:bg-rose-50 text-slate-600 hover:text-rose-600 border border-slate-300 hover:border-rose-200 text-xs font-semibold transition cursor-pointer">
              <svg class="w-3.5 h-3.5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16"/></svg>
              <span>Clear Orders</span>
            </button>
          </div>
        </div>

        <div class="table-scroll overflow-x-auto max-h-[68vh]">
          <table class="w-full text-left border-collapse min-w-[1220px]">
            <thead class="bg-slate-100 text-slate-600 text-[11px] uppercase tracking-wider font-semibold sticky top-0 z-10 shadow-sm">
              <tr>
                <th onclick="sortBy('name')" class="py-3 px-3.5 cursor-pointer hover:bg-slate-200/70 select-none w-[280px]">
                  <div class="flex items-center gap-1">Item Description <span id="sort-name" class="text-slate-400"></span></div>
                </th>
                <th onclick="sortBy('type')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-center w-24">
                  <div class="flex items-center justify-center gap-1">Type <span id="sort-type" class="text-slate-400"></span></div>
                </th>
                <th class="py-3 px-2.5 text-center w-20">SKU</th>
                <th onclick="sortBy('monthlyUsage')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-right w-28">
                  <div class="flex items-center justify-end gap-1">Monthly Usage <span id="sort-monthlyUsage" class="text-slate-400"></span></div>
                </th>
                <th class="py-3 px-3 text-left w-44">Min / Buffer / Max</th>
                <th onclick="sortBy('backOrder')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-right w-24">
                  <div class="flex items-center justify-end gap-1">Back Order <span id="sort-backOrder" class="text-slate-400"></span></div>
                </th>
                <th onclick="sortBy('stockBalance')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-right w-28">
                  <div class="flex items-center justify-end gap-1">Stock Balance <span id="sort-stockBalance" class="text-slate-400"></span></div>
                </th>
                <th onclick="sortBy('currentMonths')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-center w-28">
                  <div class="flex items-center justify-center gap-1">Tempoh (Mo) <span id="sort-currentMonths" class="text-slate-400"></span></div>
                </th>
                <th onclick="sortBy('suggestedTopUp')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-right w-28">
                  <div class="flex items-center justify-end gap-1">Suggested <span id="sort-suggestedTopUp" class="text-slate-400"></span></div>
                </th>
                <th onclick="sortBy('toOrder')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-right w-28">
                  <div class="flex items-center justify-end gap-1">To Order <span id="sort-toOrder" class="text-slate-400"></span></div>
                </th>
                <th onclick="sortBy('projectedMonths')" class="py-3 px-2.5 cursor-pointer hover:bg-slate-200/70 select-none text-center w-24">
                  <div class="flex items-center justify-center gap-1">Proj. (Mo) <span id="sort-projectedMonths" class="text-slate-400"></span></div>
                </th>
                <th class="py-3 px-2.5 text-center w-28">Actions</th>
              </tr>
            </thead>
            <tbody id="inventoryTableBody" class="divide-y divide-slate-200 text-sm bg-white"></tbody>
          </table>
        </div>
      </div>

      <!-- VIEW 2: REORDER / PO LIST -->
      <div id="view-reorder" class="hidden">
        <div class="p-4 bg-slate-50/70 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3 no-print">
          <div class="flex flex-wrap items-center gap-2">
            <span class="text-xs font-semibold text-slate-600 uppercase tracking-wider">Filter PO by Type:</span>
            <div class="inline-flex rounded-lg bg-slate-200/70 p-1 text-xs font-semibold">
              <button type="button" onclick="setPoTypeFilter('ALL')" id="po-type-ALL" class="po-type-pill px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer">All</button>
              <button type="button" onclick="setPoTypeFilter('Stor')" id="po-type-Stor" class="po-type-pill px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">Stor</button>
              <button type="button" onclick="setPoTypeFilter('Kaunter')" id="po-type-Kaunter" class="po-type-pill px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">Kaunter</button>
            </div>
          </div>

          <div class="flex items-center gap-2">
            <button type="button" onclick="downloadPoPdf()" class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 text-xs font-semibold transition cursor-pointer">
              <svg class="w-4 h-4 text-rose-600" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2z"/><path stroke-linecap="round" stroke-linejoin="round" d="M9 14h6m-6 3h4"/></svg>
              <span>Print PO List (PDF)</span>
            </button>
            <button type="button" onclick="exportToExcel(true)" class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-teal-600 hover:bg-teal-700 text-white text-xs font-semibold shadow-sm transition cursor-pointer">
              <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/></svg>
              <span>Export Order Only (.xlsx)</span>
            </button>
          </div>
        </div>

        <div id="printArea" class="p-4 sm:p-6">
          <div class="mb-4 flex flex-col sm:flex-row sm:items-end justify-between border-b border-slate-200 pb-3 gap-2">
            <div>
              <h2 class="text-lg font-bold text-slate-900">APPL Pharmacy Reorder / Procurement List</h2>
              <p class="text-xs text-slate-500">Generated on <span id="poDate"></span> &bull; Showing items with <span class="font-semibold text-teal-700">To Order &gt; 0</span></p>
            </div>
            <div class="text-right">
              <span id="poSummaryText" class="text-sm font-semibold text-teal-700 tabular-nums">0 items</span>
            </div>
          </div>

          <div class="overflow-x-auto">
            <table class="w-full text-left border-collapse min-w-[800px]">
              <thead class="bg-slate-100 text-slate-600 text-[11px] uppercase tracking-wider font-semibold">
                <tr>
                  <th class="py-2.5 px-3 w-12 text-center">#</th>
                  <th class="py-2.5 px-3 w-32">Item Code</th>
                  <th class="py-2.5 px-3">Item Description &amp; Packaging</th>
                  <th class="py-2.5 px-3 w-24 text-center">Type</th>
                  <th class="py-2.5 px-3 w-20 text-center">SKU</th>
                  <th class="py-2.5 px-3 w-28 text-right">Current Stock</th>
                  <th class="py-2.5 px-3 w-28 text-right">To Order</th>
                  <th class="py-2.5 px-3 w-28 text-center">Proj. Months</th>
                </tr>
              </thead>
              <tbody id="poTableBody" class="divide-y divide-slate-200 text-sm"></tbody>
            </table>
          </div>
        </div>
      </div>
    </section>
  </main>

  <!-- ==================== MODALS ==================== -->

  <!-- 1. Add / Edit Item Modal -->
  <div id="itemModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-xl border border-slate-200 w-full max-w-lg overflow-hidden">
      <div class="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
        <h3 id="itemModalTitle" class="text-base font-bold text-slate-900">Add New Item</h3>
        <button type="button" onclick="closeItemModal()" class="text-slate-400 hover:text-slate-600 p-1 rounded-lg cursor-pointer">
          <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M6 18L18 6M6 6l12 12"/></svg>
        </button>
      </div>
      <form id="itemForm" onsubmit="saveItemForm(event)" class="p-5 space-y-4">
        <input type="hidden" id="editItemId" />
        <div class="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Item Code</label>
            <input type="text" id="fCode" placeholder="e.g. D02.0011.02" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Type *</label>
            <select id="fType" required class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500 bg-white">
              <option value="Stor">Stor</option>
              <option value="Kaunter">Kaunter</option>
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">SKU *</label>
            <input type="text" id="fSku" required placeholder="tablet, ml, bottle..." class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
        </div>

        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">Item Description *</label>
          <input type="text" id="fName" required placeholder="Drug name, strength & dosage form" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>

        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">Packaging</label>
          <input type="text" id="fPackaging" placeholder="e.g. Pack of 10 x 10 Tablets" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>

        <div class="grid grid-cols-2 sm:grid-cols-4 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Monthly Usage</label>
            <input type="number" id="fUsage" min="0" step="any" value="0" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg tabular-nums focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Back Order</label>
            <input type="number" id="fBackOrder" min="0" step="any" value="0" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg tabular-nums focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">Stock Balance</label>
            <input type="number" id="fStock" min="0" step="any" value="0" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg tabular-nums focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-600 mb-1">To Order</label>
            <input type="number" id="fToOrder" min="0" step="any" value="0" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg tabular-nums focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
        </div>

        <div class="flex items-center gap-2 pt-1">
          <input type="checkbox" id="fNoteTB" class="w-4 h-4 text-rose-600 border-slate-300 rounded focus:ring-rose-500 cursor-pointer" />
          <label for="fNoteTB" class="text-sm text-slate-700 font-medium cursor-pointer">Mark as <span class="px-1.5 py-0.5 text-xs font-bold bg-rose-100 text-rose-700 rounded">TB</span> (Tiada Baki / Out of Stock)</label>
        </div>

        <div class="flex items-center justify-end gap-2 pt-3 border-t border-slate-200">
          <button type="button" onclick="closeItemModal()" class="px-4 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-100 transition cursor-pointer">Cancel</button>
          <button type="submit" class="px-4 py-2 rounded-lg text-sm font-semibold bg-teal-600 hover:bg-teal-700 text-white shadow-sm transition cursor-pointer">Save Item</button>
        </div>
      </form>
    </div>
  </div>

  <!-- 2. Quick Stock Update Modal -->
  <div id="stockUpdateModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-xl border border-slate-200 w-full max-w-md overflow-hidden">
      <div class="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
        <div>
          <h3 class="text-base font-bold text-slate-900">Quick Stock Update</h3>
          <p class="text-xs text-slate-500">Record stock received, dispensed, or set exact balance</p>
        </div>
        <button type="button" onclick="closeStockUpdateModal()" class="text-slate-400 hover:text-slate-600 p-1 rounded-lg cursor-pointer">
          <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M6 18L18 6M6 6l12 12"/></svg>
        </button>
      </div>
      <form id="stockUpdateForm" onsubmit="saveStockUpdate(event)" class="p-5 space-y-4">
        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1">Select Item</label>
          <select id="suItemSelect" onchange="onStockUpdateItemChange()" class="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-teal-500"></select>
        </div>

        <div>
          <label class="block text-xs font-semibold text-slate-600 mb-1.5">Adjustment Type</label>
          <div class="grid grid-cols-3 gap-2">
            <button type="button" id="suMode-set" onclick="setStockAdjustMode('set')" class="px-3 py-2 text-xs font-semibold rounded-lg border border-teal-600 bg-teal-50 text-teal-700 transition cursor-pointer">Set Balance</button>
            <button type="button" id="suMode-add" onclick="setStockAdjustMode('add')" class="px-3 py-2 text-xs font-semibold rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 transition cursor-pointer">+ Stock In</button>
            <button type="button" id="suMode-sub" onclick="setStockAdjustMode('sub')" class="px-3 py-2 text-xs font-semibold rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 transition cursor-pointer">&minus; Stock Out</button>
          </div>
        </div>

        <div>
          <label id="suQtyLabel" class="block text-xs font-semibold text-slate-600 mb-1">New Stock Balance</label>
          <input type="number" id="suQtyInput" min="0" step="any" required oninput="updateStockModalPreview()" class="w-full px-3 py-2 text-sm font-semibold tabular-nums border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>

        <div class="bg-slate-50 border border-slate-200 rounded-xl p-3 flex items-center justify-between text-xs">
          <div>
            <span class="text-slate-500 block">Current Stock</span>
            <span id="suCurrentStock" class="font-bold text-slate-800 text-sm tabular-nums">0</span>
          </div>
          <svg class="w-4 h-4 text-slate-400" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M13 7l5 5m0 0l-5 5m5-5H6"/></svg>
          <div class="text-right">
            <span class="text-slate-500 block">Updated Stock &amp; Tempoh</span>
            <span id="suNewStockPreview" class="font-bold text-teal-700 text-sm tabular-nums">0 (0.00 mo)</span>
          </div>
        </div>

        <div class="flex items-center justify-end gap-2 pt-2 border-t border-slate-200">
          <button type="button" onclick="closeStockUpdateModal()" class="px-3.5 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-100 transition cursor-pointer">Cancel</button>
          <button type="submit" class="px-4 py-2 rounded-lg text-sm font-semibold bg-teal-600 hover:bg-teal-700 text-white shadow-sm transition cursor-pointer">Update Stock</button>
        </div>
      </form>
    </div>
  </div>

  <!-- 3. Excel Stock Update & New Item Review Modal -->
  <div id="excelImportModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-3 sm:p-5">
    <div class="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-6xl overflow-hidden flex flex-col max-h-[92vh]">
      <div class="px-5 py-4 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-white">
        <div>
          <div class="flex items-center gap-2 flex-wrap">
            <h3 class="text-base sm:text-lg font-bold text-slate-900">Review Excel Stock Update &amp; New Items</h3>
            <span id="excelFileBadge" class="px-2.5 py-0.5 text-xs font-semibold rounded-full bg-teal-50 text-teal-700 border border-teal-200">Sheet</span>
          </div>
          <p class="text-xs text-slate-500 mt-0.5">Choose which matched items to update, mark missing items as No Stock (0), and include or exclude new items.</p>
        </div>
        <div class="flex items-center gap-2">
          <div class="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs">
            <span class="font-semibold text-slate-600 whitespace-nowrap">Stock Column:</span>
            <select id="excelStockColSelect" onchange="onExcelStockColumnChange()" class="bg-white border border-slate-300 rounded px-2 py-1 font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-500"></select>
          </div>
          <button type="button" onclick="closeExcelImportModal()" class="text-slate-400 hover:text-slate-600 p-1.5 rounded-lg cursor-pointer">
            <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M6 18L18 6M6 6l12 12"/></svg>
          </button>
        </div>
      </div>

      <div class="px-5 py-3.5 bg-slate-50 border-b border-slate-200 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
        <div class="bg-white rounded-xl border border-teal-200 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <span class="text-[11px] font-bold uppercase tracking-wider text-teal-700 block">Matched Existing</span>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="impStatMatched" class="text-xl font-bold text-slate-900 tabular-nums">0</span>
              <span id="impStatMatchedSelected" class="text-xs font-medium text-teal-700 tabular-nums">(0 included)</span>
            </div>
            <p class="text-[11px] text-slate-500 mt-0.5">Found in uploaded Excel</p>
          </div>
          <div class="flex flex-col gap-1 shrink-0">
            <button type="button" onclick="bulkToggleImport('matched', true)" class="px-2 py-1 text-[11px] font-semibold rounded bg-teal-50 hover:bg-teal-100 text-teal-700 border border-teal-200 transition cursor-pointer">Include All</button>
            <button type="button" onclick="bulkToggleImport('matched', false)" class="px-2 py-1 text-[11px] font-semibold rounded bg-white hover:bg-slate-100 text-slate-600 border border-slate-200 transition cursor-pointer">Exclude All</button>
          </div>
        </div>

        <div class="bg-rose-50/70 rounded-xl border border-rose-300 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <div class="flex items-center gap-1.5">
              <span class="w-2 h-2 rounded-full bg-rose-500"></span>
              <span class="text-[11px] font-bold uppercase tracking-wider text-rose-800">Not in Excel (No Stock)</span>
            </div>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="impStatMissing" class="text-xl font-bold text-rose-900 tabular-nums">0</span>
              <span id="impStatMissingSelected" class="text-xs font-semibold text-rose-700 tabular-nums">(0 set to 0)</span>
            </div>
            <label class="inline-flex items-center gap-1.5 mt-1 cursor-pointer select-none" title="Also tag updated missing items with TB (Tiada Baki)">
              <input type="checkbox" id="impMarkMissingTB" onchange="toggleMarkMissingTB(this.checked)" class="w-3.5 h-3.5 rounded border-rose-300 text-rose-600 focus:ring-rose-500 cursor-pointer" />
              <span class="text-[11px] font-medium text-rose-800">Also mark as <strong>TB</strong></span>
            </label>
          </div>
          <div class="flex flex-col gap-1 shrink-0">
            <button type="button" onclick="bulkToggleImport('missing', true)" class="px-2 py-1 text-[11px] font-semibold rounded bg-rose-600 hover:bg-rose-700 text-white transition cursor-pointer">Set All 0 Stock</button>
            <button type="button" onclick="bulkToggleImport('missing', false)" class="px-2 py-1 text-[11px] font-semibold rounded bg-white hover:bg-rose-100 text-rose-800 border border-rose-300 transition cursor-pointer">Exclude All</button>
          </div>
        </div>

        <div class="bg-amber-50/70 rounded-xl border border-amber-300 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <div class="flex items-center gap-1.5">
              <span class="w-2 h-2 rounded-full bg-amber-500"></span>
              <span class="text-[11px] font-bold uppercase tracking-wider text-amber-800">New Items Detected</span>
            </div>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="impStatNew" class="text-xl font-bold text-amber-900 tabular-nums">0</span>
              <span id="impStatNewSelected" class="text-xs font-semibold text-amber-800 tabular-nums">(0 included)</span>
            </div>
            <p class="text-[11px] text-amber-700 mt-0.5">Not in your tracker list</p>
          </div>
          <div class="flex flex-col gap-1 shrink-0">
            <button type="button" onclick="bulkToggleImport('new', true)" class="px-2 py-1 text-[11px] font-semibold rounded bg-amber-500 hover:bg-amber-600 text-white transition cursor-pointer">Include All New</button>
            <button type="button" onclick="bulkToggleImport('new', false)" class="px-2 py-1 text-[11px] font-semibold rounded bg-white hover:bg-amber-100 text-amber-800 border border-amber-300 transition cursor-pointer">Exclude All New</button>
          </div>
        </div>

        <div class="bg-white rounded-xl border border-slate-200 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <span class="text-[11px] font-bold uppercase tracking-wider text-slate-500 block">Balance Changes</span>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="impStatChanged" class="text-xl font-bold text-indigo-700 tabular-nums">0</span>
              <span id="impStatSame" class="text-xs text-slate-500 tabular-nums">changed &bull; 0 same</span>
            </div>
            <p class="text-[11px] text-slate-500 mt-0.5">Quick-pick changed balances</p>
          </div>
          <div class="shrink-0">
            <button type="button" onclick="selectOnlyChangedMatched()" class="px-2.5 py-1.5 text-[11px] font-semibold rounded-lg bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 transition cursor-pointer">Changed Only</button>
          </div>
        </div>
      </div>

      <div class="px-5 py-2.5 bg-white border-b border-slate-200 flex flex-col md:flex-row md:items-center justify-between gap-2.5">
        <div class="inline-flex flex-wrap rounded-lg bg-slate-100 p-1 text-xs font-semibold gap-1">
          <button type="button" id="impTab-all" onclick="setImportTab('all')" class="imp-tab px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer">
            All (<span id="impCountAll" class="tabular-nums">0</span>)
          </button>
          <button type="button" id="impTab-matched" onclick="setImportTab('matched')" class="imp-tab px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">
            Matched (<span id="impCountMatched" class="tabular-nums">0</span>)
          </button>
          <button type="button" id="impTab-changed" onclick="setImportTab('changed')" class="imp-tab px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">
            Stock Changed (<span id="impCountChanged" class="tabular-nums">0</span>)
          </button>
          <button type="button" id="impTab-missing" onclick="setImportTab('missing')" class="imp-tab px-3 py-1.5 rounded-md text-rose-800 hover:text-rose-900 transition cursor-pointer flex items-center gap-1.5">
            <span class="w-2 h-2 rounded-full bg-rose-500"></span>
            <span>Not in Excel (<span id="impCountMissing" class="tabular-nums">0</span>)</span>
          </button>
          <button type="button" id="impTab-new" onclick="setImportTab('new')" class="imp-tab px-3 py-1.5 rounded-md text-amber-800 hover:text-amber-900 transition cursor-pointer flex items-center gap-1.5">
            <span class="w-2 h-2 rounded-full bg-amber-500"></span>
            <span>New Items (<span id="impCountNew" class="tabular-nums">0</span>)</span>
          </button>
        </div>

        <div class="relative w-full md:w-72">
          <svg class="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z"/></svg>
          <input type="text" id="impSearchInput" oninput="renderExcelImportRows()" placeholder="Filter preview by drug name or code..." class="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-300 rounded-lg focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-500" />
        </div>
      </div>

      <div class="table-scroll overflow-y-auto overflow-x-auto flex-1 bg-white">
        <table class="w-full text-left border-collapse min-w-[900px]">
          <thead class="bg-slate-100 text-slate-600 text-[11px] uppercase tracking-wider font-semibold sticky top-0 z-10 shadow-sm">
            <tr>
              <th class="py-2.5 px-3.5 w-24">
                <label class="inline-flex items-center gap-1.5 cursor-pointer select-none" title="Include or exclude all visible rows">
                  <input type="checkbox" id="impMasterCheck" onchange="toggleVisibleImportRows(this.checked)" class="w-4 h-4 rounded border-slate-300 text-teal-600 focus:ring-teal-500 cursor-pointer" />
                  <span>Include</span>
                </label>
              </th>
              <th class="py-2.5 px-2.5 w-32">Status</th>
              <th class="py-2.5 px-3">Drug Name &amp; Details</th>
              <th class="py-2.5 px-2.5 w-24 text-center">SKU</th>
              <th class="py-2.5 px-3 w-32 text-right">Current Stock</th>
              <th class="py-2.5 px-3 w-36 text-right">Excel Stock</th>
              <th class="py-2.5 px-3.5 w-36 text-right">Diff / Action</th>
            </tr>
          </thead>
          <tbody id="excelImportTableBody" class="divide-y divide-slate-200 text-xs"></tbody>
        </table>
      </div>

      <div class="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div id="impFooterSummary" class="text-xs font-medium text-slate-700">0 items selected</div>
        <div class="flex items-center justify-end gap-2">
          <button type="button" onclick="closeExcelImportModal()" class="px-4 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-200/70 transition cursor-pointer">Cancel</button>
          <button type="button" id="applyExcelImportBtn" onclick="applyExcelImportSelection()" class="px-4 py-2 rounded-lg text-sm font-semibold bg-teal-600 hover:bg-teal-700 disabled:opacity-50 disabled:cursor-not-allowed text-white shadow-sm transition cursor-pointer">
            Apply Selected Updates
          </button>
        </div>
      </div>
    </div>
  </div>

  <!-- 4. Excel Monthly Usage (Average Usage Quantity) Review Modal -->
  <div id="usageImportModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-3 sm:p-5">
    <div class="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-6xl overflow-hidden flex flex-col max-h-[92vh]">
      <div class="px-5 py-4 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-3 bg-white">
        <div>
          <div class="flex items-center gap-2 flex-wrap">
            <h3 class="text-base sm:text-lg font-bold text-slate-900">Review Monthly Usage Update (Average Usage)</h3>
            <span id="usageFileBadge" class="px-2.5 py-0.5 text-xs font-semibold rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200">Sheet</span>
          </div>
          <p class="text-xs text-slate-500 mt-0.5">Select which items should update their Monthly Usage from the uploaded Excel sheet, or skip items you want to keep unchanged.</p>
        </div>
        <div class="flex flex-wrap items-center gap-2">
          <label class="inline-flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs cursor-pointer select-none">
            <input type="checkbox" id="usageRoundCheck" checked onchange="toggleRoundUsageImport(this.checked)" class="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer" />
            <span class="font-medium text-slate-700">Round decimals</span>
          </label>
          <div class="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs">
            <span class="font-semibold text-slate-600 whitespace-nowrap">Usage Column:</span>
            <select id="usageColSelect" onchange="onUsageColChange()" class="bg-white border border-slate-300 rounded px-2 py-1 font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-indigo-500"></select>
          </div>
          <button type="button" onclick="closeUsageImportModal()" class="text-slate-400 hover:text-slate-600 p-1.5 rounded-lg cursor-pointer">
            <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M6 18L18 6M6 6l12 12"/></svg>
          </button>
        </div>
      </div>

      <div class="px-5 py-3.5 bg-slate-50 border-b border-slate-200 grid grid-cols-1 sm:grid-cols-3 gap-3">
        <div class="bg-white rounded-xl border border-indigo-200 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <span class="text-[11px] font-bold uppercase tracking-wider text-indigo-700 block">Matched Existing Items</span>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="usgStatMatched" class="text-xl font-bold text-slate-900 tabular-nums">0</span>
              <span id="usgStatMatchedSelected" class="text-xs font-medium text-indigo-700 tabular-nums">(0 to update)</span>
            </div>
            <p class="text-[11px] text-slate-500 mt-0.5">Found in your inventory tracker</p>
          </div>
          <div class="flex flex-col gap-1 shrink-0">
            <button type="button" onclick="bulkToggleUsageImport('matched', true)" class="px-2 py-1 text-[11px] font-semibold rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 transition cursor-pointer">Update All</button>
            <button type="button" onclick="bulkToggleUsageImport('matched', false)" class="px-2 py-1 text-[11px] font-semibold rounded bg-white hover:bg-slate-100 text-slate-600 border border-slate-200 transition cursor-pointer">Skip All</button>
          </div>
        </div>

        <div class="bg-white rounded-xl border border-slate-200 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <span class="text-[11px] font-bold uppercase tracking-wider text-slate-500 block">Usage Changes</span>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="usgStatChanged" class="text-xl font-bold text-teal-700 tabular-nums">0</span>
              <span id="usgStatSame" class="text-xs text-slate-500 tabular-nums">changed &bull; 0 same</span>
            </div>
            <p class="text-[11px] text-slate-500 mt-0.5">Compare current vs Excel average</p>
          </div>
          <div class="shrink-0">
            <button type="button" onclick="selectOnlyChangedUsage()" class="px-2.5 py-1.5 text-[11px] font-semibold rounded-lg bg-teal-50 hover:bg-teal-100 text-teal-700 border border-teal-200 transition cursor-pointer">Changed Only</button>
          </div>
        </div>

        <div class="bg-amber-50/70 rounded-xl border border-amber-300 p-3 flex items-center justify-between gap-2 shadow-sm">
          <div>
            <div class="flex items-center gap-1.5">
              <span class="w-2 h-2 rounded-full bg-amber-500"></span>
              <span class="text-[11px] font-bold uppercase tracking-wider text-amber-800">Unmatched / New Items</span>
            </div>
            <div class="mt-0.5 flex items-baseline gap-1.5">
              <span id="usgStatNew" class="text-xl font-bold text-amber-900 tabular-nums">0</span>
              <span id="usgStatNewSelected" class="text-xs font-semibold text-amber-800 tabular-nums">(0 included)</span>
            </div>
            <p class="text-[11px] text-amber-700 mt-0.5">Optional: add as new item</p>
          </div>
          <div class="flex flex-col gap-1 shrink-0">
            <button type="button" onclick="bulkToggleUsageImport('new', true)" class="px-2 py-1 text-[11px] font-semibold rounded bg-amber-500 hover:bg-amber-600 text-white transition cursor-pointer">Include All New</button>
            <button type="button" onclick="bulkToggleUsageImport('new', false)" class="px-2 py-1 text-[11px] font-semibold rounded bg-white hover:bg-amber-100 text-amber-800 border border-amber-300 transition cursor-pointer">Skip All New</button>
          </div>
        </div>
      </div>

      <div class="px-5 py-2.5 bg-white border-b border-slate-200 flex flex-col md:flex-row md:items-center justify-between gap-2.5">
        <div class="inline-flex flex-wrap rounded-lg bg-slate-100 p-1 text-xs font-semibold gap-1">
          <button type="button" id="usgTab-all" onclick="setUsageImportTab('all')" class="usg-tab px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer">
            All (<span id="usgCountAll" class="tabular-nums">0</span>)
          </button>
          <button type="button" id="usgTab-matched" onclick="setUsageImportTab('matched')" class="usg-tab px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">
            Matched (<span id="usgCountMatched" class="tabular-nums">0</span>)
          </button>
          <button type="button" id="usgTab-changed" onclick="setUsageImportTab('changed')" class="usg-tab px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer">
            Usage Changed (<span id="usgCountChanged" class="tabular-nums">0</span>)
          </button>
          <button type="button" id="usgTab-new" onclick="setUsageImportTab('new')" class="usg-tab px-3 py-1.5 rounded-md text-amber-800 hover:text-amber-900 transition cursor-pointer flex items-center gap-1.5">
            <span class="w-2 h-2 rounded-full bg-amber-500"></span>
            <span>New Items (<span id="usgCountNew" class="tabular-nums">0</span>)</span>
          </button>
        </div>

        <div class="relative w-full md:w-72">
          <svg class="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z"/></svg>
          <input type="text" id="usgSearchInput" oninput="renderUsageImportRows()" placeholder="Filter by drug name or code..." class="w-full pl-9 pr-3 py-1.5 text-xs bg-slate-50 border border-slate-300 rounded-lg focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500" />
        </div>
      </div>

      <div class="table-scroll overflow-y-auto overflow-x-auto flex-1 bg-white">
        <table class="w-full text-left border-collapse min-w-[940px]">
          <thead class="bg-slate-100 text-slate-600 text-[11px] uppercase tracking-wider font-semibold sticky top-0 z-10 shadow-sm">
            <tr>
              <th class="py-2.5 px-3.5 w-28">
                <label class="inline-flex items-center gap-1.5 cursor-pointer select-none" title="Update or skip all visible rows">
                  <input type="checkbox" id="usgMasterCheck" onchange="toggleVisibleUsageRows(this.checked)" class="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer" />
                  <span>Update?</span>
                </label>
              </th>
              <th class="py-2.5 px-2.5 w-28">Status</th>
              <th class="py-2.5 px-3">Drug Name &amp; Details</th>
              <th class="py-2.5 px-2.5 w-20 text-center">SKU</th>
              <th class="py-2.5 px-3 w-32 text-right">Current Usage</th>
              <th class="py-2.5 px-3 w-36 text-right">Avg Usage (New)</th>
              <th class="py-2.5 px-3 w-28 text-right">Change</th>
              <th class="py-2.5 px-3.5 w-40 text-right">New Min / Max</th>
            </tr>
          </thead>
          <tbody id="usageImportTableBody" class="divide-y divide-slate-200 text-xs"></tbody>
        </table>
      </div>

      <div class="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div id="usgFooterSummary" class="text-xs font-medium text-slate-700">0 items selected</div>
        <div class="flex items-center justify-end gap-2">
          <button type="button" onclick="closeUsageImportModal()" class="px-4 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-200/70 transition cursor-pointer">Cancel</button>
          <button type="button" id="applyUsageImportBtn" onclick="applyUsageImportSelection()" class="px-4 py-2 rounded-lg text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 disabled:opacity-50 disabled:cursor-not-allowed text-white shadow-sm transition cursor-pointer">
            Apply Usage Updates
          </button>
        </div>
      </div>
    </div>
  </div>

  <!-- 5. Custom Confirmation Modal -->
  <div id="confirmModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-xl border border-slate-200 w-full max-w-md overflow-hidden p-5 space-y-4">
      <div class="flex items-start gap-3">
        <div id="confirmIcon" class="w-10 h-10 rounded-full bg-amber-100 text-amber-600 flex items-center justify-center shrink-0">
          <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"/></svg>
        </div>
        <div>
          <h3 id="confirmTitle" class="text-base font-bold text-slate-900">Confirm Action</h3>
          <p id="confirmMessage" class="text-sm text-slate-600 mt-1"></p>
        </div>
      </div>
      <div class="flex items-center justify-end gap-2 pt-2 border-t border-slate-200">
        <button type="button" onclick="closeConfirmModal()" class="px-3.5 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-100 transition cursor-pointer">Cancel</button>
        <button type="button" id="confirmOkBtn" class="px-4 py-2 rounded-lg text-sm font-semibold bg-teal-600 hover:bg-teal-700 text-white shadow-sm transition cursor-pointer">Confirm</button>
      </div>
    </div>
  </div>

  <!-- 6. GitHub Repository Persistence Modal -->
  <div id="githubModal" class="fixed inset-0 z-50 hidden items-center justify-center bg-slate-900/60 backdrop-blur-sm p-4">
    <div class="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-xl overflow-hidden flex flex-col max-h-[92vh]">
      <div class="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
        <div>
          <div class="flex items-center gap-2">
            <h3 class="text-base sm:text-lg font-bold text-slate-900">GitHub Repository Cloud Sync</h3>
            <span id="ghModalStateBadge" class="px-2.5 py-0.5 text-xs font-semibold rounded-full bg-slate-100 text-slate-700">Local Mode</span>
          </div>
          <p class="text-xs text-slate-500 mt-0.5">Save and load your inventory snapshot as a JSON file inside a GitHub repository.</p>
        </div>
        <button type="button" onclick="closeGithubModal()" class="text-slate-400 hover:text-slate-600 p-1.5 rounded-lg cursor-pointer">
          <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M6 18L18 6M6 6l12 12"/></svg>
        </button>
      </div>

      <div class="p-5 overflow-y-auto space-y-4 text-sm">
        <div class="bg-slate-50 border border-slate-200 rounded-xl p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs">
          <div>
            <span class="font-semibold text-slate-700 block">Repository Status</span>
            <span id="ghDetailStatus" class="text-slate-600">Changes save locally in this browser. Connect a GitHub repo to commit snapshots to GitHub.</span>
          </div>
          <div class="flex items-center gap-1.5 shrink-0">
            <button type="button" onclick="pushStateToGithub(true)" class="px-2.5 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white font-semibold transition cursor-pointer">Push to GitHub</button>
            <button type="button" onclick="reloadStateFromGithub(true)" class="px-2.5 py-1.5 rounded-lg bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 font-semibold transition cursor-pointer">Pull from GitHub</button>
          </div>
        </div>

        <div class="bg-teal-50/60 border border-teal-200/80 rounded-xl p-3 text-xs text-slate-700 space-y-1">
          <div class="font-semibold text-teal-900">Quick Setup Steps:</div>
          <p>1. Create or pick a GitHub repository (e.g. <code class="bg-white px-1 rounded border border-teal-200">appl-inventory-data</code>) and enter <strong>Owner</strong> + <strong>Repository Name</strong>.</p>
          <p>2. Create a GitHub Personal Access Token with <strong>Contents: Read and write</strong> access to that repo, paste it below, and click <strong>Test &amp; Connect</strong>.</p>
        </div>

        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Owner (Username or Org) *</label>
            <input type="text" id="ghOwnerInput" placeholder="e.g. my-pharmacy-org" class="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Repository Name *</label>
            <input type="text" id="ghRepoInput" placeholder="e.g. appl-inventory-data" class="w-full px-3 py-2 text-xs border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
        </div>

        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Branch</label>
            <input type="text" id="ghBranchInput" value="main" class="w-full px-3 py-2 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">JSON File Path in Repo</label>
            <input type="text" id="ghPathInput" value="data/appl-inventory.json" class="w-full px-3 py-2 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          </div>
        </div>

        <div>
          <label class="block text-xs font-semibold text-slate-700 mb-1">GitHub Personal Access Token (Fine-grained or Classic <code class="bg-slate-100 px-1 rounded">repo</code>) *</label>
          <input type="password" id="ghTokenInput" placeholder="ghp_... or github_pat_..." autocomplete="off" class="w-full px-3 py-2 text-xs font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-teal-500" />
          <p class="text-[11px] text-slate-500 mt-1">Stored locally in this browser with <strong>Contents: Read and write</strong> permission on the target repository. Avoid using this on shared public computers.</p>
        </div>

        <div class="space-y-2 pt-0.5">
          <label class="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
            <input type="checkbox" id="ghAutoPushCheck" class="w-3.5 h-3.5 rounded border-slate-300 text-teal-600 focus:ring-teal-500 cursor-pointer" />
            <span>Auto-commit changes to GitHub after edits/imports (debounced)</span>
          </label>
          <label class="flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
            <input type="checkbox" id="ghAutoPullCheck" checked class="w-3.5 h-3.5 rounded border-slate-300 text-teal-600 focus:ring-teal-500 cursor-pointer" />
            <span>Automatically pull latest snapshot from GitHub when opening the app</span>
          </label>
        </div>

        <div id="ghErrorBox" class="hidden text-xs font-medium text-rose-700 bg-rose-50 border border-rose-200 rounded-xl p-3"></div>
        <div id="ghSuccessBox" class="hidden text-xs font-medium text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-xl p-3"></div>
      </div>

      <div class="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
        <button type="button" onclick="disconnectGithub()" class="px-3.5 py-2 rounded-lg text-xs font-semibold text-rose-700 hover:bg-rose-50 border border-rose-200 transition cursor-pointer">Disconnect / Local Only</button>
        <div class="flex items-center gap-2">
          <button type="button" onclick="testGithubFromModal()" id="ghTestBtn" class="px-3.5 py-2 rounded-lg text-xs font-semibold bg-white hover:bg-slate-100 text-slate-700 border border-slate-300 transition cursor-pointer">Test Connection</button>
          <button type="button" onclick="closeGithubModal()" class="px-4 py-2 rounded-lg text-sm font-medium text-slate-600 hover:bg-slate-200/70 transition cursor-pointer">Cancel</button>
          <button type="button" onclick="connectGithubFromModal()" class="px-4 py-2 rounded-lg text-sm font-semibold bg-teal-600 hover:bg-teal-700 text-white shadow-sm transition cursor-pointer">Connect &amp; Sync</button>
        </div>
      </div>
    </div>
  </div>

  <!-- Toast Notification -->
  <div id="toast" class="fixed bottom-5 right-5 z-50 transform translate-y-20 opacity-0 transition-all duration-300 pointer-events-none">
    <div class="bg-slate-900 text-white px-4 py-3 rounded-xl shadow-lg text-sm font-medium flex items-center gap-2.5">
      <span id="toastDot" class="w-2.5 h-2.5 rounded-full bg-teal-400"></span>
      <span id="toastMsg">Notification</span>
    </div>
  </div>

  <!-- ==================== JAVASCRIPT ==================== -->
  <script>
    const RAW_DATASET = [["D01.0016.05","Acriflavine 0.1% Lotion","S","ml","bottle of 100 ml",6000,0,21000,0,""],["D07.0018.02","Acyclovir 200mg Tab","DC","tablet","Pack of 25 tabs (Blister)",500,0,2000,0,""],["D02.0005.03","Albendazole 200 mg Tablet","S","tablet","pack of 100 tablet",35,0,300,0,""],["D01.3663.04","Albendazole 200 mg/5 ml Suspension","S","ml","pack of 120 ml (Pack of 12 Bottles x 10ml)",720,0,1920,240,""],["D01.0020.05","Alcohol 96% (For External Use Only)","PP","ml","bottle of 5000 millilitre (Bott of 5L)",3000,0,10000,0,""],["D02.0402.02","Alfacalcidol 0.25mcg Capsule","S","capsule","Pack of 10 x 10 Capsules",1500,0,4800,0,""],["D02.0011.02","Amlodipine 10 mg Tablet","PP","tablet","Pack of 10 x 10 Tablets",65000,0,80000,115000,""],["D02.0011.01","Amlodipine 5 mg Tablet","PP","tablet","Pack of 10 x 10 Tablets",32000,0,13500,81000,""],["D02.0013.02","Amlodipine 10 mg and Valsartan 160 mg Tablet","S","tablet","-",450,0,1200,300,""],["D07.0005.19","Amoxicillin 500mg Capsule","S","capsule","Pack of 50 x 10 Capsules",1500,0,5000,0,""],["D07.0006.17","Amoxicillin 500 mg  Clavulanate 125 mg Tablet","DC","tablet","Pack of 70 tabs (10 x 7 Tablets)",210,0,560,280,""],["D02.0007.03","Atenolol 100 mg Tablet","PP","tablet","Pack of 10 x 10 Tablets",7000,0,10000,12000,""],["D02.0203.02","Baclofen 10mg Tab","DC","tablet","Pack of 50 tabs (Blister)",350,0,900,500,""],["D01.3658.04","Benzyl Benzoate, Zinc Oxide & Balsam Peru Suppository (Anusol)","S","suppository","pack of 10 suppository",40,0,130,0,""],["D01.0208.12","Budesonide Pressurised Inhalation BP 200mcg","S","cannister","cannister",120,0,300,100,""],["D02.0205.01","Bisoprolol Fumarate 2.5 mg Tablet","S","tablet","Pack of 10 x 10 Tablets",3500,0,12000,0,""],["D02.0205.02","Bisoprolol Fumarate 5 mg Tablet","S","tablet","Pack of 10 x 10 Tablets",7000,0,13800,7200,""],["D01.2221.07","Calamine Lotion","PP","ml","pack of 4320 ml (Pack of 36 Bottles x 120ml)",12960,0,32160,13520,""],["D02.0402.01","Calcitriol 0.25mcg Cap","DC","capsule","Pack of 100 caps",1600,0,5600,1000,""],["D02.0405.04","Carbamazepine 200mg Tablet","S","tablet","pack of 100 tablet",500,0,1500,200,""],["D02.0406.05","Carbimazole 5mg Tablet","S","tablet","Pack of 10 x 10 Tablets",2500,0,6000,2000,""],["D07.0405.17","Chloramphenicol 1% Eye Ointment","S","tube","Pack of 25 tubes",75,0,150,75,""],["D07.0412.01","Chloramphenicol 5% w/v Ear Drops","DC","bottle","bottle of 5 ml",20,0,60,30,""],["D01.3632.04","Chlorhexidine Gluconate 5% Solution","PP","ml","Bottle of 1 Litre",1000,0,4000,0,""],["D01.0419.02","Chlorpheniramine Maleate 2 mg/5 ml Syrup","S","ml","bottle of 60 ml",6000,0,12000,9000,""],["D02.0411.06","Chlorpheniramine Maleate 4mg Tablet","PP","tablet","Pack of 10 x 10 Tablets",5000,0,11000,5000,""],["","Dapagliflozin 10 mg Film-Coated Tablet","S","tablet","-",3300,0,55890,0,""],["D02.0607.04","Digoxin 0.25 mg Tablet","S","tablet","Pack of 240 tabs (Blister)",60,0,240,0,""],["D02.0616.12","Diltiazem HCl 30 mg Tablet","S","tablet","pack of 100 tablet",4000,0,12000,2000,""],["D01.0606.03","Diphenhydramine HCl Expectorant (Adult)","S","ml","pack of 9000 ml (Pack of 100 Bottles x 90ml)",5400,0,9000,18000,""],["D01.0607.05","Diphenhydramine HCl Expectorant (Paediatric) 7mg/5ml","S","ml","pack of 6000 ml (Pack of 100 Bottles x 60ml)",15000,0,42000,6000,""],["D02.0008.05","Diphenoxylate with Atropine Sulphate Tablet","PP","tablet","Pack of 10 x 10 Tablets",600,0,1000,800,""],["D07.0602.02","Doxycycline 100 mg Capsule","S","capsule","Pack of 500 caps",150,0,500,0,""],["D02.0807.03","Enalapril 10 mg Tablet","S","tablet","pack of 100 tablet",2600,0,6000,2000,""],["D01.3641.03","Ethyl Chloride Spray","S","cannister","Can",2,0,5,2,""],["D02.1006.02","Felodipine 10 mg EXTENDED RELEASE Tablet","S","tablet","Pack of 2 x 15 tablets",7000,0,0,0,""],["D02.1006.01","Felodipine 5 mg EXTENDED RELEASE Tablet","DC","tablet","Pack of 2 x 15 tablets",600,0,0,0,"TB"],["D02.1004.02","Folic Acid 5 mg Tablet","S","tablet","Pack of 100 x 10 Tablets",2000,0,6000,0,""],["D02.1005.05","Frusemide 40 mg Tablet","S","tablet","Pack of 500 tabs (Blister)",7000,0,21000,0,""],["D02.1204.06","Gliclazide 30 mg MODIFIED RELEASE Tablet","S","tablet","Pack of 10 x 10 Tablets",150000,0,150000,270000,""],["D02.1204.05","Gliclazide 80 mg Tablet","S","tablet","Pack of 10 x 10 Tablets",6000,0,20000,0,""],["D01.0804.04","Glycerin 25%, Sodium Chloride 15% Enema, 20ml (Ravin)","S","tube","pack of 10 tube",20,0,50,30,""],["D02.1202.04","Glyceryl Trinitrate 0.5 mg Tablet","S","tablet","pack of 150 tablet  (5 x 30 Tablets)",1350,0,4800,1500,""],["D07.1203.02","Griseofulvin 125mg Tablet","S","tablet","-",300,0,1200,0,""],["D02.1406.07","Hydrochlorothiazide 25 mg Tablet","S","tablet","pack of 1500 tablet (Pack of 50 x 30 Tablets)",15000,0,39000,13500,""],["D01.1407.05","Hydrocortisone 1% Cream","PP","gram","jar of 450 gram",900,0,1350,1800,""],["D02.1403.07","Hyoscine N-Butylbromide 10 mg Tablet","PP","tablet","pack of 500 tablet",500,0,1000,500,""],["D02.1601.12","Ibuprofen 200 mg Tablet","S","tablet","Pack of 1000",500,0,2000,0,""],["D02.1606.02","Isosorbide Dinitrate 10 mg Tablet","S","tablet","Pack of 1000 tabs (Blister)",2000,0,5000,2000,""],["D02.2205.07","Labetalol HCl 100 mg Tablet","S","tablet","bottle of 50 tablet",600,0,1900,0,""],["D02.2201.03","Levodopa 200 mg, Benserazide 50 mg Tablet","S","tablet","pack of 100 tablet",500,0,1800,0,""],["D02.2204.07","Levothyroxine Sodium 100 mcg Tablet","S","tablet","Pack of 100 tabs (Blister)",3000,0,9000,1000,""],["D02.2204.05","Levothyroxine Sodium 25 mcg Tablet","DC","tablet","pack of 100 tablet (4 x 25 Tablets)",300,0,900,400,""],["D01.2203.10","Lignocaine 2% Jelly","S","tube","tube of 20g",20,0,30,30,""],["D02.2202.02","Lopinavir 200 mg and Ritonavir 50 mg Tablet","DC","tablet","Botlle of 120 tablets",240,0,960,0,""],["D02.2415.01","Medroxyprogesterone Acetate 5 mg Tablet","S","tablet","Pack of 100 tabs (Blister)",80,0,100,200,""],["D02.2403.01","Mefenamic Acid 250 mg Capsule","PP","capsule","Pack of 100 x 10 Capsules",1000,0,3000,0,""],["D02.2406.04","Metformin HCl 500 mg Tablet","PP","tablet","Pack of 10 x 10 Tablets",230000,0,220000,300000,""],["D02.2406.06","Metformin HCl 500 mg EXTENDED RELEASE Tablet","S","tablet","Pack of 10 x 10 Tablets",20000,0,80000,0,""],["D02.2409.08","Methyldopa 250 mg Tablet","S","tablet","pack of 90 tablet",1350,0,4500,0,""],["D02.2412.08","Metoprolol Tartrate 100 mg Tablet","S","tablet","Pack of 10 x 10 Tablets",12000,0,36000,0,""],["D02.2413.05","Metronidazole 200 mg Tablet","PP","tablet","Pack of 100 tabs (Blister)",600,0,700,1000,""],["D02.2806.02","Omeprazole 20 mg Capsule","DC","capsule","Pack of 2 x 7 Capsules",90,0,462,0,""],["D02.3002.01","Pantoprazole 40 mg Tablet","S","tablet","pack of 14 tablet",3500,0,9800,1680,""],["D02.3001.01","Paracetamol 500 mg Tablet","PP","tablet","Pack of 100 x 10 Tablets",12000,0,26000,10000,""],["D02.3030.03","Perindopril 4 mg Tablet","S","tablet","pack of 30 tablet",27000,0,75600,0,""],["D02.3030.02","Perindopril 8 mg Tablet","S","tablet","Pack of 3 x 10 Tablets",43200,0,120960,12960,""],["","Phenytoin Sodium 30 mg Capsule","DC","capsule","Pack of 200 caps",150,0,800,0,""],["D02.3011.10","Phenytoin Sodium 100 mg Capsule","S","capsule","Pack of 200 caps",1200,0,5800,0,""],["D02.3014.01","Potassium Chloride 600 mg SR Tablet","S","tablet","Pack of 1000 tabs (Blister)",700,0,2000,0,""],["D01.3023.08","Potassium Citrate 3g/10ml Mixture BPC","S","ml","pack of 6000 ml (Pack of 50 Bottles x 120ml)",6000,0,10800,6000,""],["D02.3015.04","Prazosin HCl 1 mg Tablet","S","tablet","pack of 100 tablet (10 x 10 Tablets)",4000,0,11000,3000,""],["D02.3015.05","Prazosin HCl 2 mg Tablet","S","tablet","pack of 100 tablet (Blister)",4000,0,12000,2000,""],["D02.3016.01","Prednisolone 5 mg Tablet","S","tablet","Pack of 100 x 10 Tablets",1500,0,5000,1000,""],["D02.3022.01","Prochlorperazine Maleate 5mg Tablet","PP","tablet","pack of 1000 tablet",400,0,2000,0,""],["D02.3023.02","Prolase Tablet","PP","tablet","Pack of 50 x 10 Tablets",1000,0,1500,2000,""],["D01.3031.06","Promethazine HCl 5 mg/5 ml Syrup","S","ml","bottle of 60 millilitre",1500,0,4800,0,""],["D02.3028.02","Propranolol HCl 40 mg Tablet","S","tablet","Pack of 100 x 10 Tablets",600,0,1000,1000,""],["D02.3405.02","Rosuvastatin 20 mg Tablet","S","tablet","Pack of 10 x 10 Tablets",4000,0,9740,4200,""],["D01.1603.03","Salbutamol 100 mcg/dose Inhaler (200 doses)","S","cannister","cannister",200,0,400,200,""],["D02.3701.01","Salicylazosulphapyridine (Sulfasalazine) 500 mg Tablet","DC","tablet","pack of 100 tablet",100,0,300,100,""],["D02.3603.03","Selegiline HCl 5 mg Tablet","DC","tablet","pack of 100 tablet",150,0,600,100,""],["D02.2207.09","Simvastatin 40 mg Tablet","PP","tablet","Pack of 10 x 10 Tablets",48000,0,64800,64800,""],["D03.3603.05","Sodium Chloride 0.9% 500mL IV soln","S","bottle","pack of 10 bottle",50,0,90,50,""],["D02.4201.02","Sodium Valproate 200 mg Tablet","S","tablet","Pack of 100 tabs (Blister)",3500,0,9000,1500,""],["D02.3602.05","Spironolactone 25 mg Tablet","S","tablet","pack of 500 tablet",1000,0,3000,0,""],["D02.3811.01","Telmisartan 40 mg Tablet","S","tablet","Pack of 3 x 10 Tablets",700,0,2000,0,""],["D02.3811.02","Telmisartan 80 mg Tablet","S","tablet","Pack of 3 x 10 Tablets",1500,0,1020,1200,""],["D07.3803.02","Tenofovir Disoproxil Fumarate 300mg, Emtricitabine 200mg Tab","DC","tablet","pack of 30 tablet",1800,0,330,1200,""],["D02.3803.04","Thiamine Mononitrate 10 mg Tablet","DC","tablet","pack of 6930 tablet (Pack of 99 x 7 x 10 Tablets)",1500,0,0,0,"TB"],["D02.4202.02","Vitamin B Complex Tablet","PP","tablet","pack of 6930 ablet",34650,0,83160,34650,""],["D02.5001.01","Zidovudine 300 mg  Lamivudine 150 mg Tablet","DC","tablet","pack of 60 tablet",240,0,480,480,""]];

    const STORAGE_KEY = 'appl_minmax_inventory_v1';
    const GITHUB_CFG_KEY = 'appl_minmax_github_cfg_v1';

    let items = [];
    let targetSPP = 3.5;
    let targetDC = 4.5;
    let currentView = 'inventory';
    let typeFilter = 'ALL';
    let poTypeFilter = 'ALL';
    let sortField = 'name';
    let sortAsc = true;
    let stockAdjustMode = 'set';
    let pendingConfirmCallback = null;
    let hasUnsavedGithubChanges = false;

    let ghConnected = false;
    let ghConfig = null;
    let ghFileSha = null;
    let ghOnline = navigator.onLine;
    let ghSaveDebounceTimer = null;
    let ghPushInFlight = null;

    let excelImportState = {
      sheetName: '',
      fileName: '',
      rawDataRows: [],
      stockColumns: [],
      selectedStockColIdx: -1,
      colMap: {},
      entries: [],
      activeTab: 'all',
      markMissingAsTB: false
    };

    let usageImportState = {
      sheetName: '',
      fileName: '',
      rawDataRows: [],
      usageColumns: [],
      selectedUsageColIdx: -1,
      colMap: {},
      entries: [],
      activeTab: 'all',
      roundValues: true
    };

    function normalizeItemType(val) {
      const s = String(val ?? '').trim().toUpperCase();
      if (s === 'DC' || s === 'KAUNTER' || s === 'COUNTER') return 'Kaunter';
      return 'Stor';
    }

    function formatNum(num) {
      const n = Number(num);
      if (!isFinite(n)) return '0';
      return n.toLocaleString('en-US', { maximumFractionDigits: 2 });
    }

    function escapeHtml(str) {
      return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    }

    function buildDefaultItems() {
      return RAW_DATASET.map((r, idx) => ({
        id: 'item_' + (idx + 1),
        code: r[0] || '',
        name: r[1] || '',
        type: normalizeItemType(r[2]),
        sku: (r[3] || 'unit').toLowerCase(),
        packaging: r[4] || '-',
        monthlyUsage: Number(r[5]) || 0,
        backOrder: Number(r[6]) || 0,
        stockBalance: Number(r[7]) || 0,
        toOrder: Number(r[8]) || 0,
        note: r[9] || ''
      }));
    }

    function loadData() {
      try {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed.items) && parsed.items.length > 0) {
            items = parsed.items.map((it, idx) => ({
              id: it.id || ('item_' + (idx + 1)),
              code: it.code || '',
              name: it.name || '',
              type: normalizeItemType(it.type),
              sku: (it.sku || 'unit').toLowerCase(),
              packaging: it.packaging || '-',
              monthlyUsage: Math.max(0, Number(it.monthlyUsage) || 0),
              backOrder: Math.max(0, Number(it.backOrder) || 0),
              stockBalance: Math.max(0, Number(it.stockBalance) || 0),
              toOrder: Math.max(0, Number(it.toOrder) || 0),
              note: it.note || ''
            }));
          } else {
            items = buildDefaultItems();
          }
          targetSPP = Math.max(0.5, Number(parsed.targetSPP) || 3.5);
          targetDC = Math.max(0.5, Number(parsed.targetDC) || 4.5);
          document.getElementById('targetSPP').value = targetSPP;
          document.getElementById('targetDC').value = targetDC;
          if (parsed.sheetName) {
            const badge = document.getElementById('sheetBadge');
            if (badge) badge.textContent = parsed.sheetName;
          }
          return;
        }
      } catch (err) {
        console.warn('Could not load saved local state:', err);
      }
      items = buildDefaultItems();
    }

    function computeMetrics(item) {
      const usage = Math.max(0, Number(item.monthlyUsage) || 0);
      const stock = Math.max(0, Number(item.stockBalance) || 0);
      const backOrder = Math.max(0, Number(item.backOrder) || 0);
      const toOrder = Math.max(0, Number(item.toOrder) || 0);
      const isTB = String(item.note || '').trim().toUpperCase() === 'TB' && stock === 0;

      const min = usage;
      const buffer = usage * 2;
      const max = usage * 3;
      const targetMonths = item.type === 'Kaunter' ? targetDC : targetSPP;

      let currentMonths = 0;
      if (isTB) {
        currentMonths = 0;
      } else if (usage > 0) {
        currentMonths = (stock + backOrder) / usage;
      } else {
        currentMonths = (stock + backOrder) > 0 ? 99 : 0;
      }

      const targetQty = usage * targetMonths;
      const suggestedTopUp = Math.max(0, Math.round(targetQty - (stock + backOrder)));

      let projectedMonths = 0;
      if (usage > 0) {
        projectedMonths = (stock + backOrder + toOrder) / usage;
      } else {
        projectedMonths = (stock + backOrder + toOrder) > 0 ? 99 : 0;
      }

      let status = 'healthy';
      if (isTB || (usage > 0 && currentMonths < 1)) {
        status = 'critical';
      } else if (usage > 0 && currentMonths < 2) {
        status = 'low';
      } else if (currentMonths > targetMonths || (currentMonths >= 99 && (stock + backOrder) > 0)) {
        status = 'overstock';
      }

      return {
        min,
        buffer,
        max,
        targetMonths,
        currentMonths,
        suggestedTopUp,
        projectedMonths,
        status,
        isTB
      };
    }

    function saveData(options = {}) {
      const { skipGithub = false, immediateGithub = false } = options;
      try {
        const sheetName = document.getElementById('sheetBadge')?.textContent || 'P4 26 FINAL';
        localStorage.setItem(STORAGE_KEY, JSON.stringify({
          items,
          targetSPP,
          targetDC,
          sheetName
        }));
      } catch (err) {
        console.warn('Could not save state locally:', err);
      }

      if (!skipGithub && ghConnected) {
        hasUnsavedGithubChanges = true;
        updateSaveIndicator('pending');
        if (ghConfig?.autoPush !== false) {
          if (immediateGithub) {
            pushStateToGithub(false);
          } else {
            if (ghSaveDebounceTimer) clearTimeout(ghSaveDebounceTimer);
            ghSaveDebounceTimer = setTimeout(() => {
              pushStateToGithub(false);
            }, 800);
          }
        }
      } else {
        updateSaveIndicator('saved');
      }
    }

    function updateSaveIndicator(state) {
      const el = document.getElementById('saveStatusText');
      if (!el) return;
      if (state === 'pending') {
        el.textContent = 'Saving...';
      } else if (state === 'github_pending') {
        el.textContent = 'Save (Unsynced)';
      } else {
        el.textContent = 'Saved';
      }
    }

    function manualSaveNow() {
      if (ghSaveDebounceTimer) {
        clearTimeout(ghSaveDebounceTimer);
        ghSaveDebounceTimer = null;
      }
      saveData({ skipGithub: true });
      if (ghConnected) {
        pushStateToGithub(true);
      } else {
        updateSaveIndicator('saved');
        showToast('All edits saved to browser storage.', 'teal');
      }
    }

    // ==================== GITHUB REPOSITORY PERSISTENCE ====================
    function encodeUtf8ToBase64(str) {
      const bytes = new TextEncoder().encode(str);
      let binary = '';
      for (let i = 0; i < bytes.length; i++) {
        binary += String.fromCharCode(bytes[i]);
      }
      return btoa(binary);
    }

    function decodeBase64ToUtf8(b64) {
      const clean = String(b64 || '').replace(/\s+/g, '');
      const binary = atob(clean);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) {
        bytes[i] = binary.charCodeAt(i);
      }
      return new TextDecoder().decode(bytes);
    }

    function normalizeRepoInput(rawOwner, rawRepo) {
      let owner = String(rawOwner || '').trim().replace(/^@/, '');
      let repo = String(rawRepo || '').trim();

      const urlMatch = (repo || owner).match(/github\.com\/([^\/\s]+)\/([^\/\s?#]+)/i);
      if (urlMatch) {
        owner = urlMatch[1];
        repo = urlMatch[2];
      } else if (!repo && owner.includes('/')) {
        const parts = owner.split('/').filter(Boolean);
        owner = parts[0] || '';
        repo = parts[1] || '';
      }

      repo = repo.replace(/\.git$/i, '');
      return { owner, repo };
    }

    function readSavedGithubSettings() {
      try {
        const raw = localStorage.getItem(GITHUB_CFG_KEY);
        if (!raw) return null;
        return JSON.parse(raw);
      } catch (_) {
        return null;
      }
    }

    function saveGithubSettings(cfg) {
      localStorage.setItem(GITHUB_CFG_KEY, JSON.stringify({
        owner: cfg.owner,
        repo: cfg.repo,
        branch: cfg.branch || 'main',
        path: cfg.path || 'data/appl-inventory.json',
        token: cfg.token,
        autoPush: Boolean(cfg.autoPush),
        autoPull: cfg.autoPull !== false
      }));
    }

    function getGithubContentsUrl(cfg, includeBranch = true) {
      const encodedPath = String(cfg.path || 'data/appl-inventory.json')
        .replace(/^\/+/, '')
        .split('/')
        .map(seg => encodeURIComponent(seg))
        .join('/');
      const branchParam = (includeBranch && cfg.branch) ? `?ref=${encodeURIComponent(cfg.branch)}` : '';
      return `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${encodedPath}${branchParam}`;
    }

    function updateGithubStatusUI(mode, detailText = '') {
      const dot = document.getElementById('githubStatusDot');
      const label = document.getElementById('githubStatusLabel');
      const btn = document.getElementById('githubStatusBtn');
      const quickPushBtn = document.getElementById('githubQuickPushBtn');
      const badge = document.getElementById('ghModalStateBadge');
      const detail = document.getElementById('ghDetailStatus');

      if (!dot || !label || !btn) return;

      if (quickPushBtn) {
        quickPushBtn.classList.toggle('hidden', !ghConnected);
        quickPushBtn.classList.toggle('inline-flex', ghConnected);
      }

      if (mode === 'connected') {
        dot.className = 'w-2.5 h-2.5 rounded-full bg-emerald-500 shrink-0';
        label.textContent = ghConfig?.repo ? `GitHub: ${ghConfig.repo}` : 'GitHub Connected';
        btn.className = 'inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-800 border border-emerald-300 text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer';
        if (badge) {
          badge.className = 'px-2.5 py-0.5 text-xs font-semibold rounded-full bg-emerald-100 text-emerald-800';
          badge.textContent = 'GitHub Connected';
        }
      } else if (mode === 'syncing') {
        dot.className = 'w-2.5 h-2.5 rounded-full bg-amber-400 animate-ping shrink-0';
        label.textContent = 'Syncing...';
        btn.className = 'inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-300 text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer';
        if (badge) {
          badge.className = 'px-2.5 py-0.5 text-xs font-semibold rounded-full bg-amber-100 text-amber-800';
          badge.textContent = 'Syncing...';
        }
      } else if (mode === 'offline') {
        dot.className = 'w-2.5 h-2.5 rounded-full bg-rose-500 shrink-0';
        label.textContent = 'Sync Issue (Local)';
        btn.className = 'inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-800 border border-rose-300 text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer';
        if (badge) {
          badge.className = 'px-2.5 py-0.5 text-xs font-semibold rounded-full bg-rose-100 text-rose-800';
          badge.textContent = 'Offline / Check Token';
        }
      } else {
        dot.className = 'w-2.5 h-2.5 rounded-full bg-slate-400 shrink-0';
        label.textContent = 'Connect GitHub';
        btn.className = 'inline-flex items-center gap-2 px-3 py-2 rounded-lg bg-slate-100 hover:bg-slate-200/80 text-slate-700 border border-slate-300 text-xs sm:text-sm font-semibold shadow-sm transition cursor-pointer';
        if (badge) {
          badge.className = 'px-2.5 py-0.5 text-xs font-semibold rounded-full bg-slate-100 text-slate-700';
          badge.textContent = 'Local Mode';
        }
      }

      if (detail && detailText) {
        detail.textContent = detailText;
      }
    }

    function applyGithubSnapshotData(snapData) {
      if (!snapData || !Array.isArray(snapData.items)) return false;
      items = snapData.items.map((it, idx) => ({
        id: it.id || ('item_' + (idx + 1) + '_' + Math.random().toString(36).slice(2, 6)),
        code: it.code || '',
        name: it.name || '',
        type: normalizeItemType(it.type),
        sku: (it.sku || 'unit').toLowerCase(),
        packaging: it.packaging || '-',
        monthlyUsage: Math.max(0, Number(it.monthlyUsage) || 0),
        backOrder: Math.max(0, Number(it.backOrder) || 0),
        stockBalance: Math.max(0, Number(it.stockBalance) || 0),
        toOrder: Math.max(0, Number(it.toOrder) || 0),
        note: it.note || ''
      }));
      targetSPP = Math.max(0.5, Number(snapData.targetSPP) || 3.5);
      targetDC = Math.max(0.5, Number(snapData.targetDC) || 4.5);
      document.getElementById('targetSPP').value = targetSPP;
      document.getElementById('targetDC').value = targetDC;
      if (snapData.sheetName) {
        const badge = document.getElementById('sheetBadge');
        if (badge) badge.textContent = snapData.sheetName;
      }
      saveData({ skipGithub: true });
      renderAll();
      return true;
    }

    async function verifyGithubRepoAccess(cfg) {
      const repoUrl = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}`;
      const res = await fetch(repoUrl, {
        headers: {
          'Accept': 'application/vnd.github+json',
          'Authorization': `Bearer ${cfg.token}`,
          'X-GitHub-Api-Version': '2022-11-28'
        }
      });
      const body = await res.json().catch(() => ({}));
      if (!res.ok) {
        if (res.status === 401) {
          throw new Error('Invalid or expired GitHub token (401 Unauthorized).');
        }
        if (res.status === 404) {
          throw new Error(`Repository "${cfg.owner}/${cfg.repo}" not found or token lacks access (404).`);
        }
        throw new Error(body.message || `GitHub repository check failed (${res.status})`);
      }
      return body;
    }

    async function fetchGithubFileInfo(cfg = ghConfig) {
      if (!cfg?.owner || !cfg?.repo || !cfg?.token) {
        throw new Error('GitHub owner, repository, and token are required.');
      }
      const url = getGithubContentsUrl(cfg, true);
      const res = await fetch(url, {
        headers: {
          'Accept': 'application/vnd.github+json',
          'Authorization': `Bearer ${cfg.token}`,
          'X-GitHub-Api-Version': '2022-11-28'
        }
      });

      if (res.status === 404) {
        return { exists: false, sha: null, data: null };
      }

      const body = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(body.message || `GitHub API error (${res.status})`);
      }

      ghFileSha = body.sha || null;
      let parsedData = null;
      if (body.content) {
        const jsonText = decodeBase64ToUtf8(body.content);
        parsedData = JSON.parse(jsonText);
      }
      return { exists: true, sha: body.sha || null, data: parsedData };
    }

    async function commitSnapshotToGithub(cfg, retryOnConflict = true) {
      const info = await fetchGithubFileInfo(cfg);
      const currentSha = info.exists ? info.sha : ghFileSha;

      const sheetName = document.getElementById('sheetBadge')?.textContent || 'P4 26 FINAL';
      const snapshot = {
        version: 1,
        updatedAt: new Date().toISOString(),
        sheetName,
        targetSPP,
        targetDC,
        items
      };

      const encodedPath = String(cfg.path || 'data/appl-inventory.json')
        .replace(/^\/+/, '')
        .split('/')
        .map(seg => encodeURIComponent(seg))
        .join('/');
      const putUrl = `https://api.github.com/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${encodedPath}`;

      const payload = {
        message: `Update APPL inventory (${items.length} items) - ${new Date().toISOString().slice(0, 19)}`,
        content: encodeUtf8ToBase64(JSON.stringify(snapshot, null, 2)),
        branch: cfg.branch || 'main'
      };
      if (currentSha) {
        payload.sha = currentSha;
      }

      const res = await fetch(putUrl, {
        method: 'PUT',
        headers: {
          'Accept': 'application/vnd.github+json',
          'Authorization': `Bearer ${cfg.token}`,
          'X-GitHub-Api-Version': '2022-11-28',
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(payload)
      });

      const result = await res.json().catch(() => ({}));
      if ((res.status === 409 || res.status === 422) && retryOnConflict) {
        ghFileSha = null;
        return commitSnapshotToGithub(cfg, false);
      }
      if (!res.ok) {
        throw new Error(result.message || `GitHub commit failed (${res.status})`);
      }

      ghFileSha = result.content?.sha || currentSha || null;
      return result;
    }

    async function pushStateToGithub(notifyUser = false) {
      if (!ghConnected || !ghConfig) {
        if (notifyUser) {
          openGithubModal();
          showToast('Enter your GitHub repo and token to connect.', 'amber');
        }
        return;
      }
      if (!navigator.onLine) {
        ghOnline = false;
        updateGithubStatusUI('offline', 'Offline. Changes are saved locally and can be pushed when online.');
        if (notifyUser) showToast('Offline: changes remain saved locally.', 'rose');
        return;
      }

      if (ghPushInFlight) {
        return ghPushInFlight;
      }

      ghPushInFlight = (async () => {
        try {
          updateGithubStatusUI('syncing', `Pushing snapshot to ${ghConfig.owner}/${ghConfig.repo}:${ghConfig.path}...`);
          await commitSnapshotToGithub(ghConfig, true);
          hasUnsavedGithubChanges = false;
          updateSaveIndicator('saved');
          const timeStr = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
          updateGithubStatusUI(
            'connected',
            `Synced with ${ghConfig.owner}/${ghConfig.repo} (${ghConfig.branch}:${ghConfig.path}) at ${timeStr}.`
          );
          if (notifyUser) showToast('Saved inventory snapshot to GitHub.', 'teal');
        } catch (err) {
          console.error('GitHub push failed:', err);
          updateSaveIndicator('github_pending');
          updateGithubStatusUI('offline', `GitHub push failed (${err.message}). Changes remain saved locally.`);
          if (notifyUser) showToast(`GitHub push failed: ${err.message}`, 'rose');
        } finally {
          ghPushInFlight = null;
        }
      })();

      return ghPushInFlight;
    }

    async function reloadStateFromGithub(notifyUser = false) {
      if (!ghConnected || !ghConfig) {
        if (notifyUser) showToast('Connect a GitHub repository first.', 'amber');
        return;
      }
      if (!navigator.onLine) {
        ghOnline = false;
        updateGithubStatusUI('offline', 'Offline. Cannot pull from GitHub right now.');
        if (notifyUser) showToast('You are offline.', 'rose');
        return;
      }

      try {
        updateGithubStatusUI('syncing', `Pulling snapshot from ${ghConfig.owner}/${ghConfig.repo}:${ghConfig.path}...`);
        const info = await fetchGithubFileInfo(ghConfig);
        if (info.exists && info.data && applyGithubSnapshotData(info.data)) {
          ghFileSha = info.sha;
          hasUnsavedGithubChanges = false;
          updateSaveIndicator('saved');
          updateGithubStatusUI(
            'connected',
            `Pulled ${items.length} items from ${ghConfig.owner}/${ghConfig.repo} (${ghConfig.branch}:${ghConfig.path}).`
          );
          if (notifyUser) showToast('Pulled latest inventory from GitHub.', 'teal');
        } else {
          await commitSnapshotToGithub(ghConfig, true);
          hasUnsavedGithubChanges = false;
          updateSaveIndicator('saved');
          updateGithubStatusUI(
            'connected',
            `Created ${ghConfig.path} in ${ghConfig.owner}/${ghConfig.repo} (${ghConfig.branch}).`
          );
          if (notifyUser) showToast(`Initialized ${ghConfig.path} in GitHub repository.`, 'teal');
        }
      } catch (err) {
        console.error('GitHub pull failed:', err);
        updateGithubStatusUI('offline', `GitHub pull failed (${err.message}). Using local data.`);
        if (notifyUser) showToast(`GitHub pull failed: ${err.message}`, 'rose');
      }
    }

    function readModalGithubConfig() {
      const rawOwner = document.getElementById('ghOwnerInput').value;
      const rawRepo = document.getElementById('ghRepoInput').value;
      const { owner, repo } = normalizeRepoInput(rawOwner, rawRepo);
      const branch = String(document.getElementById('ghBranchInput').value || 'main').trim() || 'main';
      const path = String(document.getElementById('ghPathInput').value || 'data/appl-inventory.json').trim().replace(/^\/+/, '') || 'data/appl-inventory.json';
      const token = String(document.getElementById('ghTokenInput').value || '').trim();
      const autoPush = Boolean(document.getElementById('ghAutoPushCheck').checked);
      const autoPull = Boolean(document.getElementById('ghAutoPullCheck').checked);

      document.getElementById('ghOwnerInput').value = owner;
      document.getElementById('ghRepoInput').value = repo;

      if (!owner || !repo || !token) {
        throw new Error('Please enter GitHub Owner, Repository Name, and Personal Access Token.');
      }

      return { owner, repo, branch, path, token, autoPush, autoPull };
    }

    function setGithubModalFeedback(errorMsg = '', successMsg = '') {
      const errBox = document.getElementById('ghErrorBox');
      const okBox = document.getElementById('ghSuccessBox');
      if (errBox) {
        errBox.textContent = errorMsg;
        errBox.classList.toggle('hidden', !errorMsg);
      }
      if (okBox) {
        okBox.textContent = successMsg;
        okBox.classList.toggle('hidden', !successMsg);
      }
    }

    async function testGithubFromModal() {
      setGithubModalFeedback('', '');
      const testBtn = document.getElementById('ghTestBtn');
      if (testBtn) testBtn.disabled = true;
      try {
        const cfg = readModalGithubConfig();
        const repoInfo = await verifyGithubRepoAccess(cfg);
        const fileInfo = await fetchGithubFileInfo(cfg);
        const fileStatus = fileInfo.exists
          ? `Found existing file "${cfg.path}" (${Array.isArray(fileInfo.data?.items) ? fileInfo.data.items.length + ' items' : 'JSON'}).`
          : `File "${cfg.path}" does not exist yet and will be created on sync.`;
        setGithubModalFeedback(
          '',
          `Connection successful to ${repoInfo.full_name} (default branch: ${repoInfo.default_branch || 'main'}). ${fileStatus}`
        );
      } catch (err) {
        setGithubModalFeedback(err.message || 'Connection test failed.', '');
      } finally {
        if (testBtn) testBtn.disabled = false;
      }
    }

    async function initGithubConnection(cfg, options = {}) {
      const { userInitiated = false, pullRemote = true } = options;
      const { owner, repo } = normalizeRepoInput(cfg.owner, cfg.repo);
      const cleanCfg = {
        owner,
        repo,
        branch: String(cfg.branch || 'main').trim() || 'main',
        path: String(cfg.path || 'data/appl-inventory.json').trim().replace(/^\/+/, '') || 'data/appl-inventory.json',
        token: String(cfg.token || '').trim(),
        autoPush: Boolean(cfg.autoPush),
        autoPull: cfg.autoPull !== false
      };

      if (!cleanCfg.owner || !cleanCfg.repo || !cleanCfg.token) {
        throw new Error('Please enter GitHub Owner, Repository Name, and Personal Access Token.');
      }

      ghConfig = cleanCfg;
      ghConnected = true;
      ghFileSha = null;
      saveGithubSettings(cleanCfg);

      updateGithubStatusUI('syncing', `Connecting to ${cleanCfg.owner}/${cleanCfg.repo}...`);
      await verifyGithubRepoAccess(cleanCfg);
      const info = await fetchGithubFileInfo(cleanCfg);

      if (pullRemote && info.exists && info.data && Array.isArray(info.data.items) && info.data.items.length > 0) {
        applyGithubSnapshotData(info.data);
      } else {
        await commitSnapshotToGithub(cleanCfg, true);
      }

      updateGithubStatusUI(
        'connected',
        `Connected to ${cleanCfg.owner}/${cleanCfg.repo} (${cleanCfg.branch}:${cleanCfg.path}).`
      );
      if (userInitiated) {
        showToast(`Connected to GitHub (${cleanCfg.owner}/${cleanCfg.repo}).`, 'teal');
      }
    }

    function openGithubModal() {
      const saved = readSavedGithubSettings() || ghConfig;
      setGithubModalFeedback('', '');

      document.getElementById('ghOwnerInput').value = saved?.owner || '';
      document.getElementById('ghRepoInput').value = saved?.repo || '';
      document.getElementById('ghBranchInput').value = saved?.branch || 'main';
      document.getElementById('ghPathInput').value = saved?.path || 'data/appl-inventory.json';
      document.getElementById('ghTokenInput').value = saved?.token || '';
      document.getElementById('ghAutoPushCheck').checked = saved?.autoPush !== false;
      document.getElementById('ghAutoPullCheck').checked = saved?.autoPull !== false;

      const modal = document.getElementById('githubModal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeGithubModal() {
      const modal = document.getElementById('githubModal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    async function connectGithubFromModal() {
      setGithubModalFeedback('', '');
      try {
        const cfg = readModalGithubConfig();
        await initGithubConnection(cfg, { userInitiated: true, pullRemote: cfg.autoPull });
        closeGithubModal();
      } catch (err) {
        setGithubModalFeedback(err.message || 'Could not connect to GitHub.', '');
      }
    }

    function disconnectGithub() {
      if (ghSaveDebounceTimer) {
        clearTimeout(ghSaveDebounceTimer);
        ghSaveDebounceTimer = null;
      }
      ghConnected = false;
      ghConfig = null;
      ghFileSha = null;
      localStorage.removeItem(GITHUB_CFG_KEY);
      updateGithubStatusUI('local', 'Disconnected from GitHub. Changes are saved locally in this browser.');
      closeGithubModal();
      showToast('Disconnected from GitHub; using local browser storage.', 'amber');
    }

    window.addEventListener('online', () => {
      ghOnline = true;
      if (ghConnected) {
        updateGithubStatusUI('connected', `Back online. Connected to ${ghConfig?.owner}/${ghConfig?.repo}.`);
        if (ghConfig?.autoPush) pushStateToGithub(false);
      }
    });

    window.addEventListener('offline', () => {
      ghOnline = false;
      if (ghConnected) {
        updateGithubStatusUI('offline', 'Network offline. Changes are saved locally until you reconnect.');
      }
    });

    // ==================== RENDERING & KPI SUMMARY ====================
    function renderAll() {
      const enriched = items.map(item => ({
        ...item,
        metrics: computeMetrics(item)
      }));

      const total = enriched.length;
      const criticalCount = enriched.filter(i => i.metrics.status === 'critical').length;
      const lowCount = enriched.filter(i => i.metrics.status === 'low').length;
      const healthyCount = enriched.filter(i => i.metrics.status === 'healthy').length;
      const overstockCount = enriched.filter(i => i.metrics.status === 'overstock').length;
      const reorderCount = enriched.filter(i => (Number(i.toOrder) || 0) > 0).length;

      document.getElementById('statTotal').textContent = total;
      document.getElementById('statCritical').textContent = criticalCount;
      document.getElementById('statLow').textContent = lowCount;
      document.getElementById('statHealthy').textContent = healthyCount + overstockCount;
      document.getElementById('statOverstockSub').textContent = `(${overstockCount} overstock)`;
      document.getElementById('statReorder').textContent = reorderCount;
      document.getElementById('tabReorderBadge').textContent = reorderCount;

      const query = (document.getElementById('searchInput')?.value || '').trim().toLowerCase();
      const statusVal = document.getElementById('statusFilter')?.value || 'all';

      const filtered = enriched.filter(item => {
        if (typeFilter !== 'ALL' && item.type !== typeFilter) return false;

        if (statusVal === 'critical' && item.metrics.status !== 'critical') return false;
        if (statusVal === 'low' && item.metrics.status !== 'low') return false;
        if (statusVal === 'healthy' && item.metrics.status !== 'healthy') return false;
        if (statusVal === 'overstock' && item.metrics.status !== 'overstock') return false;
        if (statusVal === 'healthy_over' && !['healthy', 'overstock'].includes(item.metrics.status)) return false;
        if (statusVal === 'has_order' && !((Number(item.toOrder) || 0) > 0)) return false;

        if (query) {
          const hay = `${item.code || ''} ${item.name || ''} ${item.packaging || ''} ${item.sku || ''}`.toLowerCase();
          if (!hay.includes(query)) return false;
        }
        return true;
      });

      document.querySelectorAll('.kpi-card').forEach(el => {
        el.classList.remove('ring-2', 'ring-teal-500', 'border-teal-500');
      });
      const kpiMap = {
        all: 'kpi-all',
        critical: 'kpi-critical',
        low: 'kpi-low',
        healthy_over: 'kpi-healthy_over',
        has_order: 'kpi-has_order'
      };
      if (kpiMap[statusVal]) {
        document.getElementById(kpiMap[statusVal])?.classList.add('ring-2', 'ring-teal-500', 'border-teal-500');
      }

      filtered.sort((a, b) => {
        let va, vb;
        if (['currentMonths', 'suggestedTopUp', 'projectedMonths'].includes(sortField)) {
          va = a.metrics[sortField];
          vb = b.metrics[sortField];
        } else {
          va = a[sortField];
          vb = b[sortField];
        }
        if (typeof va === 'string') {
          const cmp = va.localeCompare(vb, undefined, { sensitivity: 'base' });
          return sortAsc ? cmp : -cmp;
        }
        return sortAsc ? (va - vb) : (vb - va);
      });

      ['name', 'type', 'monthlyUsage', 'backOrder', 'stockBalance', 'currentMonths', 'suggestedTopUp', 'toOrder', 'projectedMonths'].forEach(f => {
        const el = document.getElementById('sort-' + f);
        if (el) el.textContent = sortField === f ? (sortAsc ? '▲' : '▼') : '';
      });

      document.getElementById('showingCount').textContent = `Showing ${filtered.length} of ${total}`;

      renderInventoryBody(filtered);
      renderPoList(enriched);
    }

    function renderInventoryBody(list) {
      const tbody = document.getElementById('inventoryTableBody');
      if (!list.length) {
        tbody.innerHTML = `
          <tr>
            <td colspan="12" class="py-12 text-center text-slate-400 text-sm">
              No matching inventory items found. Try adjusting your search or filter criteria.
            </td>
          </tr>
        `;
        return;
      }

      tbody.innerHTML = list.map(item => {
        const m = item.metrics;
        const typeBadge = item.type === 'Kaunter'
          ? `<span class="inline-flex items-center px-2 py-0.5 rounded-md text-xs font-semibold bg-purple-100 text-purple-800 border border-purple-200">Kaunter</span>`
          : `<span class="inline-flex items-center px-2 py-0.5 rounded-md text-xs font-semibold bg-teal-50 text-teal-800 border border-teal-200">Stor</span>`;

        let tempohBadge = '';
        if (m.isTB) {
          tempohBadge = `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-bold bg-rose-100 text-rose-700 border border-rose-200">TB &bull; 0.00</span>`;
        } else if (m.status === 'critical') {
          tempohBadge = `<span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-bold bg-rose-100 text-rose-700 tabular-nums">${m.currentMonths >= 99 ? '∞' : m.currentMonths.toFixed(2)}</span>`;
        } else if (m.status === 'low') {
          tempohBadge = `<span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-amber-100 text-amber-800 tabular-nums">${m.currentMonths.toFixed(2)}</span>`;
        } else if (m.status === 'overstock') {
          tempohBadge = `<span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-blue-100 text-blue-700 tabular-nums">${m.currentMonths >= 99 ? '∞' : m.currentMonths.toFixed(2)}</span>`;
        } else {
          tempohBadge = `<span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-semibold bg-emerald-100 text-emerald-800 tabular-nums">${m.currentMonths.toFixed(2)}</span>`;
        }

        const barRatio = m.max > 0 ? Math.min(100, Math.round(((item.stockBalance + item.backOrder) / m.max) * 100)) : 0;
        const barColor = m.status === 'critical' ? 'bg-rose-500' : m.status === 'low' ? 'bg-amber-500' : m.status === 'overstock' ? 'bg-blue-500' : 'bg-emerald-500';

        const projText = m.projectedMonths >= 99 ? '∞' : m.projectedMonths.toFixed(2);
        const projClass = item.toOrder > 0 ? 'font-bold text-teal-700 bg-teal-50 px-2 py-0.5 rounded-md' : 'text-slate-600';

        return `
          <tr class="hover:bg-slate-50/90 transition group">
            <td class="py-2.5 px-3.5 align-middle">
              <div class="font-semibold text-slate-900 leading-snug flex items-center gap-1.5 flex-wrap">
                <span>${escapeHtml(item.name)}</span>
                ${m.isTB ? '<span class="px-1.5 py-0.5 text-[10px] font-bold bg-rose-600 text-white rounded">TB</span>' : ''}
              </div>
              <div class="text-xs text-slate-500 mt-0.5 flex items-center gap-2 flex-wrap">
                ${item.code ? `<span class="font-mono text-[11px] text-slate-600 bg-slate-100 px-1.5 py-0.2 rounded">${escapeHtml(item.code)}</span>` : ''}
                <span>${escapeHtml(item.packaging)}</span>
              </div>
            </td>
            <td class="py-2.5 px-2.5 text-center align-middle">${typeBadge}</td>
            <td class="py-2.5 px-2.5 text-center align-middle text-xs font-medium text-slate-600">${escapeHtml(item.sku)}</td>
            <td class="py-2.5 px-2.5 text-right align-middle">
              <input type="number" min="0" step="any" value="${item.monthlyUsage}"
                onchange="updateInlineField('${item.id}', 'monthlyUsage', this.value)"
                class="w-24 text-right px-2 py-1 text-sm font-medium tabular-nums bg-transparent hover:bg-slate-100 focus:bg-white border border-transparent hover:border-slate-300 focus:border-teal-500 rounded-md focus:outline-none transition" />
            </td>
            <td class="py-2.5 px-3 align-middle">
              <div class="text-[11px] text-slate-600 tabular-nums flex items-center justify-between gap-1">
                <span title="Min (1x)">${formatNum(m.min)}</span>
                <span class="text-slate-300">/</span>
                <span title="Buffer (2x)" class="font-medium text-slate-700">${formatNum(m.buffer)}</span>
                <span class="text-slate-300">/</span>
                <span title="Max (3x)">${formatNum(m.max)}</span>
              </div>
              <div class="w-full h-1.5 bg-slate-200 rounded-full overflow-hidden mt-1">
                <div class="h-full ${barColor} rounded-full transition-all" style="width: ${barRatio}%"></div>
              </div>
            </td>
            <td class="py-2.5 px-2.5 text-right align-middle">
              <input type="number" min="0" step="any" value="${item.backOrder}"
                onchange="updateInlineField('${item.id}', 'backOrder', this.value)"
                class="w-20 text-right px-2 py-1 text-sm tabular-nums bg-transparent hover:bg-slate-100 focus:bg-white border border-transparent hover:border-slate-300 focus:border-teal-500 rounded-md focus:outline-none transition text-slate-600" />
            </td>
            <td class="py-2.5 px-2.5 text-right align-middle">
              <input type="number" min="0" step="any" value="${item.stockBalance}"
                onchange="updateInlineField('${item.id}', 'stockBalance', this.value)"
                class="w-24 text-right px-2 py-1 text-sm font-semibold tabular-nums bg-slate-50 hover:bg-slate-100 focus:bg-white border border-slate-200 focus:border-teal-500 rounded-md focus:outline-none transition text-slate-900" />
            </td>
            <td class="py-2.5 px-2.5 text-center align-middle">${tempohBadge}</td>
            <td class="py-2.5 px-2.5 text-right align-middle">
              ${m.suggestedTopUp > 0
                ? `<button type="button" onclick="copySuggestedToOrder('${item.id}', ${m.suggestedTopUp})" title="Click to copy ${formatNum(m.suggestedTopUp)} into To Order" class="text-xs font-semibold text-teal-700 hover:text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-200 px-2 py-1 rounded-md tabular-nums transition cursor-pointer">+${formatNum(m.suggestedTopUp)}</button>`
                : `<span class="text-xs text-slate-400 tabular-nums">0</span>`
              }
            </td>
            <td class="py-2.5 px-2.5 text-right align-middle">
              <input type="number" min="0" step="any" value="${item.toOrder}"
                onchange="updateInlineField('${item.id}', 'toOrder', this.value)"
                class="w-24 text-right px-2 py-1 text-sm font-bold tabular-nums ${item.toOrder > 0 ? 'bg-teal-50 text-teal-800 border-teal-400' : 'bg-white text-slate-700 border-slate-200'} focus:bg-white border rounded-md focus:border-teal-600 focus:outline-none transition" />
            </td>
            <td class="py-2.5 px-2.5 text-center align-middle tabular-nums text-xs ${projClass}">
              ${projText}
            </td>
            <td class="py-2.5 px-2.5 text-center align-middle">
              <div class="inline-flex items-center gap-1">
                <button type="button" onclick="openStockUpdateModal('${item.id}')" title="Quick Stock Update" class="p-1.5 text-slate-500 hover:text-teal-600 hover:bg-teal-50 rounded-lg transition cursor-pointer">
                  <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15"/></svg>
                </button>
                <button type="button" onclick="openItemModal('${item.id}')" title="Edit Item" class="p-1.5 text-slate-500 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition cursor-pointer">
                  <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M15.232 5.232l3.536 3.536m-2.036-5.036a2.5 2.5 0 113.536 3.536L6.5 21.036H3v-3.572L16.732 3.732z"/></svg>
                </button>
                <button type="button" onclick="confirmDeleteItem('${item.id}')" title="Delete Item" class="p-1.5 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition cursor-pointer">
                  <svg class="w-4 h-4" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16"/></svg>
                </button>
              </div>
            </td>
          </tr>
        `;
      }).join('');
    }

    function renderPoList(enriched) {
      const poItems = enriched.filter(i => {
        if ((Number(i.toOrder) || 0) <= 0) return false;
        if (poTypeFilter !== 'ALL' && i.type !== poTypeFilter) return false;
        return true;
      });

      document.getElementById('poDate').textContent = new Date().toLocaleDateString('en-MY', {
        year: 'numeric', month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit'
      });
      document.getElementById('poSummaryText').textContent = `${poItems.length} item${poItems.length === 1 ? '' : 's'} to order`;

      const tbody = document.getElementById('poTableBody');
      if (!poItems.length) {
        tbody.innerHTML = `
          <tr>
            <td colspan="8" class="py-10 text-center text-slate-400 text-sm">
              No items currently have <strong>To Order &gt; 0</strong> for this filter.
            </td>
          </tr>
        `;
        return;
      }

      tbody.innerHTML = poItems.map((item, idx) => {
        const m = item.metrics;
        const projText = m.projectedMonths >= 99 ? '∞' : m.projectedMonths.toFixed(2);
        return `
          <tr class="hover:bg-slate-50">
            <td class="py-2.5 px-3 text-center text-slate-500 tabular-nums">${idx + 1}</td>
            <td class="py-2.5 px-3 font-mono text-xs text-slate-700">${escapeHtml(item.code || '-')}</td>
            <td class="py-2.5 px-3">
              <div class="font-semibold text-slate-900">${escapeHtml(item.name)}</div>
              <div class="text-xs text-slate-500">${escapeHtml(item.packaging)}</div>
            </td>
            <td class="py-2.5 px-3 text-center">
              <span class="px-2 py-0.5 rounded text-xs font-semibold ${item.type === 'Kaunter' ? 'bg-purple-100 text-purple-800' : 'bg-teal-50 text-teal-800'}">${escapeHtml(item.type)}</span>
            </td>
            <td class="py-2.5 px-3 text-center text-xs text-slate-600">${escapeHtml(item.sku)}</td>
            <td class="py-2.5 px-3 text-right tabular-nums text-slate-700">${formatNum(item.stockBalance)}</td>
            <td class="py-2.5 px-3 text-right tabular-nums font-bold text-teal-700">${formatNum(item.toOrder)}</td>
            <td class="py-2.5 px-3 text-center tabular-nums font-medium text-slate-700">${projText} mo</td>
          </tr>
        `;
      }).join('');
    }

    function switchView(view) {
      currentView = view;
      document.getElementById('view-inventory').classList.toggle('hidden', view !== 'inventory');
      document.getElementById('view-reorder').classList.toggle('hidden', view !== 'reorder');

      const tabInv = document.getElementById('tab-inventory');
      const tabPo = document.getElementById('tab-reorder');
      if (view === 'inventory') {
        tabInv.className = 'px-4 py-2.5 text-sm font-semibold border-b-2 border-teal-600 text-teal-700 transition cursor-pointer';
        tabPo.className = 'px-4 py-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-800 transition cursor-pointer flex items-center gap-2';
      } else {
        tabInv.className = 'px-4 py-2.5 text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-800 transition cursor-pointer';
        tabPo.className = 'px-4 py-2.5 text-sm font-semibold border-b-2 border-teal-600 text-teal-700 transition cursor-pointer flex items-center gap-2';
      }
    }

    function applyKpiFilter(filterKey) {
      document.getElementById('statusFilter').value = filterKey;
      if (currentView !== 'inventory') switchView('inventory');
      renderAll();
    }

    function setTypeFilter(type) {
      typeFilter = type;
      ['ALL', 'Stor', 'Kaunter'].forEach(t => {
        const btn = document.getElementById('type-' + t);
        if (!btn) return;
        if (t === type) {
          btn.className = 'type-pill px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer';
        } else {
          btn.className = 'type-pill px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer';
        }
      });
      renderAll();
    }

    function setPoTypeFilter(type) {
      poTypeFilter = type;
      ['ALL', 'Stor', 'Kaunter'].forEach(t => {
        const btn = document.getElementById('po-type-' + t);
        if (!btn) return;
        if (t === type) {
          btn.className = 'po-type-pill px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer';
        } else {
          btn.className = 'po-type-pill px-3 py-1.5 rounded-md text-slate-600 hover:text-slate-900 transition cursor-pointer';
        }
      });
      renderAll();
    }

    function sortBy(field) {
      if (sortField === field) {
        sortAsc = !sortAsc;
      } else {
        sortField = field;
        sortAsc = field === 'name' || field === 'type';
      }
      renderAll();
    }

    function updateTargets() {
      targetSPP = Math.max(0.5, Number(document.getElementById('targetSPP').value) || 3.5);
      targetDC = Math.max(0.5, Number(document.getElementById('targetDC').value) || 4.5);
      saveData();
      renderAll();
      showToast(`Targets updated: Stor ${targetSPP} mo, Kaunter ${targetDC} mo`, 'teal');
    }

    function updateInlineField(id, field, rawVal) {
      const item = items.find(i => i.id === id);
      if (!item) return;
      const val = Math.max(0, Number(rawVal) || 0);
      item[field] = val;
      if (field === 'stockBalance' && val > 0 && item.note === 'TB') {
        item.note = '';
      }
      saveData({ immediateGithub: true });
      renderAll();
    }

    function copySuggestedToOrder(id, suggested) {
      const item = items.find(i => i.id === id);
      if (!item) return;
      item.toOrder = Math.max(0, Number(suggested) || 0);
      saveData();
      renderAll();
      showToast(`Set To Order = ${formatNum(item.toOrder)} for ${item.name}`, 'teal');
    }

    function openItemModal(id = null) {
      const modal = document.getElementById('itemModal');
      const title = document.getElementById('itemModalTitle');
      document.getElementById('editItemId').value = id || '';

      if (id) {
        const item = items.find(i => i.id === id);
        if (!item) return;
        title.textContent = 'Edit Inventory Item';
        document.getElementById('fCode').value = item.code || '';
        document.getElementById('fType').value = normalizeItemType(item.type);
        document.getElementById('fSku').value = item.sku || 'tablet';
        document.getElementById('fName').value = item.name || '';
        document.getElementById('fPackaging').value = item.packaging || '';
        document.getElementById('fUsage').value = item.monthlyUsage || 0;
        document.getElementById('fBackOrder').value = item.backOrder || 0;
        document.getElementById('fStock').value = item.stockBalance || 0;
        document.getElementById('fToOrder').value = item.toOrder || 0;
        document.getElementById('fNoteTB').checked = String(item.note || '').toUpperCase() === 'TB';
      } else {
        title.textContent = 'Add New Item';
        document.getElementById('itemForm').reset();
        document.getElementById('fType').value = 'Stor';
        document.getElementById('fSku').value = 'tablet';
      }

      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeItemModal() {
      const modal = document.getElementById('itemModal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    function saveItemForm(e) {
      e.preventDefault();
      const id = document.getElementById('editItemId').value;
      const payload = {
        code: document.getElementById('fCode').value.trim(),
        type: normalizeItemType(document.getElementById('fType').value),
        sku: document.getElementById('fSku').value.trim().toLowerCase() || 'unit',
        name: document.getElementById('fName').value.trim(),
        packaging: document.getElementById('fPackaging').value.trim() || '-',
        monthlyUsage: Math.max(0, Number(document.getElementById('fUsage').value) || 0),
        backOrder: Math.max(0, Number(document.getElementById('fBackOrder').value) || 0),
        stockBalance: Math.max(0, Number(document.getElementById('fStock').value) || 0),
        toOrder: Math.max(0, Number(document.getElementById('fToOrder').value) || 0),
        note: document.getElementById('fNoteTB').checked ? 'TB' : ''
      };

      if (!payload.name) return;

      if (id) {
        const idx = items.findIndex(i => i.id === id);
        if (idx !== -1) {
          items[idx] = { ...items[idx], ...payload };
          showToast(`Updated "${payload.name}"`, 'teal');
        }
      } else {
        items.unshift({
          id: 'item_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
          ...payload
        });
        showToast(`Added "${payload.name}"`, 'teal');
      }

      saveData();
      closeItemModal();
      renderAll();
    }

    function openStockUpdateModal(id = null) {
      const modal = document.getElementById('stockUpdateModal');
      const select = document.getElementById('suItemSelect');
      const sorted = [...items].sort((a, b) => a.name.localeCompare(b.name));

      select.innerHTML = sorted.map(it =>
        `<option value="${it.id}">${escapeHtml(it.name)} (${formatNum(it.stockBalance)} ${escapeHtml(it.sku)})</option>`
      ).join('');

      if (id && items.some(i => i.id === id)) {
        select.value = id;
      }
      setStockAdjustMode('set');
      onStockUpdateItemChange();

      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeStockUpdateModal() {
      const modal = document.getElementById('stockUpdateModal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    function setStockAdjustMode(mode) {
      stockAdjustMode = mode;
      ['set', 'add', 'sub'].forEach(m => {
        const btn = document.getElementById('suMode-' + m);
        if (!btn) return;
        if (m === mode) {
          btn.className = 'px-3 py-2 text-xs font-semibold rounded-lg border border-teal-600 bg-teal-50 text-teal-700 transition cursor-pointer';
        } else {
          btn.className = 'px-3 py-2 text-xs font-semibold rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 transition cursor-pointer';
        }
      });

      const label = document.getElementById('suQtyLabel');
      const input = document.getElementById('suQtyInput');
      const currentItem = items.find(i => i.id === document.getElementById('suItemSelect').value);

      if (mode === 'set') {
        label.textContent = 'New Stock Balance';
        input.value = currentItem ? currentItem.stockBalance : 0;
      } else if (mode === 'add') {
        label.textContent = 'Quantity Received (+ Stock In)';
        input.value = '';
      } else {
        label.textContent = 'Quantity Dispensed (- Stock Out)';
        input.value = '';
      }
      updateStockModalPreview();
    }

    function onStockUpdateItemChange() {
      const item = items.find(i => i.id === document.getElementById('suItemSelect').value);
      if (!item) return;
      document.getElementById('suCurrentStock').textContent = `${formatNum(item.stockBalance)} ${item.sku}`;
      if (stockAdjustMode === 'set') {
        document.getElementById('suQtyInput').value = item.stockBalance;
      }
      updateStockModalPreview();
    }

    function updateStockModalPreview() {
      const item = items.find(i => i.id === document.getElementById('suItemSelect').value);
      if (!item) return;
      const qty = Math.max(0, Number(document.getElementById('suQtyInput').value) || 0);
      let nextStock = item.stockBalance;
      if (stockAdjustMode === 'set') nextStock = qty;
      else if (stockAdjustMode === 'add') nextStock = item.stockBalance + qty;
      else if (stockAdjustMode === 'sub') nextStock = Math.max(0, item.stockBalance - qty);

      const mo = item.monthlyUsage > 0 ? ((nextStock + item.backOrder) / item.monthlyUsage).toFixed(2) : '∞';
      document.getElementById('suNewStockPreview').textContent = `${formatNum(nextStock)} ${item.sku} (${mo} mo)`;
    }

    function saveStockUpdate(e) {
      e.preventDefault();
      const item = items.find(i => i.id === document.getElementById('suItemSelect').value);
      if (!item) return;
      const qty = Math.max(0, Number(document.getElementById('suQtyInput').value) || 0);

      if (stockAdjustMode === 'set') item.stockBalance = qty;
      else if (stockAdjustMode === 'add') item.stockBalance += qty;
      else if (stockAdjustMode === 'sub') item.stockBalance = Math.max(0, item.stockBalance - qty);

      if (item.stockBalance > 0 && item.note === 'TB') {
        item.note = '';
      }
      saveData();
      closeStockUpdateModal();
      renderAll();
      showToast(`Stock updated for "${item.name}": ${formatNum(item.stockBalance)} ${item.sku}`, 'teal');
    }

    function openConfirmModal(title, message, onConfirm) {
      document.getElementById('confirmTitle').textContent = title;
      document.getElementById('confirmMessage').textContent = message;
      pendingConfirmCallback = onConfirm;
      const okBtn = document.getElementById('confirmOkBtn');
      okBtn.onclick = () => {
        const cb = pendingConfirmCallback;
        closeConfirmModal();
        if (typeof cb === 'function') cb();
      };
      const modal = document.getElementById('confirmModal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeConfirmModal() {
      const modal = document.getElementById('confirmModal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
      pendingConfirmCallback = null;
    }

    function confirmAutoFill() {
      openConfirmModal(
        'Auto-Fill Suggested Orders',
        'Populate "To Order" with the calculated Suggested quantity for all items currently below their target months?',
        () => {
          let count = 0;
          items.forEach(item => {
            const m = computeMetrics(item);
            if (m.suggestedTopUp > 0) {
              item.toOrder = m.suggestedTopUp;
              count++;
            }
          });
          saveData();
          renderAll();
          showToast(`Auto-filled suggested orders for ${count} items.`, 'teal');
        }
      );
    }

    function confirmClearOrders() {
      openConfirmModal(
        'Clear All Order Quantities',
        'Set "To Order" back to 0 for all items in the tracker?',
        () => {
          items.forEach(item => { item.toOrder = 0; });
          saveData();
          renderAll();
          showToast('All order quantities cleared.', 'amber');
        }
      );
    }

    function confirmDeleteItem(id) {
      const item = items.find(i => i.id === id);
      if (!item) return;
      openConfirmModal(
        'Delete Item',
        `Remove "${item.name}" from your inventory tracker?`,
        () => {
          items = items.filter(i => i.id !== id);
          saveData();
          renderAll();
          showToast(`Deleted "${item.name}".`, 'rose');
        }
      );
    }

    // ==================== EXCEL IMPORT / EXPORT ====================
    function ensureSheetRef(sheet) {
      if (!sheet) return;
      let maxR = 0, maxC = 0, found = false;
      Object.keys(sheet).forEach(key => {
        if (key[0] === '!') return;
        const cell = XLSX.utils.decode_cell(key);
        if (cell.r > maxR) maxR = cell.r;
        if (cell.c > maxC) maxC = cell.c;
        found = true;
      });
      if (found) {
        sheet['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
      }
    }

    function cleanCellText(v) {
      return String(v ?? '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
    }

    function parseStockNumber(val) {
      if (typeof val === 'number' && !isNaN(val)) return { num: val, isTB: false, valid: true };
      const s = String(val ?? '').trim();
      if (!s) return { num: 0, isTB: false, valid: false };
      if (s.toUpperCase() === 'TB') return { num: 0, isTB: true, valid: true };
      const cleaned = s.replace(/,/g, '');
      if (/^-?\d+(\.\d+)?$/.test(cleaned)) {
        return { num: parseFloat(cleaned), isTB: false, valid: true };
      }
      return { num: 0, isTB: false, valid: false };
    }

    function normalizeDrugKey(name) {
      let s = String(name || '').toLowerCase();
      s = s.replace(/[\r\n]+/g, ' ');
      s = s.replace(/(\d+(?:\.\d+)?)\s*(mg|mcg|g|ml|l|iu|%)\b/g, '$1$2');
      s = s.replace(/\btablets?\b|\btabs?\b/g, 'tablet');
      s = s.replace(/\bcapsules?\b|\bcaps?\b/g, 'capsule');
      s = s.replace(/\bsuspensions?\b|\bsusp\b/g, 'suspension');
      s = s.replace(/\bsolutions?\b|\bsoln\b/g, 'solution');
      s = s.replace(/\binjections?\b|\binj\b/g, 'injection');
      s = s.replace(/\bsuppository\b|\bsuppositories\b|\bsupp\b/g, 'suppository');
      s = s.replace(/\bcannisters?\b|\bcanisters?\b/g, 'cannister');
      s = s.replace(/\bextended\s+release\b/g, 'er');
      s = s.replace(/\bmodified\s+release\b/g, 'mr');
      s = s.replace(/\bsustained\s+release\b/g, 'sr');
      s = s.replace(/\band\b|\bwith\b|\+/g, ' ');
      s = s.replace(/\bhcl\b|\bhydrochloride\b/g, 'hcl');
      s = s.replace(/[^a-z0-9.%]+/g, ' ');
      return s.trim().replace(/\s+/g, ' ');
    }

    function findMatchingTrackerItem(excelName, excelCode) {
      const codeClean = cleanCellText(excelCode).toUpperCase();
      if (codeClean && codeClean !== '-') {
        const byCode = items.find(i => i.code && i.code.trim().toUpperCase() === codeClean);
        if (byCode) return byCode;
      }

      const rawLower = cleanCellText(excelName).toLowerCase();
      const exact = items.find(i => i.name.trim().toLowerCase() === rawLower);
      if (exact) return exact;

      const normTarget = normalizeDrugKey(excelName);
      if (!normTarget) return null;

      for (const it of items) {
        if (normalizeDrugKey(it.name) === normTarget) return it;
      }

      const targetTokens = normTarget.split(' ').filter(Boolean);
      const targetNums = targetTokens.filter(t => /\d/.test(t)).sort().join('|');
      const releaseMods = ['er', 'mr', 'sr'];
      const targetMods = targetTokens.filter(t => releaseMods.includes(t)).sort().join('|');

      let bestMatch = null;
      let bestScore = 0;

      for (const it of items) {
        const candNorm = normalizeDrugKey(it.name);
        const candTokens = candNorm.split(' ').filter(Boolean);
        const candNums = candTokens.filter(t => /\d/.test(t)).sort().join('|');
        const candMods = candTokens.filter(t => releaseMods.includes(t)).sort().join('|');

        if (targetNums !== candNums) continue;
        if (targetMods !== candMods) continue;

        const setA = new Set(targetTokens);
        const setB = new Set(candTokens);
        let inter = 0;
        setA.forEach(t => { if (setB.has(t)) inter++; });
        const union = new Set([...setA, ...setB]).size;
        const score = union > 0 ? inter / union : 0;

        if (score >= 0.72 && score > bestScore) {
          bestScore = score;
          bestMatch = it;
        }
      }
      return bestMatch;
    }

    function parseSheetForStockImport(sheet) {
      ensureSheetRef(sheet);
      const grid = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
      if (!grid || grid.length < 2) return null;

      const merges = sheet['!merges'] || [];
      merges.forEach(m => {
        if (m.s.r <= 40) {
          const val = grid[m.s.r]?.[m.s.c];
          if (val !== undefined && val !== '') {
            for (let r = m.s.r; r <= Math.min(m.e.r, grid.length - 1); r++) {
              for (let c = m.s.c; c <= m.e.c; c++) {
                if (grid[r] && (grid[r][c] === '' || grid[r][c] === undefined)) {
                  grid[r][c] = val;
                }
              }
            }
          }
        }
      });

      let bestHeaderRow = -1;
      let bestScore = 0;
      const scanLimit = Math.min(grid.length, 45);

      for (let r = 0; r < scanLimit; r++) {
        const row = grid[r] || [];
        const joined = row.map(cleanCellText).join(' | ').toLowerCase();
        if (!joined) continue;

        let score = 0;
        if (/item\s*description|drug\s*\/?\s*non-?drug\s*name|drug\s*name|nama\s*ubat|item\s*name/.test(joined)) score += 5;
        if (/good\s*stock|stock\s*balance|available.*qty|closing\s*balance|baki\s*stok|on\s*hand/.test(joined)) score += 5;
        if (/\bsku\b|uom|packaging|item\s*code/.test(joined)) score += 2;

        if (score > bestScore) {
          bestScore = score;
          bestHeaderRow = r;
        }
      }

      if (bestHeaderRow === -1) bestHeaderRow = 0;

      const maxCols = Math.max(...grid.slice(0, Math.min(grid.length, bestHeaderRow + 30)).map(r => r.length), 1);
      const headers = [];
      const nextRow = grid[bestHeaderRow + 1] || [];
      const nextJoined = nextRow.map(cleanCellText).join(' ').toLowerCase();
      const combineNext = /\(sku\)|balance|qty|stock|order/.test(nextJoined) && !/\d{3,}/.test(nextJoined);

      for (let c = 0; c < maxCols; c++) {
        const p1 = cleanCellText(grid[bestHeaderRow]?.[c]);
        const p2 = combineNext ? cleanCellText(nextRow[c]) : '';
        let combined = p1;
        if (p2 && p2.toLowerCase() !== p1.toLowerCase()) {
          combined = p1 ? `${p1} ${p2}` : p2;
        }
        headers.push(combined);
      }

      const dataStartRow = combineNext ? bestHeaderRow + 2 : bestHeaderRow + 1;
      const rawRows = grid.slice(dataStartRow).filter(r => r && r.some(cell => cleanCellText(cell) !== ''));
      if (!rawRows.length) return null;

      let nameCol = headers.findIndex(h => /item\s*description|drug\s*\/?\s*non-?drug\s*name|drug\s*name|nama\s*ubat|description/i.test(h));
      if (nameCol === -1) {
        let bestTextCol = -1, bestTextScore = 0;
        for (let c = 0; c < maxCols; c++) {
          let alphaCount = 0;
          rawRows.slice(0, 30).forEach(r => {
            const txt = cleanCellText(r[c]);
            if (txt.length >= 6 && /[a-zA-Z]{4,}/.test(txt)) alphaCount++;
          });
          if (alphaCount > bestTextScore) {
            bestTextScore = alphaCount;
            bestTextCol = c;
          }
        }
        nameCol = bestTextCol;
      }
      if (nameCol === -1) return null;

      const codeCol = headers.findIndex(h => /^item\s*code$|^drug\s*code$|^code$|^kod/i.test(h));
      const skuCol = headers.findIndex(h => /^sku$|^uom$|^unit$/i.test(h));
      const packCol = headers.findIndex(h => /packaging/i.test(h));
      const typeCol = headers.findIndex(h => /^type$|^kategori$/i.test(h));
      const usageCol = headers.findIndex(h => /monthly\s*usage|kegunaan/i.test(h));

      const numericCounts = new Array(maxCols).fill(0);
      rawRows.forEach(r => {
        const rowName = cleanCellText(r[nameCol]);
        if (!rowName || /^total|^jumlah|^printed|^page\s*\d/i.test(rowName)) return;
        for (let c = 0; c < maxCols; c++) {
          if (c === nameCol || c === codeCol || c === skuCol || c === packCol) continue;
          if (parseStockNumber(r[c]).valid) numericCounts[c]++;
        }
      });

      const stockColCandidates = [];
      const usedCols = new Set();

      headers.forEach((h, c) => {
        if (!h || c === nameCol) return;
        if (/good\s*stock|stock\s*balance|available.*qty|available\s*stock|closing\s*balance|on\s*hand|baki\s*stok/i.test(h)) {
          let targetCol = c;
          if (numericCounts[c] === 0) {
            if (c + 1 < maxCols && numericCounts[c + 1] > 0) targetCol = c + 1;
            else if (c - 1 >= 0 && numericCounts[c - 1] > 0) targetCol = c - 1;
          }
          if (numericCounts[targetCol] > 0 && !usedCols.has(targetCol)) {
            usedCols.add(targetCol);
            const colLetter = XLSX.utils.encode_col(targetCol);
            const priority = /good\s*stock|stock\s*balance/i.test(h) ? 1 : 2;
            stockColCandidates.push({
              colIdx: targetCol,
              label: `${h} [${colLetter}]`,
              priority,
              count: numericCounts[targetCol]
            });
          }
        }
      });

      for (let c = 0; c < maxCols; c++) {
        if (c === nameCol || c === codeCol || c === skuCol || c === packCol || usedCols.has(c)) continue;
        if (numericCounts[c] >= Math.max(2, Math.floor(rawRows.length * 0.15))) {
          const colLetter = XLSX.utils.encode_col(c);
          const hLabel = headers[c] ? headers[c] : 'Numeric Column';
          const isIndexCol = /^no\.?$|^#$|^bil$/i.test(headers[c] || '');
          if (!isIndexCol) {
            stockColCandidates.push({
              colIdx: c,
              label: `${hLabel} [${colLetter}]`,
              priority: 3,
              count: numericCounts[c]
            });
          }
        }
      }

      stockColCandidates.sort((a, b) => a.priority - b.priority || b.count - a.count);
      if (!stockColCandidates.length) return null;

      return {
        rawDataRows: rawRows,
        stockColumns: stockColCandidates,
        colMap: { nameCol, codeCol, skuCol, packCol, typeCol, usageCol }
      };
    }

    function handleExcelImport(event) {
      const file = event.target.files?.[0];
      event.target.value = '';
      if (!file) return;

      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = XLSX.read(data, { type: 'array' });

          let parsed = null;
          let chosenSheet = '';
          for (const sName of wb.SheetNames) {
            const attempt = parseSheetForStockImport(wb.Sheets[sName]);
            if (attempt && attempt.stockColumns.length > 0) {
              parsed = attempt;
              chosenSheet = sName;
              break;
            }
          }

          if (!parsed) {
            showToast('Could not detect drug & stock columns in the uploaded file.', 'rose');
            return;
          }

          excelImportState = {
            sheetName: chosenSheet,
            fileName: file.name,
            rawDataRows: parsed.rawDataRows,
            stockColumns: parsed.stockColumns,
            selectedStockColIdx: parsed.stockColumns[0].colIdx,
            colMap: parsed.colMap,
            entries: [],
            activeTab: 'all',
            markMissingAsTB: false
          };

          document.getElementById('impMarkMissingTB').checked = false;
          buildExcelImportEntries();
          openExcelImportModal();
        } catch (err) {
          console.error('Excel import error:', err);
          showToast('Failed to read Excel file. Please ensure it is a valid .xlsx/.xls/.csv.', 'rose');
        }
      };
      reader.readAsArrayBuffer(file);
    }

    function buildExcelImportEntries() {
      const { rawDataRows, selectedStockColIdx, colMap } = excelImportState;
      const aggregated = new Map();

      rawDataRows.forEach(row => {
        const rawName = cleanCellText(row[colMap.nameCol]);
        if (!rawName) return;
        if (/^(total|grand\s*total|jumlah|page\s*\d|printed\s*by|report|item\s*description|drug\s*name)$/i.test(rawName)) return;
        if (rawName.length < 3 || !/[a-zA-Z]/.test(rawName)) return;

        const parsedStock = parseStockNumber(row[selectedStockColIdx]);
        if (!parsedStock.valid && cleanCellText(row[selectedStockColIdx]) !== '') return;

        const code = colMap.codeCol >= 0 ? cleanCellText(row[colMap.codeCol]) : '';
        const sku = colMap.skuCol >= 0 ? cleanCellText(row[colMap.skuCol]).toLowerCase() : '';
        const pack = colMap.packCol >= 0 ? cleanCellText(row[colMap.packCol]) : '';
        const rawType = colMap.typeCol >= 0 ? cleanCellText(row[colMap.typeCol]) : 'Stor';
        const usage = colMap.usageCol >= 0 ? (parseStockNumber(row[colMap.usageCol]).num || 0) : 0;

        const aggKey = normalizeDrugKey(rawName) || rawName.toLowerCase();
        if (aggregated.has(aggKey)) {
          const prev = aggregated.get(aggKey);
          prev.excelStock += Math.max(0, parsedStock.num);
          if (parsedStock.isTB && prev.excelStock === 0) prev.isTB = true;
        } else {
          aggregated.set(aggKey, {
            excelName: rawName,
            excelCode: code,
            excelSku: sku || 'tablet',
            excelPack: pack || '-',
            excelType: normalizeItemType(rawType),
            excelUsage: Math.max(0, usage),
            excelStock: Math.max(0, parsedStock.num),
            isTB: parsedStock.isTB
          });
        }
      });

      const entries = [];
      const matchedTrackerIds = new Set();
      let seq = 1;

      aggregated.forEach(rec => {
        const matched = findMatchingTrackerItem(rec.excelName, rec.excelCode);
        if (matched && !matchedTrackerIds.has(matched.id)) {
          matchedTrackerIds.add(matched.id);
          entries.push({
            uid: 'imp_' + (seq++),
            kind: 'matched',
            included: true,
            trackerId: matched.id,
            name: matched.name,
            excelName: rec.excelName,
            code: matched.code || rec.excelCode,
            sku: matched.sku || rec.excelSku,
            packaging: matched.packaging,
            currentStock: matched.stockBalance,
            newStock: rec.excelStock,
            isTB: rec.isTB,
            newType: matched.type,
            newUsage: matched.monthlyUsage
          });
        } else if (!matched) {
          entries.push({
            uid: 'imp_' + (seq++),
            kind: 'new',
            included: false,
            trackerId: null,
            name: rec.excelName,
            excelName: rec.excelName,
            code: rec.excelCode,
            sku: rec.excelSku || 'tablet',
            packaging: rec.excelPack || '-',
            currentStock: 0,
            newStock: rec.excelStock,
            isTB: rec.isTB,
            newType: rec.excelType || 'Stor',
            newUsage: rec.excelUsage || 0
          });
        }
      });

      items.forEach(it => {
        if (!matchedTrackerIds.has(it.id)) {
          entries.push({
            uid: 'imp_' + (seq++),
            kind: 'missing',
            included: false,
            trackerId: it.id,
            name: it.name,
            excelName: '',
            code: it.code,
            sku: it.sku,
            packaging: it.packaging,
            currentStock: it.stockBalance,
            newStock: 0,
            isTB: false,
            newType: it.type,
            newUsage: it.monthlyUsage
          });
        }
      });

      excelImportState.entries = entries;
    }

    function openExcelImportModal() {
      const sel = document.getElementById('excelStockColSelect');
      sel.innerHTML = excelImportState.stockColumns.map(c =>
        `<option value="${c.colIdx}" ${c.colIdx === excelImportState.selectedStockColIdx ? 'selected' : ''}>${escapeHtml(c.label)}</option>`
      ).join('');

      document.getElementById('excelFileBadge').textContent = `${excelImportState.fileName} • ${excelImportState.sheetName}`;
      document.getElementById('impSearchInput').value = '';
      setImportTab('all');

      const modal = document.getElementById('excelImportModal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeExcelImportModal() {
      const modal = document.getElementById('excelImportModal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    function onExcelStockColumnChange() {
      excelImportState.selectedStockColIdx = Number(document.getElementById('excelStockColSelect').value);
      buildExcelImportEntries();
      renderExcelImportRows();
    }

    function setImportTab(tab) {
      excelImportState.activeTab = tab;
      ['all', 'matched', 'changed', 'missing', 'new'].forEach(t => {
        const btn = document.getElementById('impTab-' + t);
        if (!btn) return;
        const baseColor = t === 'missing' ? 'text-rose-800' : t === 'new' ? 'text-amber-800' : 'text-slate-600';
        const flexCls = (t === 'missing' || t === 'new') ? ' flex items-center gap-1.5' : '';
        if (t === tab) {
          btn.className = `imp-tab px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer${flexCls}`;
        } else {
          btn.className = `imp-tab px-3 py-1.5 rounded-md ${baseColor} hover:text-slate-900 transition cursor-pointer${flexCls}`;
        }
      });
      renderExcelImportRows();
    }

    function getFilteredImportEntries() {
      const q = (document.getElementById('impSearchInput')?.value || '').trim().toLowerCase();
      const tab = excelImportState.activeTab;
      return excelImportState.entries.filter(e => {
        if (tab === 'matched' && e.kind !== 'matched') return false;
        if (tab === 'changed' && !(e.kind === 'matched' && e.newStock !== e.currentStock)) return false;
        if (tab === 'missing' && e.kind !== 'missing') return false;
        if (tab === 'new' && e.kind !== 'new') return false;
        if (q) {
          const hay = `${e.name} ${e.excelName} ${e.code} ${e.sku}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      });
    }

    function updateImportStats() {
      const entries = excelImportState.entries;
      const matched = entries.filter(e => e.kind === 'matched');
      const matchedInc = matched.filter(e => e.included);
      const changed = matched.filter(e => e.newStock !== e.currentStock);
      const same = matched.length - changed.length;

      const missing = entries.filter(e => e.kind === 'missing');
      const missingInc = missing.filter(e => e.included);

      const newItems = entries.filter(e => e.kind === 'new');
      const newInc = newItems.filter(e => e.included);

      document.getElementById('impStatMatched').textContent = matched.length;
      document.getElementById('impStatMatchedSelected').textContent = `(${matchedInc.length} included)`;
      document.getElementById('impStatMissing').textContent = missing.length;
      document.getElementById('impStatMissingSelected').textContent = `(${missingInc.length} set to 0)`;
      document.getElementById('impStatNew').textContent = newItems.length;
      document.getElementById('impStatNewSelected').textContent = `(${newInc.length} included)`;
      document.getElementById('impStatChanged').textContent = changed.length;
      document.getElementById('impStatSame').textContent = `changed • ${same} same`;

      document.getElementById('impCountAll').textContent = entries.length;
      document.getElementById('impCountMatched').textContent = matched.length;
      document.getElementById('impCountChanged').textContent = changed.length;
      document.getElementById('impCountMissing').textContent = missing.length;
      document.getElementById('impCountNew').textContent = newItems.length;

      const totalSelected = matchedInc.length + missingInc.length + newInc.length;
      document.getElementById('impFooterSummary').innerHTML =
        `<span class="font-bold text-teal-700">${matchedInc.length}</span> matched updates &bull; ` +
        `<span class="font-bold text-rose-700">${missingInc.length}</span> missing set to 0 &bull; ` +
        `<span class="font-bold text-amber-700">${newInc.length}</span> new items to add`;

      document.getElementById('applyExcelImportBtn').disabled = totalSelected === 0;
    }

    function renderExcelImportRows() {
      updateImportStats();
      const visible = getFilteredImportEntries();
      const tbody = document.getElementById('excelImportTableBody');

      const master = document.getElementById('impMasterCheck');
      if (master) {
        master.checked = visible.length > 0 && visible.every(e => e.included);
      }

      if (!visible.length) {
        tbody.innerHTML = `
          <tr>
            <td colspan="7" class="py-10 text-center text-slate-400 text-xs">
              No items match this filter tab or search query.
            </td>
          </tr>
        `;
        return;
      }

      tbody.innerHTML = visible.map(e => {
        const diff = e.newStock - e.currentStock;
        let statusPill = '';
        let rowBg = e.included ? 'bg-white' : 'bg-slate-50/70 opacity-75';

        if (e.kind === 'matched') {
          statusPill = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-teal-100 text-teal-800">Matched</span>`;
        } else if (e.kind === 'missing') {
          statusPill = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-bold bg-rose-100 text-rose-800 border border-rose-200">Not in Excel</span>`;
          if (e.included) rowBg = 'bg-rose-50/40';
        } else {
          statusPill = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-100 text-amber-900 border border-amber-300">+ NEW ITEM</span>`;
          if (e.included) rowBg = 'bg-amber-50/40';
        }

        let diffHtml = '';
        if (e.kind === 'new') {
          diffHtml = e.included
            ? `<span class="font-semibold text-amber-700">Add to tracker</span>`
            : `<span class="text-slate-400">Excluded</span>`;
        } else if (e.kind === 'missing') {
          diffHtml = e.included
            ? `<span class="font-semibold text-rose-700">Set to 0${excelImportState.markMissingAsTB ? ' (TB)' : ''}</span>`
            : `<span class="text-slate-400">Keep (${formatNum(e.currentStock)})</span>`;
        } else if (diff === 0) {
          diffHtml = `<span class="text-slate-400">No change</span>`;
        } else if (diff > 0) {
          diffHtml = `<span class="font-bold text-emerald-600 tabular-nums">+${formatNum(diff)}</span>`;
        } else {
          diffHtml = `<span class="font-bold text-rose-600 tabular-nums">${formatNum(diff)}</span>`;
        }

        const matchedSubNote = (e.kind === 'matched' && e.excelName.toLowerCase() !== e.name.toLowerCase())
          ? `<div class="text-[11px] text-slate-500 mt-0.5">Excel name: <span class="italic">${escapeHtml(e.excelName)}</span></div>`
          : '';

        const missingSubNote = e.kind === 'missing'
          ? `<div class="text-[11px] text-rose-600 mt-0.5">Drug not present in uploaded Excel file</div>`
          : '';

        const newItemControls = (e.kind === 'new' && e.included) ? `
          <div class="mt-1.5 flex flex-wrap items-center gap-2">
            <label class="inline-flex items-center gap-1 text-[11px] text-slate-600">
              <span>Type:</span>
              <select onchange="updateImportNewMeta('${e.uid}', 'newType', this.value)" class="px-1.5 py-0.5 border border-amber-300 rounded bg-white text-slate-800 font-semibold">
                <option value="Stor" ${e.newType === 'Stor' ? 'selected' : ''}>Stor</option>
                <option value="Kaunter" ${e.newType === 'Kaunter' ? 'selected' : ''}>Kaunter</option>
              </select>
            </label>
            <label class="inline-flex items-center gap-1 text-[11px] text-slate-600">
              <span>Monthly Usage:</span>
              <input type="number" min="0" step="any" value="${e.newUsage}" onchange="updateImportNewMeta('${e.uid}', 'newUsage', this.value)" class="w-20 px-1.5 py-0.5 border border-amber-300 rounded bg-white text-right tabular-nums font-semibold" />
            </label>
          </div>
        ` : '';

        return `
          <tr class="${rowBg} hover:bg-slate-50 transition">
            <td class="py-2.5 px-3.5 align-middle">
              <label class="inline-flex items-center gap-2 cursor-pointer">
                <input type="checkbox" ${e.included ? 'checked' : ''} onchange="toggleImportRow('${e.uid}', this.checked)" class="w-4 h-4 rounded border-slate-300 text-teal-600 focus:ring-teal-500 cursor-pointer" />
                <span class="text-[11px] font-medium ${e.included ? 'text-slate-800' : 'text-slate-400'}">${e.included ? 'Include' : 'Skip'}</span>
              </label>
            </td>
            <td class="py-2.5 px-2.5 align-middle">${statusPill}</td>
            <td class="py-2.5 px-3 align-middle">
              <div class="font-semibold text-slate-900">${escapeHtml(e.name)}</div>
              ${e.code ? `<span class="font-mono text-[10px] text-slate-500">${escapeHtml(e.code)}</span>` : ''}
              ${matchedSubNote}
              ${missingSubNote}
              ${newItemControls}
            </td>
            <td class="py-2.5 px-2.5 text-center align-middle text-slate-600">${escapeHtml(e.sku)}</td>
            <td class="py-2.5 px-3 text-right align-middle tabular-nums text-slate-600">
              ${e.kind === 'new' ? '—' : formatNum(e.currentStock)}
            </td>
            <td class="py-2.5 px-3 text-right align-middle">
              <input type="number" min="0" step="any" value="${e.newStock}"
                onchange="updateImportRowStock('${e.uid}', this.value)"
                class="w-24 text-right px-2 py-1 text-xs font-bold tabular-nums bg-white border border-slate-300 rounded focus:border-teal-500 focus:outline-none" />
            </td>
            <td class="py-2.5 px-3.5 text-right align-middle">${diffHtml}</td>
          </tr>
        `;
      }).join('');
    }

    function toggleImportRow(uid, checked) {
      const entry = excelImportState.entries.find(e => e.uid === uid);
      if (entry) {
        entry.included = Boolean(checked);
        renderExcelImportRows();
      }
    }

    function toggleVisibleImportRows(checked) {
      const visible = getFilteredImportEntries();
      visible.forEach(e => { e.included = Boolean(checked); });
      renderExcelImportRows();
    }

    function bulkToggleImport(kind, include) {
      excelImportState.entries.forEach(e => {
        if (e.kind === kind) e.included = Boolean(include);
      });
      renderExcelImportRows();
    }

    function toggleMarkMissingTB(checked) {
      excelImportState.markMissingAsTB = Boolean(checked);
      renderExcelImportRows();
    }

    function selectOnlyChangedMatched() {
      excelImportState.entries.forEach(e => {
        if (e.kind === 'matched') {
          e.included = (e.newStock !== e.currentStock);
        }
      });
      renderExcelImportRows();
    }

    function updateImportRowStock(uid, val) {
      const entry = excelImportState.entries.find(e => e.uid === uid);
      if (!entry) return;
      entry.newStock = Math.max(0, Number(val) || 0);
      entry.included = true;
      renderExcelImportRows();
    }

    function updateImportNewMeta(uid, field, val) {
      const entry = excelImportState.entries.find(e => e.uid === uid);
      if (!entry) return;
      if (field === 'newType') entry.newType = normalizeItemType(val);
      if (field === 'newUsage') entry.newUsage = Math.max(0, Number(val) || 0);
    }

    function applyExcelImportSelection() {
      let updatedCount = 0;
      let missingZeroCount = 0;
      let addedNewCount = 0;

      excelImportState.entries.forEach(e => {
        if (!e.included) return;

        if (e.kind === 'matched') {
          const item = items.find(i => i.id === e.trackerId);
          if (item) {
            item.stockBalance = Math.max(0, Number(e.newStock) || 0);
            if (e.isTB && item.stockBalance === 0) item.note = 'TB';
            else if (item.stockBalance > 0 && item.note === 'TB') item.note = '';
            updatedCount++;
          }
        } else if (e.kind === 'missing') {
          const item = items.find(i => i.id === e.trackerId);
          if (item) {
            item.stockBalance = Math.max(0, Number(e.newStock) || 0);
            if (excelImportState.markMissingAsTB && item.stockBalance === 0) {
              item.note = 'TB';
            }
            missingZeroCount++;
          }
        } else if (e.kind === 'new') {
          items.push({
            id: 'item_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
            code: e.code || '',
            name: e.name,
            type: normalizeItemType(e.newType),
            sku: (e.sku || 'tablet').toLowerCase(),
            packaging: e.packaging || '-',
            monthlyUsage: Math.max(0, Number(e.newUsage) || 0),
            backOrder: 0,
            stockBalance: Math.max(0, Number(e.newStock) || 0),
            toOrder: 0,
            note: (e.isTB && e.newStock === 0) ? 'TB' : ''
          });
          addedNewCount++;
        }
      });

      saveData();
      closeExcelImportModal();
      renderAll();
      showToast(`Applied: ${updatedCount} updated, ${missingZeroCount} set to 0, ${addedNewCount} new added.`, 'teal');
    }

    function parseSheetForUsageImport(sheet) {
      ensureSheetRef(sheet);
      const grid = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
      if (!grid || grid.length < 2) return null;

      const merges = sheet['!merges'] || [];
      merges.forEach(m => {
        if (m.s.r <= 40) {
          const val = grid[m.s.r]?.[m.s.c];
          if (val !== undefined && val !== '') {
            for (let r = m.s.r; r <= Math.min(m.e.r, grid.length - 1); r++) {
              for (let c = m.s.c; c <= m.e.c; c++) {
                if (grid[r] && (grid[r][c] === '' || grid[r][c] === undefined)) {
                  grid[r][c] = val;
                }
              }
            }
          }
        }
      });

      let bestHeaderRow = -1;
      let bestScore = 0;
      const scanLimit = Math.min(grid.length, 45);

      for (let r = 0; r < scanLimit; r++) {
        const row = grid[r] || [];
        const joined = row.map(cleanCellText).join(' | ').toLowerCase();
        if (!joined) continue;

        let score = 0;
        if (/item\s*description|drug\s*\/?\s*non-?drug\s*name|drug\s*name|nama\s*ubat|item\s*name/.test(joined)) score += 5;
        if (/average\s*usage|avg\s*usage|total\s*usage|monthly\s*usage|purata/.test(joined)) score += 6;
        if (/\bsku\b|uom|item\s*code|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec/.test(joined)) score += 2;

        if (score > bestScore) {
          bestScore = score;
          bestHeaderRow = r;
        }
      }

      if (bestHeaderRow === -1) bestHeaderRow = 0;

      const maxCols = Math.max(...grid.slice(0, Math.min(grid.length, bestHeaderRow + 30)).map(r => r.length), 1);
      const headers = [];
      const nextRow = grid[bestHeaderRow + 1] || [];
      const nextJoined = nextRow.map(cleanCellText).join(' ').toLowerCase();
      const combineNext = /quantity|usage|\(sku\)|average/.test(nextJoined) && !/\d{3,}/.test(nextJoined);

      for (let c = 0; c < maxCols; c++) {
        const p1 = cleanCellText(grid[bestHeaderRow]?.[c]);
        const p2 = combineNext ? cleanCellText(nextRow[c]) : '';
        let combined = p1;
        if (p2 && p2.toLowerCase() !== p1.toLowerCase()) {
          combined = p1 ? `${p1} ${p2}` : p2;
        }
        headers.push(combined);
      }

      const dataStartRow = combineNext ? bestHeaderRow + 2 : bestHeaderRow + 1;
      const rawRows = grid.slice(dataStartRow).filter(r => r && r.some(cell => cleanCellText(cell) !== ''));
      if (!rawRows.length) return null;

      let nameCol = headers.findIndex(h => /item\s*description|drug\s*\/?\s*non-?drug\s*name|drug\s*name|nama\s*ubat|description/i.test(h));
      if (nameCol === -1) {
        let bestTextCol = -1, bestTextScore = 0;
        for (let c = 0; c < maxCols; c++) {
          let alphaCount = 0;
          rawRows.slice(0, 30).forEach(r => {
            const txt = cleanCellText(r[c]);
            if (txt.length >= 6 && /[a-zA-Z]{4,}/.test(txt)) alphaCount++;
          });
          if (alphaCount > bestTextScore) {
            bestTextScore = alphaCount;
            bestTextCol = c;
          }
        }
        nameCol = bestTextCol;
      }
      if (nameCol === -1) return null;

      const codeCol = headers.findIndex(h => /^item\s*code$|^drug\s*code$|^code$|^kod/i.test(h));
      const skuCol = headers.findIndex(h => /^sku$|^uom$|^unit$/i.test(h));
      const packCol = headers.findIndex(h => /packaging/i.test(h));
      const typeCol = headers.findIndex(h => /^type$|^kategori$/i.test(h));

      const numericCounts = new Array(maxCols).fill(0);
      rawRows.forEach(r => {
        const rowName = cleanCellText(r[nameCol]);
        if (!rowName || /^total|^jumlah|^printed|^page\s*\d/i.test(rowName)) return;
        for (let c = 0; c < maxCols; c++) {
          if (c === nameCol || c === codeCol || c === skuCol || c === packCol) continue;
          if (parseStockNumber(r[c]).valid) numericCounts[c]++;
        }
      });

      const usageColCandidates = [];
      const usedCols = new Set();

      headers.forEach((h, c) => {
        if (!h || c === nameCol) return;
        let priority = 0;
        if (/average\s*usage|avg\s*usage|purata/i.test(h)) priority = 1;
        else if (/monthly\s*usage|kegunaan\s*bulanan/i.test(h)) priority = 2;
        else if (/total\s*usage|jumlah\s*kegunaan/i.test(h)) priority = 3;

        if (priority > 0) {
          let targetCol = c;
          if (numericCounts[c] === 0) {
            if (c + 1 < maxCols && numericCounts[c + 1] > 0) targetCol = c + 1;
            else if (c - 1 >= 0 && numericCounts[c - 1] > 0) targetCol = c - 1;
          }
          if (numericCounts[targetCol] > 0 && !usedCols.has(targetCol)) {
            usedCols.add(targetCol);
            const colLetter = XLSX.utils.encode_col(targetCol);
            usageColCandidates.push({
              colIdx: targetCol,
              label: `${h} [${colLetter}]`,
              priority,
              count: numericCounts[targetCol]
            });
          }
        }
      });

      for (let c = 0; c < maxCols; c++) {
        if (c === nameCol || c === codeCol || c === skuCol || c === packCol || usedCols.has(c)) continue;
        if (numericCounts[c] >= Math.max(2, Math.floor(rawRows.length * 0.15))) {
          const isIndexCol = /^no\.?$|^#$|^bil$/i.test(headers[c] || '');
          if (!isIndexCol) {
            const colLetter = XLSX.utils.encode_col(c);
            const hLabel = headers[c] ? headers[c] : 'Numeric Column';
            usageColCandidates.push({
              colIdx: c,
              label: `${hLabel} [${colLetter}]`,
              priority: 4,
              count: numericCounts[c]
            });
          }
        }
      }

      usageColCandidates.sort((a, b) => a.priority - b.priority || b.count - a.count);
      if (!usageColCandidates.length) return null;

      return {
        rawDataRows: rawRows,
        usageColumns: usageColCandidates,
        colMap: { nameCol, codeCol, skuCol, packCol, typeCol }
      };
    }

    function handleUsageExcelImport(event) {
      const file = event.target.files?.[0];
      event.target.value = '';
      if (!file) return;

      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = XLSX.read(data, { type: 'array' });

          let parsed = null;
          let chosenSheet = '';
          for (const sName of wb.SheetNames) {
            const attempt = parseSheetForUsageImport(wb.Sheets[sName]);
            if (attempt && attempt.usageColumns.length > 0) {
              parsed = attempt;
              chosenSheet = sName;
              break;
            }
          }

          if (!parsed) {
            showToast('Could not detect drug & usage columns in the uploaded file.', 'rose');
            return;
          }

          const roundChecked = document.getElementById('usageRoundCheck')?.checked ?? true;
          usageImportState = {
            sheetName: chosenSheet,
            fileName: file.name,
            rawDataRows: parsed.rawDataRows,
            usageColumns: parsed.usageColumns,
            selectedUsageColIdx: parsed.usageColumns[0].colIdx,
            colMap: parsed.colMap,
            entries: [],
            activeTab: 'all',
            roundValues: roundChecked
          };

          buildUsageImportEntries();
          openUsageImportModal();
        } catch (err) {
          console.error('Usage Excel import error:', err);
          showToast('Failed to read Excel file. Please ensure it is a valid .xlsx/.xls/.csv.', 'rose');
        }
      };
      reader.readAsArrayBuffer(file);
    }

    function formatUsageVal(rawNum, roundFlag) {
      const val = Math.max(0, Number(rawNum) || 0);
      return roundFlag ? Math.round(val) : Number(val.toFixed(2));
    }

    function buildUsageImportEntries() {
      const { rawDataRows, selectedUsageColIdx, colMap, roundValues } = usageImportState;
      const aggregated = new Map();

      rawDataRows.forEach(row => {
        const rawName = cleanCellText(row[colMap.nameCol]);
        if (!rawName) return;
        if (/^(total|grand\s*total|jumlah|page\s*\d|printed\s*by|report|item\s*description|drug\s*name)$/i.test(rawName)) return;
        if (rawName.length < 3 || !/[a-zA-Z]/.test(rawName)) return;

        const parsedUsage = parseStockNumber(row[selectedUsageColIdx]);
        if (!parsedUsage.valid && cleanCellText(row[selectedUsageColIdx]) !== '') return;

        const code = colMap.codeCol >= 0 ? cleanCellText(row[colMap.codeCol]) : '';
        const sku = colMap.skuCol >= 0 ? cleanCellText(row[colMap.skuCol]).toLowerCase() : '';
        const pack = colMap.packCol >= 0 ? cleanCellText(row[colMap.packCol]) : '';
        const rawTypeCell = colMap.typeCol >= 0 ? cleanCellText(row[colMap.typeCol]) : '';
        const mappedType = /^(stor|kaunter|s|pp|dc)$/i.test(rawTypeCell) ? normalizeItemType(rawTypeCell) : 'Stor';

        const aggKey = normalizeDrugKey(rawName) || rawName.toLowerCase();
        if (aggregated.has(aggKey)) {
          const prev = aggregated.get(aggKey);
          prev.rawUsage += Math.max(0, parsedUsage.num);
        } else {
          aggregated.set(aggKey, {
            excelName: rawName,
            excelCode: code,
            excelSku: sku || 'tablet',
            excelPack: pack || '-',
            excelType: mappedType,
            rawUsage: Math.max(0, parsedUsage.num)
          });
        }
      });

      const entries = [];
      const matchedTrackerIds = new Set();
      let seq = 1;

      aggregated.forEach(rec => {
        const computedUsage = formatUsageVal(rec.rawUsage, roundValues);
        const matched = findMatchingTrackerItem(rec.excelName, rec.excelCode);
        if (matched && !matchedTrackerIds.has(matched.id)) {
          matchedTrackerIds.add(matched.id);
          entries.push({
            uid: 'usg_' + (seq++),
            kind: 'matched',
            included: true,
            manuallyEdited: false,
            trackerId: matched.id,
            name: matched.name,
            excelName: rec.excelName,
            code: matched.code || rec.excelCode,
            sku: matched.sku || rec.excelSku,
            packaging: matched.packaging,
            currentUsage: matched.monthlyUsage,
            rawUsage: rec.rawUsage,
            newUsage: computedUsage,
            newType: matched.type
          });
        } else if (!matched) {
          entries.push({
            uid: 'usg_' + (seq++),
            kind: 'new',
            included: false,
            manuallyEdited: false,
            trackerId: null,
            name: rec.excelName,
            excelName: rec.excelName,
            code: rec.excelCode,
            sku: rec.excelSku || 'tablet',
            packaging: rec.excelPack || '-',
            currentUsage: 0,
            rawUsage: rec.rawUsage,
            newUsage: computedUsage,
            newType: rec.excelType || 'Stor'
          });
        }
      });

      usageImportState.entries = entries;
    }

    function openUsageImportModal() {
      const sel = document.getElementById('usageColSelect');
      sel.innerHTML = usageImportState.usageColumns.map(c =>
        `<option value="${c.colIdx}" ${c.colIdx === usageImportState.selectedUsageColIdx ? 'selected' : ''}>${escapeHtml(c.label)}</option>`
      ).join('');

      document.getElementById('usageFileBadge').textContent = `${usageImportState.fileName} • ${usageImportState.sheetName}`;
      document.getElementById('usgSearchInput').value = '';
      setUsageImportTab('all');

      const modal = document.getElementById('usageImportModal');
      modal.classList.remove('hidden');
      modal.classList.add('flex');
    }

    function closeUsageImportModal() {
      const modal = document.getElementById('usageImportModal');
      modal.classList.add('hidden');
      modal.classList.remove('flex');
    }

    function onUsageColChange() {
      usageImportState.selectedUsageColIdx = Number(document.getElementById('usageColSelect').value);
      buildUsageImportEntries();
      renderUsageImportRows();
    }

    function toggleRoundUsageImport(checked) {
      usageImportState.roundValues = Boolean(checked);
      usageImportState.entries.forEach(e => {
        if (!e.manuallyEdited) {
          e.newUsage = formatUsageVal(e.rawUsage, usageImportState.roundValues);
        }
      });
      renderUsageImportRows();
    }

    function setUsageImportTab(tab) {
      usageImportState.activeTab = tab;
      ['all', 'matched', 'changed', 'new'].forEach(t => {
        const btn = document.getElementById('usgTab-' + t);
        if (!btn) return;
        const baseColor = t === 'new' ? 'text-amber-800' : 'text-slate-600';
        const flexCls = t === 'new' ? ' flex items-center gap-1.5' : '';
        if (t === tab) {
          btn.className = `usg-tab px-3 py-1.5 rounded-md bg-white text-slate-900 shadow-sm transition cursor-pointer${flexCls}`;
        } else {
          btn.className = `usg-tab px-3 py-1.5 rounded-md ${baseColor} hover:text-slate-900 transition cursor-pointer${flexCls}`;
        }
      });
      renderUsageImportRows();
    }

    function getFilteredUsageEntries() {
      const q = (document.getElementById('usgSearchInput')?.value || '').trim().toLowerCase();
      const tab = usageImportState.activeTab;
      return usageImportState.entries.filter(e => {
        if (tab === 'matched' && e.kind !== 'matched') return false;
        if (tab === 'changed' && !(e.kind === 'matched' && e.newUsage !== e.currentUsage)) return false;
        if (tab === 'new' && e.kind !== 'new') return false;
        if (q) {
          const hay = `${e.name} ${e.excelName} ${e.code} ${e.sku}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      });
    }

    function updateUsageImportStats() {
      const entries = usageImportState.entries;
      const matched = entries.filter(e => e.kind === 'matched');
      const matchedInc = matched.filter(e => e.included);
      const changed = matched.filter(e => e.newUsage !== e.currentUsage);
      const same = matched.length - changed.length;

      const newItems = entries.filter(e => e.kind === 'new');
      const newInc = newItems.filter(e => e.included);

      document.getElementById('usgStatMatched').textContent = matched.length;
      document.getElementById('usgStatMatchedSelected').textContent = `(${matchedInc.length} to update)`;
      document.getElementById('usgStatChanged').textContent = changed.length;
      document.getElementById('usgStatSame').textContent = `changed • ${same} same`;
      document.getElementById('usgStatNew').textContent = newItems.length;
      document.getElementById('usgStatNewSelected').textContent = `(${newInc.length} included)`;

      document.getElementById('usgCountAll').textContent = entries.length;
      document.getElementById('usgCountMatched').textContent = matched.length;
      document.getElementById('usgCountChanged').textContent = changed.length;
      document.getElementById('usgCountNew').textContent = newItems.length;

      const totalSelected = matchedInc.length + newInc.length;
      document.getElementById('usgFooterSummary').innerHTML =
        `<span class="font-bold text-indigo-700">${matchedInc.length}</span> matched items to update Monthly Usage &bull; ` +
        `<span class="font-bold text-amber-700">${newInc.length}</span> new items to add`;

      document.getElementById('applyUsageImportBtn').disabled = totalSelected === 0;
    }

    function renderUsageImportRows() {
      updateUsageImportStats();
      const visible = getFilteredUsageEntries();
      const tbody = document.getElementById('usageImportTableBody');

      const master = document.getElementById('usgMasterCheck');
      if (master) {
        master.checked = visible.length > 0 && visible.every(e => e.included);
      }

      if (!visible.length) {
        tbody.innerHTML = `
          <tr>
            <td colspan="8" class="py-10 text-center text-slate-400 text-xs">
              No items match this filter tab or search query.
            </td>
          </tr>
        `;
        return;
      }

      tbody.innerHTML = visible.map(e => {
        const diff = Number((e.newUsage - e.currentUsage).toFixed(2));
        let statusPill = '';
        let rowBg = e.included ? 'bg-white' : 'bg-slate-50/70 opacity-75';

        if (e.kind === 'matched') {
          statusPill = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-100 text-indigo-800">Matched</span>`;
        } else {
          statusPill = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-100 text-amber-900 border border-amber-300">+ NEW ITEM</span>`;
          if (e.included) rowBg = 'bg-amber-50/40';
        }

        let diffHtml = '';
        if (e.kind === 'new') {
          diffHtml = e.included
            ? `<span class="font-semibold text-amber-700">Add new</span>`
            : `<span class="text-slate-400">Skip</span>`;
        } else if (!e.included) {
          diffHtml = `<span class="text-slate-400">Keep (${formatNum(e.currentUsage)})</span>`;
        } else if (diff === 0) {
          diffHtml = `<span class="text-slate-400">No change</span>`;
        } else if (diff > 0) {
          diffHtml = `<span class="font-bold text-indigo-600 tabular-nums">+${formatNum(diff)}</span>`;
        } else {
          diffHtml = `<span class="font-bold text-amber-700 tabular-nums">${formatNum(diff)}</span>`;
        }

        const matchedSubNote = (e.kind === 'matched' && e.excelName.toLowerCase() !== e.name.toLowerCase())
          ? `<div class="text-[11px] text-slate-500 mt-0.5">Excel name: <span class="italic">${escapeHtml(e.excelName)}</span></div>`
          : '';

        const rawDecimalHint = (Math.abs(e.rawUsage - e.newUsage) > 0.001)
          ? `<div class="text-[10px] text-slate-400 mt-0.5 tabular-nums">Raw avg: ${formatNum(e.rawUsage)}</div>`
          : '';

        const newItemControls = (e.kind === 'new' && e.included) ? `
          <div class="mt-1.5 flex flex-wrap items-center gap-2">
            <label class="inline-flex items-center gap-1 text-[11px] text-slate-600">
              <span>Type:</span>
              <select onchange="updateUsageNewType('${e.uid}', this.value)" class="px-1.5 py-0.5 border border-amber-300 rounded bg-white text-slate-800 font-semibold">
                <option value="Stor" ${e.newType === 'Stor' ? 'selected' : ''}>Stor</option>
                <option value="Kaunter" ${e.newType === 'Kaunter' ? 'selected' : ''}>Kaunter</option>
              </select>
            </label>
          </div>
        ` : '';

        const minPreview = formatNum(e.newUsage);
        const maxPreview = formatNum(e.newUsage * 3);

        return `
          <tr class="${rowBg} hover:bg-slate-50 transition">
            <td class="py-2.5 px-3.5 align-middle">
              <label class="inline-flex items-center gap-2 cursor-pointer">
                <input type="checkbox" ${e.included ? 'checked' : ''} onchange="toggleUsageImportRow('${e.uid}', this.checked)" class="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer" />
                <span class="text-[11px] font-medium ${e.included ? 'text-indigo-700' : 'text-slate-400'}">${e.included ? 'Update' : 'Skip'}</span>
              </label>
            </td>
            <td class="py-2.5 px-2.5 align-middle">${statusPill}</td>
            <td class="py-2.5 px-3 align-middle">
              <div class="font-semibold text-slate-900">${escapeHtml(e.name)}</div>
              ${e.code ? `<span class="font-mono text-[10px] text-slate-500">${escapeHtml(e.code)}</span>` : ''}
              ${matchedSubNote}
              ${newItemControls}
            </td>
            <td class="py-2.5 px-2.5 text-center align-middle text-slate-600">${escapeHtml(e.sku)}</td>
            <td class="py-2.5 px-3 text-right align-middle tabular-nums text-slate-600">
              ${e.kind === 'new' ? '—' : formatNum(e.currentUsage)}
            </td>
            <td class="py-2.5 px-3 text-right align-middle">
              <input type="number" min="0" step="any" value="${e.newUsage}"
                onchange="updateUsageRowVal('${e.uid}', this.value)"
                class="w-24 text-right px-2 py-1 text-xs font-bold tabular-nums bg-white border border-slate-300 rounded focus:border-indigo-500 focus:outline-none" />
              ${rawDecimalHint}
            </td>
            <td class="py-2.5 px-3 text-right align-middle">${diffHtml}</td>
            <td class="py-2.5 px-3.5 text-right align-middle tabular-nums text-[11px] text-slate-600">
              ${e.included ? `<span class="font-medium text-slate-800">${minPreview}</span> <span class="text-slate-400">/</span> <span class="font-medium text-slate-800">${maxPreview}</span>` : '<span class="text-slate-400">—</span>'}
            </td>
          </tr>
        `;
      }).join('');
    }

    function toggleUsageImportRow(uid, checked) {
      const entry = usageImportState.entries.find(e => e.uid === uid);
      if (entry) {
        entry.included = Boolean(checked);
        renderUsageImportRows();
      }
    }

    function toggleVisibleUsageRows(checked) {
      const visible = getFilteredUsageEntries();
      visible.forEach(e => { e.included = Boolean(checked); });
      renderUsageImportRows();
    }

    function bulkToggleUsageImport(kind, include) {
      usageImportState.entries.forEach(e => {
        if (e.kind === kind) e.included = Boolean(include);
      });
      renderUsageImportRows();
    }

    function selectOnlyChangedUsage() {
      usageImportState.entries.forEach(e => {
        if (e.kind === 'matched') {
          e.included = (e.newUsage !== e.currentUsage);
        }
      });
      renderUsageImportRows();
    }

    function updateUsageRowVal(uid, val) {
      const entry = usageImportState.entries.find(e => e.uid === uid);
      if (!entry) return;
      entry.newUsage = Math.max(0, Number(val) || 0);
      entry.manuallyEdited = true;
      entry.included = true;
      renderUsageImportRows();
    }

    function updateUsageNewType(uid, val) {
      const entry = usageImportState.entries.find(e => e.uid === uid);
      if (entry) entry.newType = normalizeItemType(val);
    }

    function applyUsageImportSelection() {
      let updatedCount = 0;
      let addedNewCount = 0;

      usageImportState.entries.forEach(e => {
        if (!e.included) return;

        if (e.kind === 'matched') {
          const item = items.find(i => i.id === e.trackerId);
          if (item) {
            item.monthlyUsage = Math.max(0, Number(e.newUsage) || 0);
            updatedCount++;
          }
        } else if (e.kind === 'new') {
          items.push({
            id: 'item_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6),
            code: e.code || '',
            name: e.name,
            type: normalizeItemType(e.newType),
            sku: (e.sku || 'tablet').toLowerCase(),
            packaging: e.packaging || '-',
            monthlyUsage: Math.max(0, Number(e.newUsage) || 0),
            backOrder: 0,
            stockBalance: 0,
            toOrder: 0,
            note: ''
          });
          addedNewCount++;
        }
      });

      saveData();
      closeUsageImportModal();
      renderAll();
      showToast(`Monthly usage updated for ${updatedCount} items${addedNewCount > 0 ? ` (+${addedNewCount} new added)` : ''}.`, 'teal');
    }

    function exportToExcel(orderOnly = false) {
      const enriched = items.map(item => ({
        ...item,
        metrics: computeMetrics(item)
      }));

      let exportList = enriched;
      if (orderOnly) {
        exportList = enriched.filter(i => {
          if ((Number(i.toOrder) || 0) <= 0) return false;
          if (poTypeFilter !== 'ALL' && i.type !== poTypeFilter) return false;
          return true;
        });
        if (!exportList.length) {
          showToast('No items with To Order > 0 to export.', 'amber');
          return;
        }
      }

      const rows = exportList.map((item, idx) => {
        const m = item.metrics;
        return {
          'No': idx + 1,
          'Item Code': item.code || '',
          'Item Description': item.name,
          'Type': item.type,
          'SKU': item.sku,
          'Packaging Description': item.packaging,
          'MONTHLY USAGE': item.monthlyUsage,
          'MIN': m.min,
          'BUFFER': m.buffer,
          'MAX': m.max,
          'Back order': item.backOrder || 0,
          'stock balance': m.isTB && item.stockBalance === 0 ? 'TB' : item.stockBalance,
          'Tempoh bertahan': m.currentMonths >= 99 ? '' : Number(m.currentMonths.toFixed(2)),
          'Suggested Top Up': m.suggestedTopUp,
          'To order': item.toOrder || 0,
          'TEMPOH Bertahan (Proj)': m.projectedMonths >= 99 ? '' : Number(m.projectedMonths.toFixed(2))
        };
      });

      const ws = XLSX.utils.json_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, orderOnly ? 'PO_Reorder_List' : 'APPL_MinMax');
      const dateStr = new Date().toISOString().slice(0, 10);
      const filename = orderOnly ? `APPL_Reorder_PO_${dateStr}.xlsx` : `APPL_MinMax_Inventory_${dateStr}.xlsx`;
      XLSX.writeFile(wb, filename);
      showToast(`Exported ${rows.length} rows to ${filename}`, 'teal');
    }

    function getFilteredPoItems() {
      return items
        .map(item => ({ ...item, metrics: computeMetrics(item) }))
        .filter(item => {
          if ((Number(item.toOrder) || 0) <= 0) return false;
          if (poTypeFilter !== 'ALL' && item.type !== poTypeFilter) return false;
          return true;
        });
    }

    function downloadPoPdf() {
      const poItems = getFilteredPoItems();
      if (!poItems.length) {
        showToast('No items with Amount to Purchase (To Order > 0) for this filter.', 'amber');
        return;
      }

      const jsPDFConstructor = window.jspdf && window.jspdf.jsPDF;
      if (!jsPDFConstructor) {
        window.print();
        return;
      }

      try {
        const doc = new jsPDFConstructor({ orientation: 'portrait', unit: 'pt', format: 'a4' });
        const pageWidth = doc.internal.pageSize.getWidth();
        const dateStr = new Date().toISOString().slice(0, 10);
        const generatedAt = new Date().toLocaleString('en-MY', {
          year: 'numeric', month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit'
        });
        const filterLabel = poTypeFilter === 'ALL' ? 'All Types (Stor & Kaunter)' : poTypeFilter;

        doc.setFillColor(13, 148, 136);
        doc.rect(0, 0, pageWidth, 64, 'F');

        doc.setTextColor(255, 255, 255);
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(15);
        doc.text('APPL Purchase Order / Reorder List', 40, 28);

        doc.setFont('helvetica', 'normal');
        doc.setFontSize(9.5);
        doc.text(`Filter: ${filterLabel}   |   Total Items: ${poItems.length}   |   Generated: ${generatedAt}`, 40, 46);

        const tableBody = poItems.map((item, idx) => {
          const itemLabel = item.code ? `${item.name} (${item.code})` : item.name;
          return [
            String(idx + 1),
            itemLabel,
            `${formatNum(item.stockBalance)} ${item.sku}`,
            `${formatNum(item.metrics.min)} ${item.sku}`,
            `${formatNum(item.metrics.max)} ${item.sku}`,
            `${formatNum(item.toOrder)} ${item.sku}`
          ];
        });

        if (typeof doc.autoTable === 'function') {
          doc.autoTable({
            startY: 80,
            head: [['#', 'Item Name', 'Current Stock', 'Min', 'Max', 'Amount to Purchase']],
            body: tableBody,
            theme: 'grid',
            styles: {
              font: 'helvetica',
              fontSize: 9,
              cellPadding: 7,
              textColor: [30, 41, 59],
              lineColor: [203, 213, 225],
              lineWidth: 0.6
            },
            headStyles: {
              fillColor: [241, 245, 249],
              textColor: [15, 23, 42],
              fontStyle: 'bold'
            },
            alternateRowStyles: {
              fillColor: [248, 250, 252]
            },
            columnStyles: {
              0: { halign: 'center', cellWidth: 26 },
              1: { halign: 'left' },
              2: { halign: 'right', cellWidth: 74 },
              3: { halign: 'right', cellWidth: 70 },
              4: { halign: 'right', cellWidth: 70 },
              5: { halign: 'right', cellWidth: 102, fontStyle: 'bold', textColor: [15, 118, 110] }
            },
            margin: { left: 40, right: 40, bottom: 36 },
            didDrawPage: (data) => {
              const pageCount = doc.internal.getNumberOfPages();
              doc.setFont('helvetica', 'normal');
              doc.setFontSize(8);
              doc.setTextColor(100, 116, 139);
              doc.text(
                `APPL Min-Max Inventory Tracker • Page ${data.pageNumber} of ${pageCount}`,
                pageWidth / 2,
                doc.internal.pageSize.getHeight() - 18,
                { align: 'center' }
              );
            }
          });
        } else {
          let y = 90;
          doc.setTextColor(15, 23, 42);
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(9.5);
          doc.text('#', 40, y);
          doc.text('Item Name', 66, y);
          doc.text('Curr. Stock', 325, y, { align: 'right' });
          doc.text('Min', 380, y, { align: 'right' });
          doc.text('Max', 435, y, { align: 'right' });
          doc.text('Amount to Purchase', pageWidth - 40, y, { align: 'right' });
          y += 14;
          doc.setFont('helvetica', 'normal');
          poItems.forEach((item, idx) => {
            if (y > doc.internal.pageSize.getHeight() - 40) {
              doc.addPage();
              y = 48;
            }
            doc.text(String(idx + 1), 40, y);
            doc.text(doc.splitTextToSize(item.name, 200)[0], 66, y);
            doc.text(`${formatNum(item.stockBalance)}`, 325, y, { align: 'right' });
            doc.text(`${formatNum(item.metrics.min)}`, 380, y, { align: 'right' });
            doc.text(`${formatNum(item.metrics.max)}`, 435, y, { align: 'right' });
            doc.text(`${formatNum(item.toOrder)} ${item.sku}`, pageWidth - 40, y, { align: 'right' });
            y += 18;
          });
        }

        const filename = `APPL_PO_List_${dateStr}.pdf`;
        doc.save(filename);
        showToast(`Downloaded ${filename} (${poItems.length} items).`, 'teal');
      } catch (err) {
        console.error('PDF generation failed:', err);
        showToast('PDF generator unavailable, opening print dialog instead.', 'amber');
        window.print();
      }
    }

    let toastTimer = null;
    function showToast(msg, color = 'teal') {
      const toast = document.getElementById('toast');
      const dot = document.getElementById('toastDot');
      const text = document.getElementById('toastMsg');
      text.textContent = msg;

      const dotColors = {
        teal: 'bg-teal-400',
        amber: 'bg-amber-400',
        rose: 'bg-rose-400'
      };
      dot.className = `w-2.5 h-2.5 rounded-full ${dotColors[color] || 'bg-teal-400'}`;

      toast.classList.remove('translate-y-20', 'opacity-0');
      toast.classList.add('translate-y-0', 'opacity-100');

      if (toastTimer) clearTimeout(toastTimer);
      toastTimer = setTimeout(() => {
        toast.classList.add('translate-y-20', 'opacity-0');
        toast.classList.remove('translate-y-0', 'opacity-100');
      }, 3200);
    }

    Object.assign(window, {
      openItemModal,
      closeItemModal,
      saveItemForm,
      manualSaveNow,
      openStockUpdateModal,
      closeStockUpdateModal,
      setStockAdjustMode,
      onStockUpdateItemChange,
      updateStockModalPreview,
      saveStockUpdate,
      openGithubModal,
      closeGithubModal,
      testGithubFromModal,
      connectGithubFromModal,
      disconnectGithub,
      pushStateToGithub,
      reloadStateFromGithub,
      handleExcelImport,
      openExcelImportModal,
      closeExcelImportModal,
      onExcelStockColumnChange,
      setImportTab,
      toggleImportRow,
      toggleVisibleImportRows,
      bulkToggleImport,
      toggleMarkMissingTB,
      selectOnlyChangedMatched,
      updateImportRowStock,
      updateImportNewMeta,
      renderExcelImportRows,
      applyExcelImportSelection,
      handleUsageExcelImport,
      openUsageImportModal,
      closeUsageImportModal,
      onUsageColChange,
      toggleRoundUsageImport,
      setUsageImportTab,
      toggleUsageImportRow,
      toggleVisibleUsageRows,
      bulkToggleUsageImport,
      selectOnlyChangedUsage,
      updateUsageRowVal,
      updateUsageNewType,
      renderUsageImportRows,
      applyUsageImportSelection,
      exportToExcel,
      downloadPoPdf,
      confirmAutoFill,
      confirmClearOrders,
      confirmDeleteItem,
      closeConfirmModal,
      applyKpiFilter,
      switchView,
      updateTargets,
      setTypeFilter,
      setPoTypeFilter,
      sortBy,
      updateInlineField,
      copySuggestedToOrder,
      renderAll
    });

    loadData();
    renderAll();

    const savedGh = readSavedGithubSettings();
    if (savedGh?.owner && savedGh?.repo && savedGh?.token) {
      const autoPull = !hasUnsavedGithubChanges && (savedGh.autoPull !== false);
      initGithubConnection(savedGh, { userInitiated: false, pullRemote: autoPull }).catch(err => {
        console.warn('Auto-connect to saved GitHub config failed:', err);
        updateGithubStatusUI('offline', `GitHub connection issue (${err.message}). Working from local storage.`);
      });
    } else {
      updateGithubStatusUI('local', 'Using local browser storage. Click to connect a GitHub repository.');
    }

    window.addEventListener('beforeunload', () => {
      try {
        saveData({ skipGithub: true });
      } catch (_) {}
    });
  </script>
</body>
</html>
