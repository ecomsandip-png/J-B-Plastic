// =========================================================================
// J B PLASTIC — STOCKFLOW PRO (ALL-IN-ONE CLOUDFLARE WORKER v3)
// Upgraded: Admin SKU Delete (Single & Bulk) + Multi-SKU Customer Sales Grid
// =========================================================================

const HTML_PAGE = "<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n  <meta charset=\"UTF-8\" />\n  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\" />\n  <title>J B Plastic \u2014 Live Stock &amp; Customer Sales</title>\n  <script src=\"https://cdn.tailwindcss.com\"></script>\n  <link rel=\"stylesheet\" href=\"https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.2/css/all.min.css\" />\n  <script src=\"https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js\"></script>\n  <script>\n// Pre-loaded 53 SKUs from your sheet\nwindow.STOCKFLOW_PRESET_SKUS = [\n  {\n    \"srNo\": \"1A\",\n    \"itemName\": \"1/2\\\" ISI MINI FULL CIRCLE SPRINKLER (BANAS)\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"1B\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB RED PP\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"1C\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB RED PP+\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"2\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB RED PP OLD BOX\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"3\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB BLUE PP\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"4\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB BLUE PP OLD BOX\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"5\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB BLACK PP\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"6\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB PP WITH BOX\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"7\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB RED SS\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"8\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB RED SS+\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"9\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB RED SS OLD BOX\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"10\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB BLUE SS OLD BOX\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"11\",\n    \"itemName\": \"1/2\\\" ISI MINI FULL CIRCLE SPRINKLER (OSWAL)\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"12\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB BLACK PP (PARAM)\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"13\",\n    \"itemName\": \"1/2 MINI SPRINKLER JB SS WITH BOX\",\n    \"category\": \"Mini Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 50,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"14\",\n    \"itemName\": \"3/4\\\" ISI PLASTIC IMPACT SPRINKLER (JABEE) - JB09\",\n    \"category\": \"Impact Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 40,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"15\",\n    \"itemName\": \"3/4\\\" ISI PLASTIC IMPACT SPRINKLER (BANAS) - BN09\",\n    \"category\": \"Impact Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 40,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"16\",\n    \"itemName\": \"3/4\\\" ISI PLASTIC IMPACT SPRINKLER (JABEE) BRASS - JBR09\",\n    \"category\": \"Impact Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 40,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"17\",\n    \"itemName\": \"PVC TUBE SET - NETAFIM TYPE JB 1.2mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"18\",\n    \"itemName\": \"PVC TUBE SET - NETAFIM TYPE 1.5mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"19\",\n    \"itemName\": \"PVC TUBE SET - JAIN TYPE JB 1.2mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"20\",\n    \"itemName\": \"PVC TUBE SET - JAIN TYPE JB 1.5mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"21\",\n    \"itemName\": \"PVC TUBE SET - NEW PL 1.2mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"22\",\n    \"itemName\": \"PVC TUBE SET - NEW JB 1.2mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"23\",\n    \"itemName\": \"PVC TUBE SET - NEW PL 1.5mtr\",\n    \"category\": \"PVC Tube Set\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"24\",\n    \"itemName\": \"MICRO SPRINKLER (JABEE) WITH TUBE SET ONLY\",\n    \"category\": \"Micro Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"25\",\n    \"itemName\": \"MICRO SPRINKLER\",\n    \"category\": \"Micro Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"26\",\n    \"itemName\": \"MICRO SPRINKLER (JABEE) WITH TUBE SET & STAND\",\n    \"category\": \"Micro Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"27\",\n    \"itemName\": \"MICRO STAND\",\n    \"category\": \"Micro Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"28\",\n    \"itemName\": \"BUTTERFLY SPRINKLER - 1/2\\\"\",\n    \"category\": \"Butterfly Sprinkler\",\n    \"opening\": 0,\n    \"minAlert\": 30,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"29\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 1\\\" (THREADED ONLY)\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"30\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 1.25\\\" PL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"31\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 1.25\\\" TH\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"32\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 1.5\\\" PL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"33\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 1.5\\\" TH\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"34\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2\\\" PL BL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"35\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2\\\" TH BL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"36\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2\\\" PL GREEN\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"37\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2\\\" TH GREEN\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 25,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"38\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2.5\\\" PL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"39\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2.5\\\" TH\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"40\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2.5\\\" GREEN PL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"41\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 2.5\\\" GREEN TH\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"42\",\n    \"itemName\": \"PP SINGLE PIECE BALL VALVE - 3\\\" PL\",\n    \"category\": \"PP Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"43\",\n    \"itemName\": \"3/4\\\" SINGLE UNION TYPE BALL VALVE FEMALE\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"44\",\n    \"itemName\": \"3/4\\\" SINGLE UNION TYPE BALL VALVE M/F\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"45\",\n    \"itemName\": \"3/4X1 SINGLE UNION TYPE BALL VALVE F/F\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"46\",\n    \"itemName\": \"1\\\" SINGLE UNION TYPE BALL VALVE FEMALE (GOTHI)\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"47\",\n    \"itemName\": \"1\\\" SINGLE UNION TYPE BALL VALVE FEMALE GRAY (JABEE)\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"48\",\n    \"itemName\": \"1\\\" SINGLE UNION TYPE BALL VALVE FEMALE BLACK (JABEE)\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"49\",\n    \"itemName\": \"1\\\" SINGLE UNION TYPE BALL VALVE M/F (JABEE)\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"50\",\n    \"itemName\": \"1\\\" TRUE UNION TYPE BALL VALVE FEMALE (BANAS)\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  },\n  {\n    \"srNo\": \"51\",\n    \"itemName\": \"1\\\" SINGLE UNION TYPE BALL VALVE (2 IN 1)\",\n    \"category\": \"Union Ball Valve\",\n    \"opening\": 0,\n    \"minAlert\": 20,\n    \"rate\": 0\n  }\n];\n\n</script>\n  <style>\n    body { font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; }\n    .tab-active { background-color: #2563eb; color: #ffffff; }\n    .tab-inactive { background-color: #e2e8f0; color: #334155; }\n    .tab-inactive:hover { background-color: #cbd5e1; }\n    .display-mode-bg { background: #0f172a; color: #f8fafc; }\n    @media print {\n      .no-print { display: none !important; }\n      #printSlipArea { display: block !important; }\n    }\n  </style>\n</head>\n<body class=\"bg-slate-100 text-slate-800 min-h-screen\">\n\n<div id=\"toastBox\" class=\"fixed top-4 right-4 z-50 flex flex-col gap-2 max-w-sm no-print\"></div>\n\n<!-- ==================== LOGIN / SIGNUP SCREEN ==================== -->\n<div id=\"authScreen\" class=\"min-h-screen flex items-center justify-center p-4 no-print\">\n  <div class=\"bg-white rounded-2xl shadow-xl border border-slate-200 w-full max-w-md overflow-hidden\">\n    <div class=\"bg-slate-900 text-white p-6\">\n      <div class=\"flex items-center justify-between gap-2\">\n        <div>\n          <h1 class=\"text-2xl font-bold tracking-tight\"><i class=\"fa-solid fa-boxes-stacked text-orange-400 mr-2\"></i>StockFlow Pro</h1>\n          <p class=\"text-xs text-slate-300 mt-1\">J B Plastic \u2022 Multi-User Live Stock &amp; Sales</p>\n        </div>\n        <span id=\"serverStatusBadge\" class=\"text-[11px] font-semibold px-2.5 py-1 rounded-full bg-slate-700 text-slate-200\">Checking...</span>\n      </div>\n    </div>\n\n    <div class=\"p-6\">\n      <div id=\"bindingAlertBox\" class=\"hidden mb-4 p-3.5 rounded-xl bg-amber-50 border border-amber-300 text-xs text-amber-900 space-y-1.5\">\n        <div class=\"font-bold text-sm\"><i class=\"fa-solid fa-triangle-exclamation mr-1\"></i>Cloudflare D1 Database Connect Karein</div>\n        <p id=\"bindingAlertText\"></p>\n      </div>\n\n      <div class=\"grid grid-cols-2 gap-2 mb-4 bg-slate-100 p-1 rounded-xl\">\n        <button id=\"btnShowLogin\" onclick=\"toggleAuthMode('login')\" class=\"py-2 rounded-lg text-sm font-semibold bg-white shadow text-blue-600\">Sign In</button>\n        <button id=\"btnShowSignup\" onclick=\"toggleAuthMode('signup')\" class=\"py-2 rounded-lg text-sm font-semibold text-slate-600\">Create Account</button>\n      </div>\n\n      <form id=\"authForm\" onsubmit=\"handleAuthSubmit(event)\" class=\"space-y-3.5\">\n        <div id=\"signupNameGroup\" class=\"hidden\">\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Full Name (Staff / Admin Naam)</label>\n          <input type=\"text\" id=\"authName\" placeholder=\"e.g. Sandip Rajput\" class=\"w-full px-3.5 py-2.5 border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-blue-500 outline-none\" />\n        </div>\n        <div>\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Email ID / Login ID</label>\n          <input type=\"email\" id=\"authEmail\" required placeholder=\"e.g. admin@company.com\" class=\"w-full px-3.5 py-2.5 border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-blue-500 outline-none\" />\n        </div>\n        <div>\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Password</label>\n          <input type=\"password\" id=\"authPassword\" required minlength=\"6\" placeholder=\"Min 6 characters\" class=\"w-full px-3.5 py-2.5 border border-slate-300 rounded-lg text-sm focus:ring-2 focus:ring-blue-500 outline-none\" />\n        </div>\n        <button type=\"submit\" id=\"authSubmitBtn\" class=\"w-full py-2.5 bg-blue-600 hover:bg-blue-700 text-white font-semibold rounded-lg shadow transition\">\n          <i class=\"fa-solid fa-right-to-bracket mr-1.5\"></i>Login Karein\n        </button>\n      </form>\n\n      <div id=\"firstAdminHint\" class=\"hidden mt-4 p-3 rounded-xl bg-emerald-50 border border-emerald-200 text-xs text-emerald-900\">\n        <b>First Time Setup:</b> Upar <b>Create Account</b> par click karke pehla account banayein \u2014 pehla user automatically <b>Admin</b> banega.\n      </div>\n      <div id=\"signupLockNotice\" class=\"hidden mt-4 text-center text-xs text-rose-600 font-semibold\">\n        <i class=\"fa-solid fa-lock mr-1\"></i>Public Sign-Up Admin ne lock kar rakha hai.\n      </div>\n    </div>\n  </div>\n</div>\n\n<!-- ==================== MAIN APP ==================== -->\n<div id=\"mainApp\" class=\"hidden min-h-screen flex flex-col no-print\">\n  <header class=\"bg-slate-900 text-white shadow-md sticky top-0 z-30\">\n    <div class=\"max-w-7xl mx-auto px-4 py-3 flex flex-wrap items-center justify-between gap-3\">\n      <div class=\"flex items-center gap-3\">\n        <div class=\"w-9 h-9 rounded-lg bg-orange-500 flex items-center justify-center font-bold text-lg\">\n          <i class=\"fa-solid fa-boxes-stacked\"></i>\n        </div>\n        <div>\n          <h1 class=\"text-base sm:text-lg font-bold leading-tight\">StockFlow Pro</h1>\n          <div class=\"flex items-center gap-2 text-[11px] text-slate-300\">\n            <span class=\"inline-flex items-center gap-1\"><span class=\"w-2 h-2 rounded-full bg-emerald-400\"></span>Cloudflare D1 Live</span>\n            <span>\u2022</span>\n            <span id=\"headerUserInfo\">User</span>\n          </div>\n        </div>\n      </div>\n\n      <div class=\"flex flex-wrap items-center gap-2\">\n        <button onclick=\"syncData(true)\" class=\"px-3 py-1.5 bg-slate-700 hover:bg-slate-600 text-white rounded-lg text-xs font-semibold\">\n          <i class=\"fa-solid fa-rotate mr-1\"></i>Sync\n        </button>\n        <button onclick=\"toggleDisplayMode(true)\" class=\"px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-xs font-semibold\">\n          <i class=\"fa-solid fa-tv mr-1\"></i>Live Display\n        </button>\n        <button onclick=\"exportMasterExcel()\" class=\"px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-semibold\">\n          <i class=\"fa-solid fa-file-excel mr-1\"></i>Master Excel\n        </button>\n        <button onclick=\"handleLogout()\" class=\"px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white rounded-lg text-xs font-semibold\">\n          <i class=\"fa-solid fa-power-off mr-1\"></i>Logout\n        </button>\n      </div>\n    </div>\n  </header>\n\n  <main class=\"max-w-7xl w-full mx-auto px-4 py-5 flex-1\">\n    <!-- KPIs -->\n    <div class=\"grid grid-cols-2 lg:grid-cols-4 gap-3 mb-5\">\n      <div class=\"bg-white rounded-xl p-4 shadow-sm border border-slate-200 border-l-4 border-l-blue-600\">\n        <div class=\"text-xs font-semibold text-slate-500 uppercase\">Total SKUs</div>\n        <div id=\"kpiSkus\" class=\"text-2xl font-bold text-slate-900 mt-1\">0</div>\n      </div>\n      <div class=\"bg-white rounded-xl p-4 shadow-sm border border-slate-200 border-l-4 border-l-emerald-600\">\n        <div class=\"text-xs font-semibold text-slate-500 uppercase\">Available Stock (Pcs)</div>\n        <div id=\"kpiStock\" class=\"text-2xl font-bold text-emerald-700 mt-1\">0</div>\n      </div>\n      <div class=\"bg-white rounded-xl p-4 shadow-sm border border-slate-200 border-l-4 border-l-rose-600\">\n        <div class=\"text-xs font-semibold text-slate-500 uppercase\">Low / Out of Stock</div>\n        <div id=\"kpiLow\" class=\"text-2xl font-bold text-rose-600 mt-1\">0</div>\n      </div>\n      <div class=\"bg-white rounded-xl p-4 shadow-sm border border-slate-200 border-l-4 border-l-purple-600\">\n        <div class=\"text-xs font-semibold text-slate-500 uppercase\">Total Customer Sales</div>\n        <div id=\"kpiSales\" class=\"text-2xl font-bold text-purple-700 mt-1\">0</div>\n      </div>\n    </div>\n\n    <!-- Navigation Tabs -->\n    <div class=\"flex flex-wrap gap-2 mb-5\">\n      <button onclick=\"switchTab('tabStock', this)\" class=\"nav-tab tab-active px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold transition\">\n        <i class=\"fa-solid fa-layer-group mr-1.5\"></i>1. Live Stock (+/-)\n      </button>\n      <button onclick=\"switchTab('tabAddSku', this)\" class=\"nav-tab tab-inactive px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold transition write-only\">\n        <i class=\"fa-solid fa-plus-circle mr-1.5\"></i>2. Add SKU (Single &amp; Bulk)\n      </button>\n      <button onclick=\"switchTab('tabSale', this)\" class=\"nav-tab tab-inactive px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold transition write-only\">\n        <i class=\"fa-solid fa-cart-shopping mr-1.5\"></i>3. Customer Sale Entry\n      </button>\n      <button onclick=\"switchTab('tabReports', this)\" class=\"nav-tab tab-inactive px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold transition\">\n        <i class=\"fa-solid fa-chart-column mr-1.5\"></i>4. Customers, Reports &amp; Backup\n      </button>\n      <button id=\"btnAdminTab\" onclick=\"switchTab('tabAdmin', this)\" class=\"nav-tab tab-inactive px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold transition hidden\">\n        <i class=\"fa-solid fa-user-shield mr-1.5\"></i>5. Staff IDs &amp; Security\n      </button>\n    </div>\n\n    <!-- TAB 1: LIVE STOCK -->\n    <section id=\"tabStock\" class=\"tab-panel space-y-5\">\n      <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-4 sm:p-5 write-only\">\n        <div class=\"flex flex-wrap items-center justify-between gap-2 mb-3\">\n          <h2 class=\"text-base font-bold text-slate-800\"><i class=\"fa-solid fa-arrows-up-down text-blue-600 mr-1.5\"></i>Quick Stock Plus (+) / Minus (-)</h2>\n          <button onclick=\"loadPreset53Skus()\" class=\"px-3 py-1.5 bg-amber-500 hover:bg-amber-600 text-white rounded-lg text-xs font-semibold shadow-sm\">\n            <i class=\"fa-solid fa-download mr-1\"></i>Load All 53 Screenshot SKUs\n          </button>\n        </div>\n        <div class=\"grid grid-cols-1 md:grid-cols-12 gap-3\">\n          <div class=\"md:col-span-4\">\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Code ya SKU Dalein (Direct Code se SKU aa jayega)</label>\n            <input list=\"skuDatalist\" id=\"pmSkuInput\" oninput=\"onQuickSkuInput()\" onchange=\"onQuickSkuBlur()\" placeholder=\"e.g. JB09, 1A, 29 ya SKU name...\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-medium\" autocomplete=\"off\" />\n            <div id=\"pmSkuPreview\" class=\"text-[11px] mt-1 min-h-[16px]\"></div>\n            <datalist id=\"skuDatalist\"></datalist>\n          </div>\n          <div class=\"md:col-span-3\">\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Action</label>\n            <select id=\"pmAction\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-semibold\">\n              <option value=\"PLUS\">\u2795 PLUS (Stock In / Maal Aaya)</option>\n              <option value=\"MINUS\">\u2796 MINUS (Stock Out / Damage)</option>\n            </select>\n          </div>\n          <div class=\"md:col-span-2\">\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Quantity</label>\n            <input type=\"number\" id=\"pmQty\" min=\"1\" placeholder=\"Qty\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n          </div>\n          <div class=\"md:col-span-3\">\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Remark / Challan No.</label>\n            <input type=\"text\" id=\"pmRemark\" placeholder=\"Optional note...\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n          </div>\n        </div>\n        <div class=\"mt-3 flex justify-end\">\n          <button onclick=\"submitQuickStock()\" class=\"px-5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-sm font-semibold shadow\">\n            <i class=\"fa-solid fa-check mr-1.5\"></i>Update Stock\n          </button>\n        </div>\n      </div>\n\n      <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-4 sm:p-5\">\n        <div class=\"flex flex-wrap items-center justify-between gap-3 mb-4\">\n          <h2 class=\"text-base font-bold text-slate-800\"><i class=\"fa-solid fa-warehouse text-emerald-600 mr-1.5\"></i>Live Remaining Stock Sheet</h2>\n          <div class=\"flex flex-wrap items-center gap-2\">\n            <input type=\"text\" id=\"stockSearch\" oninput=\"renderStockTable()\" placeholder=\"Search Code / SKU...\" class=\"px-3 py-1.5 border border-slate-300 rounded-lg text-sm w-48 sm:w-60\" />\n            <select id=\"stockCatFilter\" onchange=\"renderStockTable()\" class=\"px-3 py-1.5 border border-slate-300 rounded-lg text-sm\">\n              <option value=\"\">All Categories</option>\n            </select>\n            <button id=\"btnBulkDeleteSku\" onclick=\"bulkDeleteSelectedSkus()\" class=\"hidden px-3 py-1.5 bg-rose-600 hover:bg-rose-700 text-white rounded-lg text-xs font-semibold shadow-sm\">\n              <i class=\"fa-solid fa-trash mr-1\"></i>Delete Selected (<span id=\"selSkuCount\">0</span>)\n            </button>\n            <button onclick=\"exportStockOnlyExcel()\" class=\"px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-semibold\">\n              <i class=\"fa-solid fa-file-excel mr-1\"></i>Download Stock Excel\n            </button>\n          </div>\n        </div>\n\n        <div class=\"overflow-x-auto max-h-[540px] border border-slate-200 rounded-xl\">\n          <table class=\"w-full text-left border-collapse text-xs sm:text-sm\">\n            <thead class=\"bg-slate-800 text-white sticky top-0 z-10\">\n              <tr>\n                <th class=\"px-2 py-2.5 text-center admin-only w-9\"><input type=\"checkbox\" id=\"chkAllSkus\" onchange=\"toggleSelectAllSkus(this.checked)\" class=\"w-4 h-4 accent-rose-500 cursor-pointer\" title=\"Select All\" /></th>\n                <th class=\"px-3 py-2.5\">CODE</th>\n                <th class=\"px-3 py-2.5\">ITEM NAME / SKU</th>\n                <th class=\"px-3 py-2.5\">Category</th>\n                <th class=\"px-3 py-2.5 text-center\">Opening</th>\n                <th class=\"px-3 py-2.5 text-center\">Total (+)</th>\n                <th class=\"px-3 py-2.5 text-center\">Total (-)</th>\n                <th class=\"px-3 py-2.5 text-center\">Bacha Stock</th>\n                <th class=\"px-3 py-2.5 text-center\">Status</th>\n                <th class=\"px-3 py-2.5 text-center write-only\">Actions (+/- / Edit / Del)</th>\n              </tr>\n            </thead>\n            <tbody id=\"stockTableBody\" class=\"divide-y divide-slate-200\"></tbody>\n          </table>\n        </div>\n      </div>\n    </section>\n\n    <!-- TAB 2: ADD SKU -->\n    <section id=\"tabAddSku\" class=\"tab-panel hidden\">\n      <div class=\"grid grid-cols-1 lg:grid-cols-2 gap-5\">\n        <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n          <h2 class=\"text-base font-bold text-slate-800 mb-4\"><i class=\"fa-solid fa-box-open text-blue-600 mr-1.5\"></i>Single SKU Add Karein</h2>\n          <form onsubmit=\"submitSingleSku(event)\" class=\"space-y-3\">\n            <div class=\"grid grid-cols-2 gap-3\">\n              <div>\n                <label class=\"block text-xs font-semibold text-slate-600 mb-1\">CODE (Number / Alphabet, Blank = Auto)</label>\n                <input type=\"text\" id=\"sSrNo\" placeholder=\"e.g. JB09, SP01, 1A\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n              </div>\n              <div>\n                <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Category</label>\n                <input type=\"text\" id=\"sCategory\" placeholder=\"e.g. PP Ball Valve\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n              </div>\n            </div>\n            <div>\n              <label class=\"block text-xs font-semibold text-slate-600 mb-1\">ITEM NAME / SKU *</label>\n              <input type=\"text\" id=\"sName\" required placeholder='e.g. 1/2\" ISI MINI SPRINKLER' class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n            </div>\n            <div class=\"grid grid-cols-3 gap-3\">\n              <div>\n                <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Opening Stock</label>\n                <input type=\"number\" id=\"sOpening\" value=\"0\" min=\"0\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n              </div>\n              <div>\n                <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Low Alert Limit</label>\n                <input type=\"number\" id=\"sMinAlert\" value=\"20\" min=\"0\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n              </div>\n              <div>\n                <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Default Rate (\u20b9)</label>\n                <input type=\"number\" id=\"sRate\" value=\"0\" min=\"0\" step=\"0.01\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n              </div>\n            </div>\n            <button type=\"submit\" class=\"w-full py-2.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg font-semibold text-sm shadow\">\n              <i class=\"fa-solid fa-plus mr-1.5\"></i>Save Single SKU\n            </button>\n          </form>\n        </div>\n\n        <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n          <div class=\"flex items-center justify-between mb-2\">\n            <h2 class=\"text-base font-bold text-slate-800\"><i class=\"fa-solid fa-file-import text-emerald-600 mr-1.5\"></i>Bulk SKU Upload (Excel / CSV / Paste)</h2>\n            <button onclick=\"downloadBulkTemplateExcel()\" class=\"text-xs text-blue-600 hover:underline font-semibold\">\n              <i class=\"fa-solid fa-download mr-1\"></i>Sample Excel\n            </button>\n          </div>\n          <p class=\"text-xs text-slate-500 mb-3\">Excel (.xlsx / .csv) file select karein YA Excel se copy-paste karein. Columns: <b>CODE, ITEM NAME, CATEGORY, OPENING STOCK, MIN ALERT, RATE</b></p>\n          <div class=\"mb-3\">\n            <input type=\"file\" id=\"bulkFileInput\" accept=\".xlsx,.xls,.csv,.txt\" onchange=\"handleBulkFile(event)\" class=\"block w-full text-xs text-slate-600 file:mr-3 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-xs file:font-semibold file:bg-emerald-50 file:text-emerald-700 hover:file:bg-emerald-100 border border-slate-300 rounded-lg p-1.5\" />\n          </div>\n          <textarea id=\"bulkPasteBox\" rows=\"6\" placeholder=\"JB09, 1/2 MINI SPRINKLER GREEN, Mini Sprinkler, 200, 30, 45&#10;BV30, PP BALL VALVE 3 INCH TH, PP Ball Valve, 100, 20, 120\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-xs font-mono mb-3\"></textarea>\n          <div class=\"flex flex-wrap gap-2\">\n            <button onclick=\"submitBulkSkus()\" class=\"flex-1 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg font-semibold text-sm shadow\">\n              <i class=\"fa-solid fa-cloud-arrow-up mr-1.5\"></i>Import All Bulk SKUs\n            </button>\n            <button onclick=\"loadPreset53Skus()\" class=\"px-4 py-2.5 bg-amber-500 hover:bg-amber-600 text-white rounded-lg font-semibold text-xs shadow\">\n              Load 53 Sheet SKUs\n            </button>\n          </div>\n        </div>\n      </div>\n    </section>\n\n    <!-- TAB 3: CUSTOMER SALE ENTRY -->\n    <section id=\"tabSale\" class=\"tab-panel hidden space-y-5\">\n      <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n        <div class=\"flex flex-wrap items-center justify-between gap-2 mb-4\">\n          <h2 class=\"text-base font-bold text-slate-800\"><i class=\"fa-solid fa-receipt text-purple-600 mr-1.5\"></i>Customer Sale Entry (Single &amp; Multi-SKU Bulk Bill)</h2>\n          <span class=\"text-xs text-slate-500 font-medium\">Stock auto-minus hoga \u2022 Unlimited SKUs ek hi bill me</span>\n        </div>\n\n        <!-- Customer Details -->\n        <div class=\"grid grid-cols-1 md:grid-cols-4 gap-3 mb-5 pb-5 border-b border-slate-200\">\n          <div>\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Customer / Party Name *</label>\n            <input list=\"customerDatalist\" id=\"saleCustName\" onchange=\"autoFillCustomerDetails()\" placeholder=\"Customer select ya type karein\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n            <datalist id=\"customerDatalist\"></datalist>\n          </div>\n          <div>\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Mobile Number</label>\n            <input type=\"text\" id=\"saleCustMobile\" placeholder=\"10-digit mobile\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n          </div>\n          <div>\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">City / Address</label>\n            <input type=\"text\" id=\"saleCustCity\" placeholder=\"e.g. Ahmedabad / Rajkot\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n          </div>\n          <div>\n            <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Bill No. / Transport Remark</label>\n            <input type=\"text\" id=\"saleRemark\" placeholder=\"Challan / Invoice No.\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n          </div>\n        </div>\n\n        <!-- Sub-Mode Switcher for Adding SKUs -->\n        <div class=\"flex flex-wrap gap-2 mb-4 bg-slate-100 p-1.5 rounded-xl\">\n          <button type=\"button\" id=\"btnSaleModeMulti\" onclick=\"switchSaleMode('multi')\" class=\"flex-1 min-w-[160px] py-2 px-3 rounded-lg text-xs sm:text-sm font-bold bg-purple-600 text-white shadow\">\n            <i class=\"fa-solid fa-table-list mr-1.5\"></i>Multi-SKU Grid (Ek Saath Kai SKUs)\n          </button>\n          <button type=\"button\" id=\"btnSaleModeSingle\" onclick=\"switchSaleMode('single')\" class=\"flex-1 min-w-[140px] py-2 px-3 rounded-lg text-xs sm:text-sm font-semibold text-slate-700 hover:bg-white\">\n            <i class=\"fa-solid fa-barcode mr-1.5\"></i>Direct Code Entry\n          </button>\n          <button type=\"button\" id=\"btnSaleModeBulk\" onclick=\"switchSaleMode('bulk')\" class=\"flex-1 min-w-[150px] py-2 px-3 rounded-lg text-xs sm:text-sm font-semibold text-slate-700 hover:bg-white\">\n            <i class=\"fa-solid fa-file-import mr-1.5\"></i>Excel / Paste Order\n          </button>\n        </div>\n\n        <!-- SUB-MODE 1: MULTI-SKU QUICK ORDER GRID -->\n        <div id=\"saleModeMulti\" class=\"mb-5 p-3.5 rounded-xl bg-purple-50/50 border border-purple-200\">\n          <div class=\"flex flex-wrap items-center justify-between gap-2 mb-3\">\n            <div class=\"flex flex-wrap items-center gap-2\">\n              <input type=\"text\" id=\"multiSkuSearch\" oninput=\"renderMultiSkuGrid()\" placeholder=\"Filter Code / SKU...\" class=\"px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs sm:text-sm w-48 sm:w-60\" />\n              <select id=\"multiSkuCat\" onchange=\"renderMultiSkuGrid()\" class=\"px-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs sm:text-sm\">\n                <option value=\"\">All Categories</option>\n              </select>\n              <label class=\"inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 cursor-pointer ml-1\">\n                <input type=\"checkbox\" id=\"multiOnlyInStock\" onchange=\"renderMultiSkuGrid()\" checked class=\"accent-purple-600\" />\n                Sirf Available Stock\n              </label>\n            </div>\n            <div class=\"flex items-center gap-2\">\n              <button type=\"button\" onclick=\"clearMultiGridInputs()\" class=\"px-3 py-1.5 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-lg text-xs font-semibold\">Reset Qty</button>\n              <button type=\"button\" onclick=\"addAllMultiGridToCart()\" class=\"px-4 py-1.5 bg-purple-600 hover:bg-purple-700 text-white rounded-lg text-xs sm:text-sm font-bold shadow\">\n                <i class=\"fa-solid fa-cart-plus mr-1.5\"></i>Add Entered SKUs to Bill (<span id=\"multiEnteredCount\">0</span>)\n              </button>\n            </div>\n          </div>\n\n          <div class=\"overflow-x-auto max-h-80 bg-white border border-slate-200 rounded-xl\">\n            <table class=\"w-full text-left text-xs sm:text-sm\">\n              <thead class=\"bg-slate-800 text-white sticky top-0 z-10\">\n                <tr>\n                  <th class=\"px-3 py-2\">CODE</th>\n                  <th class=\"px-3 py-2\">ITEM NAME / SKU</th>\n                  <th class=\"px-3 py-2 text-center\">Available</th>\n                  <th class=\"px-3 py-2 text-center w-28\">Order Qty</th>\n                  <th class=\"px-3 py-2 text-center w-28\">Rate (\u20b9)</th>\n                </tr>\n              </thead>\n              <tbody id=\"multiSkuGridBody\" class=\"divide-y divide-slate-200\"></tbody>\n            </table>\n          </div>\n          <p class=\"text-[11px] text-slate-500 mt-2\"><i class=\"fa-solid fa-circle-info mr-1 text-purple-600\"></i>Jitne bhi SKUs customer kharid raha hai unke aage Qty likhein (10, 20, ya 50 SKUs ek saath) aur upar <b>\"Add Entered SKUs to Bill\"</b> par click karein.</p>\n        </div>\n\n        <!-- SUB-MODE 2: DIRECT CODE SINGLE ADD -->\n        <div id=\"saleModeSingle\" class=\"hidden mb-5 p-3.5 rounded-xl bg-slate-50 border border-slate-200\">\n          <div class=\"grid grid-cols-1 md:grid-cols-12 gap-3 items-end\">\n            <div class=\"md:col-span-5\">\n              <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Code ya SKU Dalein * (Enter dabayein \u2192 Qty)</label>\n              <input list=\"skuDatalist\" id=\"cartSkuInput\" oninput=\"onCartSkuInput()\" onchange=\"onCartSkuBlur()\" onkeydown=\"if(event.key==='Enter'){event.preventDefault();onCartSkuBlur();document.getElementById('cartQty').focus();}\" placeholder=\"e.g. JB09, 1A ya SKU name...\" class=\"w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm font-medium\" autocomplete=\"off\" />\n              <div id=\"cartStockHint\" class=\"text-[11px] text-slate-500 mt-1 min-h-[16px]\"></div>\n            </div>\n            <div class=\"md:col-span-2\">\n              <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Qty Sold *</label>\n              <input type=\"number\" id=\"cartQty\" min=\"1\" placeholder=\"Qty\" onkeydown=\"if(event.key==='Enter'){event.preventDefault();addToSaleCart();document.getElementById('cartSkuInput').focus();}\" class=\"w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm\" />\n            </div>\n            <div class=\"md:col-span-3\">\n              <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Rate per Pc (\u20b9)</label>\n              <input type=\"number\" id=\"cartRate\" min=\"0\" step=\"0.01\" value=\"0\" onkeydown=\"if(event.key==='Enter'){event.preventDefault();addToSaleCart();document.getElementById('cartSkuInput').focus();}\" class=\"w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-sm\" />\n            </div>\n            <div class=\"md:col-span-2\">\n              <button type=\"button\" onclick=\"addToSaleCart()\" class=\"w-full py-2 bg-slate-800 hover:bg-slate-900 text-white rounded-lg text-sm font-semibold\">\n                <i class=\"fa-solid fa-plus mr-1\"></i>Add Item\n              </button>\n            </div>\n          </div>\n        </div>\n\n        <!-- SUB-MODE 3: BULK EXCEL / WHATSAPP PASTE ORDER -->\n        <div id=\"saleModeBulk\" class=\"hidden mb-5 p-3.5 rounded-xl bg-emerald-50/50 border border-emerald-200 space-y-2.5\">\n          <div class=\"flex flex-wrap items-center justify-between gap-2\">\n            <div class=\"text-xs font-semibold text-slate-700\">Customer ki Order list paste karein ya Excel (.xlsx/.csv) upload karein \u2014 Format: <b>CODE (ya SKU Name), QTY, RATE (optional)</b></div>\n            <input type=\"file\" id=\"bulkSaleFileInput\" accept=\".xlsx,.xls,.csv,.txt\" onchange=\"handleBulkSaleFile(event)\" class=\"text-xs text-slate-600\" />\n          </div>\n          <textarea id=\"bulkSalePasteBox\" rows=\"5\" placeholder=\"1A, 50, 40&#10;1B, 100, 35&#10;29, 25, 120\" class=\"w-full px-3 py-2 bg-white border border-slate-300 rounded-lg text-xs font-mono\"></textarea>\n          <div class=\"flex justify-end\">\n            <button type=\"button\" onclick=\"loadBulkSaleOrderToCart()\" class=\"px-4 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs sm:text-sm font-bold shadow\">\n              <i class=\"fa-solid fa-bolt mr-1.5\"></i>Load All Order SKUs into Bill\n            </button>\n          </div>\n        </div>\n\n        <!-- LIVE BILL CART (ALWAYS VISIBLE & EDITABLE) -->\n        <div class=\"flex items-center justify-between mb-2\">\n          <h3 class=\"text-sm font-bold text-slate-800\"><i class=\"fa-solid fa-basket-shopping text-purple-600 mr-1.5\"></i>Current Customer Bill (<span id=\"cartSkuLinesCount\">0</span> SKUs)</h3>\n          <button type=\"button\" onclick=\"clearSaleCart()\" class=\"text-xs text-rose-600 hover:underline font-semibold\"><i class=\"fa-solid fa-trash-can mr-1\"></i>Clear Bill</button>\n        </div>\n        <div class=\"overflow-x-auto border border-slate-200 rounded-xl mb-4\">\n          <table class=\"w-full text-left text-xs sm:text-sm\">\n            <thead class=\"bg-slate-100 text-slate-700\">\n              <tr>\n                <th class=\"px-3 py-2\">CODE</th>\n                <th class=\"px-3 py-2\">ITEM NAME</th>\n                <th class=\"px-3 py-2 text-center w-24\">Qty</th>\n                <th class=\"px-3 py-2 text-right w-28\">Rate (\u20b9)</th>\n                <th class=\"px-3 py-2 text-right\">Amount (\u20b9)</th>\n                <th class=\"px-3 py-2 text-center\">Remove</th>\n              </tr>\n            </thead>\n            <tbody id=\"saleCartBody\" class=\"divide-y divide-slate-200\">\n              <tr><td colspan=\"6\" class=\"text-center py-4 text-slate-400\">Abhi bill me koi item add nahi hua hai. Upar se 1 ya kai SKUs ek saath add karein.</td></tr>\n            </tbody>\n          </table>\n        </div>\n\n        <div class=\"flex flex-wrap items-center justify-between gap-3\">\n          <div class=\"text-sm font-bold text-slate-800\">\n            Total SKUs: <span id=\"cartSkuCountFooter\" class=\"text-purple-700\">0</span> &nbsp;|&nbsp;\n            Total Qty: <span id=\"cartTotalQty\" class=\"text-blue-600\">0</span> pcs &nbsp;|&nbsp;\n            Grand Total: <span id=\"cartGrandTotal\" class=\"text-emerald-700\">\u20b90.00</span>\n          </div>\n          <button type=\"button\" onclick=\"submitCustomerSale()\" class=\"px-6 py-2.5 bg-purple-600 hover:bg-purple-700 text-white rounded-lg text-sm font-semibold shadow\">\n            <i class=\"fa-solid fa-floppy-disk mr-1.5\"></i>Save Customer Sale &amp; Deduct Stock\n          </button>\n        </div>\n      </div>\n    </section>\n\n    <!-- TAB 4: REPORTS & BACKUP -->\n    <section id=\"tabReports\" class=\"tab-panel hidden space-y-5\">\n      <div class=\"bg-gradient-to-r from-slate-900 to-slate-800 text-white rounded-xl p-5 shadow flex flex-wrap items-center justify-between gap-4\">\n        <div>\n          <h2 class=\"text-base font-bold\"><i class=\"fa-solid fa-shield-halved text-emerald-400 mr-1.5\"></i>Data Security, Excel Reports &amp; Backup Center</h2>\n          <p class=\"text-xs text-slate-300 mt-1\">Roz closing par JSON Backup download karke Google Drive me safe rakhein. Admin kabhi bhi 1 click me restore kar sakta hai.</p>\n        </div>\n        <div class=\"flex flex-wrap gap-2\">\n          <button onclick=\"exportMasterExcel()\" class=\"px-3.5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-semibold\">\n            <i class=\"fa-solid fa-file-excel mr-1\"></i>Master 4-Sheet Excel\n          </button>\n          <button onclick=\"downloadJsonBackup()\" class=\"px-3.5 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold\">\n            <i class=\"fa-solid fa-database mr-1\"></i>Download Full JSON Backup\n          </button>\n          <label id=\"restoreBackupWrap\" class=\"hidden cursor-pointer px-3.5 py-2 bg-amber-500 hover:bg-amber-600 text-white rounded-lg text-xs font-semibold\">\n            <i class=\"fa-solid fa-upload mr-1\"></i>Restore JSON (Admin)\n            <input type=\"file\" accept=\".json\" onchange=\"restoreJsonBackup(event)\" class=\"hidden\" />\n          </label>\n        </div>\n      </div>\n\n      <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n        <div class=\"flex flex-wrap items-center justify-between gap-2 mb-3\">\n          <h3 class=\"text-base font-bold text-slate-800\"><i class=\"fa-solid fa-users text-blue-600 mr-1.5\"></i>Customer Directory (Party-Wise Total)</h3>\n          <input type=\"text\" id=\"custDirSearch\" oninput=\"renderCustomerDirectory()\" placeholder=\"Search Customer / City...\" class=\"px-3 py-1.5 border border-slate-300 rounded-lg text-sm w-56\" />\n        </div>\n        <div class=\"overflow-x-auto max-h-72 border border-slate-200 rounded-xl\">\n          <table class=\"w-full text-left text-xs sm:text-sm\">\n            <thead class=\"bg-slate-100 text-slate-700 sticky top-0\">\n              <tr>\n                <th class=\"px-3 py-2\">Customer Name</th>\n                <th class=\"px-3 py-2\">Mobile</th>\n                <th class=\"px-3 py-2\">City</th>\n                <th class=\"px-3 py-2 text-center\">Total Entries</th>\n                <th class=\"px-3 py-2 text-center\">Total Qty Sold</th>\n                <th class=\"px-3 py-2 text-right\">Total Amount (\u20b9)</th>\n                <th class=\"px-3 py-2 text-center\">Report</th>\n              </tr>\n            </thead>\n            <tbody id=\"custDirBody\" class=\"divide-y divide-slate-200\"></tbody>\n          </table>\n        </div>\n      </div>\n\n      <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n        <div class=\"flex flex-wrap items-center justify-between gap-3 mb-3\">\n          <h3 class=\"text-base font-bold text-slate-800\"><i class=\"fa-solid fa-file-invoice text-purple-600 mr-1.5\"></i>Detailed Customer Sales Report</h3>\n          <button onclick=\"exportFilteredSalesExcel()\" class=\"px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-xs font-semibold\">\n            <i class=\"fa-solid fa-download mr-1\"></i>Download Filtered Sales Excel\n          </button>\n        </div>\n        <div class=\"grid grid-cols-1 sm:grid-cols-4 gap-2.5 mb-3\">\n          <input type=\"text\" id=\"repSearch\" oninput=\"renderSalesReport()\" placeholder=\"Filter Customer / SKU / User...\" class=\"px-3 py-1.5 border border-slate-300 rounded-lg text-xs sm:text-sm\" />\n          <input type=\"date\" id=\"repFromDate\" onchange=\"renderSalesReport()\" class=\"px-3 py-1.5 border border-slate-300 rounded-lg text-xs sm:text-sm\" />\n          <input type=\"date\" id=\"repToDate\" onchange=\"renderSalesReport()\" class=\"px-3 py-1.5 border border-slate-300 rounded-lg text-xs sm:text-sm\" />\n          <button onclick=\"clearReportFilters()\" class=\"px-3 py-1.5 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-lg text-xs font-semibold\">Reset Filters</button>\n        </div>\n        <div class=\"overflow-x-auto max-h-96 border border-slate-200 rounded-xl\">\n          <table class=\"w-full text-left text-xs sm:text-sm\">\n            <thead class=\"bg-slate-800 text-white sticky top-0\">\n              <tr>\n                <th class=\"px-3 py-2\">Date &amp; Time</th>\n                <th class=\"px-3 py-2\">Customer</th>\n                <th class=\"px-3 py-2\">City</th>\n                <th class=\"px-3 py-2\">Code</th>\n                <th class=\"px-3 py-2\">Item / SKU</th>\n                <th class=\"px-3 py-2 text-center\">Qty</th>\n                <th class=\"px-3 py-2 text-right\">Rate</th>\n                <th class=\"px-3 py-2 text-right\">Total (\u20b9)</th>\n                <th class=\"px-3 py-2\">Remark</th>\n                <th class=\"px-3 py-2\">Entry By</th>\n              </tr>\n            </thead>\n            <tbody id=\"salesReportBody\" class=\"divide-y divide-slate-200\"></tbody>\n          </table>\n        </div>\n      </div>\n\n      <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n        <h3 class=\"text-base font-bold text-slate-800 mb-3\"><i class=\"fa-solid fa-clock-rotate-left text-amber-600 mr-1.5\"></i>Recent Stock Audit Log (Kisne Kya Entry Ki)</h3>\n        <div class=\"overflow-x-auto max-h-80 border border-slate-200 rounded-xl\">\n          <table class=\"w-full text-left text-xs sm:text-sm\">\n            <thead class=\"bg-slate-100 text-slate-700 sticky top-0\">\n              <tr>\n                <th class=\"px-3 py-2\">Date &amp; Time</th>\n                <th class=\"px-3 py-2\">Code</th>\n                <th class=\"px-3 py-2\">SKU</th>\n                <th class=\"px-3 py-2 text-center\">Type</th>\n                <th class=\"px-3 py-2 text-center\">Qty</th>\n                <th class=\"px-3 py-2 text-center\">Balance After</th>\n                <th class=\"px-3 py-2\">Customer / Remark</th>\n                <th class=\"px-3 py-2\">Entry By</th>\n              </tr>\n            </thead>\n            <tbody id=\"auditLogsBody\" class=\"divide-y divide-slate-200\"></tbody>\n          </table>\n        </div>\n      </div>\n    </section>\n\n    <!-- TAB 5: ADMIN -->\n    <section id=\"tabAdmin\" class=\"tab-panel hidden space-y-5\">\n      <div class=\"grid grid-cols-1 lg:grid-cols-3 gap-5\">\n        <div class=\"lg:col-span-2 bg-white rounded-xl shadow-sm border border-slate-200 p-5\">\n          <h2 class=\"text-base font-bold text-slate-800 mb-3\"><i class=\"fa-solid fa-users-gear text-blue-600 mr-1.5\"></i>Registered Staff &amp; Role Permissions (15\u201320 Users)</h2>\n          <p class=\"text-xs text-slate-500 mb-3\"><b>Admin:</b> Full access + Restore + Security. <b>Staff:</b> Stock +/-, SKU Add, Customer Sale (purana data delete nahi kar sakte). <b>Viewer:</b> Sirf read-only.</p>\n          <div class=\"overflow-x-auto border border-slate-200 rounded-xl\">\n            <table class=\"w-full text-left text-xs sm:text-sm\">\n              <thead class=\"bg-slate-800 text-white\">\n                <tr>\n                  <th class=\"px-3 py-2\">Name</th>\n                  <th class=\"px-3 py-2\">Email</th>\n                  <th class=\"px-3 py-2\">Role</th>\n                  <th class=\"px-3 py-2\">Status</th>\n                </tr>\n              </thead>\n              <tbody id=\"adminUsersBody\" class=\"divide-y divide-slate-200\"></tbody>\n            </table>\n          </div>\n        </div>\n\n        <div class=\"bg-white rounded-xl shadow-sm border border-slate-200 p-5 h-fit\">\n          <h3 class=\"text-sm font-bold text-slate-800 mb-2\"><i class=\"fa-solid fa-lock text-rose-600 mr-1.5\"></i>Security Controls</h3>\n          <p class=\"text-xs text-slate-500 mb-3\">Sabhi 15\u201320 staff ke account banne ke baad Public Sign-Up lock kar dein taaki koi bahar wala register na kar sake.</p>\n          <label class=\"flex items-center justify-between p-3 bg-slate-50 border border-slate-200 rounded-xl cursor-pointer\">\n            <span class=\"text-xs font-bold text-slate-700\">Lock Public Sign-Up</span>\n            <input type=\"checkbox\" id=\"toggleSignupLock\" onchange=\"saveSignupLock()\" class=\"w-4 h-4 accent-rose-600\" />\n          </label>\n        </div>\n      </div>\n    </section>\n  </main>\n</div>\n\n<!-- FULL-SCREEN LIVE DISPLAY -->\n<div id=\"displayModeOverlay\" class=\"hidden fixed inset-0 z-50 display-mode-bg flex flex-col p-4 sm:p-6 overflow-hidden no-print\">\n  <div class=\"flex flex-wrap items-center justify-between gap-3 pb-4 border-b border-slate-700\">\n    <div>\n      <h2 class=\"text-xl sm:text-2xl font-bold text-white\"><i class=\"fa-solid fa-tv text-orange-400 mr-2\"></i>LIVE WAREHOUSE STOCK BOARD</h2>\n      <p id=\"displayLastSync\" class=\"text-xs text-slate-400 mt-0.5\">Auto-syncing every 10s</p>\n    </div>\n    <div class=\"flex items-center gap-3\">\n      <input type=\"text\" id=\"displaySearch\" oninput=\"renderDisplayBoard()\" placeholder=\"Filter Code / SKU...\" class=\"px-3 py-1.5 rounded-lg bg-slate-800 border border-slate-600 text-white text-sm w-48\" />\n      <button onclick=\"toggleDisplayMode(false)\" class=\"px-4 py-2 bg-rose-600 hover:bg-rose-700 text-white rounded-lg text-sm font-bold\">\n        <i class=\"fa-solid fa-xmark mr-1\"></i>Exit Display\n      </button>\n    </div>\n  </div>\n  <div class=\"flex-1 overflow-auto mt-4 rounded-xl border border-slate-700\">\n    <table class=\"w-full text-left text-base sm:text-lg\">\n      <thead class=\"bg-slate-800 text-slate-300 sticky top-0\">\n        <tr>\n          <th class=\"px-4 py-3\">CODE</th>\n          <th class=\"px-4 py-3\">ITEM NAME / SKU</th>\n          <th class=\"px-4 py-3\">CATEGORY</th>\n          <th class=\"px-4 py-3 text-center\">REMAINING STOCK</th>\n          <th class=\"px-4 py-3 text-center\">STATUS</th>\n        </tr>\n      </thead>\n      <tbody id=\"displayBoardBody\" class=\"divide-y divide-slate-800\"></tbody>\n    </table>\n  </div>\n</div>\n\n<!-- EDIT CODE / SKU MODAL -->\n<div id=\"editSkuModal\" class=\"hidden fixed inset-0 z-50 bg-black/60 flex items-center justify-center p-4 no-print\">\n  <div class=\"bg-white rounded-2xl shadow-2xl max-w-md w-full overflow-hidden\">\n    <div class=\"bg-slate-900 text-white px-5 py-3.5 flex items-center justify-between\">\n      <h3 class=\"font-bold text-base\"><i class=\"fa-solid fa-pen-to-square text-blue-400 mr-2\"></i>Edit Code &amp; SKU Details</h3>\n      <button onclick=\"closeEditSkuModal()\" class=\"text-slate-400 hover:text-white\"><i class=\"fa-solid fa-xmark text-lg\"></i></button>\n    </div>\n    <form onsubmit=\"submitEditSku(event)\" class=\"p-5 space-y-3\">\n      <input type=\"hidden\" id=\"editSkuId\" />\n      <div class=\"grid grid-cols-2 gap-3\">\n        <div>\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">CODE (Number + Alphabet) *</label>\n          <input type=\"text\" id=\"editSkuCode\" required placeholder=\"e.g. JB09, 1A\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm font-bold uppercase\" />\n        </div>\n        <div>\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Category</label>\n          <input type=\"text\" id=\"editSkuCat\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n        </div>\n      </div>\n      <div>\n        <label class=\"block text-xs font-semibold text-slate-600 mb-1\">ITEM NAME / SKU *</label>\n        <input type=\"text\" id=\"editSkuName\" required class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n      </div>\n      <div class=\"grid grid-cols-2 gap-3\">\n        <div>\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Low Alert Limit</label>\n          <input type=\"number\" id=\"editSkuAlert\" min=\"0\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n        </div>\n        <div>\n          <label class=\"block text-xs font-semibold text-slate-600 mb-1\">Default Rate (\u20b9)</label>\n          <input type=\"number\" id=\"editSkuRate\" min=\"0\" step=\"0.01\" class=\"w-full px-3 py-2 border border-slate-300 rounded-lg text-sm\" />\n        </div>\n      </div>\n      <div class=\"flex gap-2 pt-2\">\n        <button type=\"button\" onclick=\"closeEditSkuModal()\" class=\"flex-1 py-2 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-lg text-sm font-semibold\">Cancel</button>\n        <button type=\"submit\" class=\"flex-1 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-sm font-semibold\">Save Changes</button>\n      </div>\n    </form>\n  </div>\n</div>\n\n<div id=\"printSlipArea\" class=\"hidden p-6 bg-white text-black max-w-2xl mx-auto\"></div>\n\n<script>\n// =========================================================================\n// [API CLIENT \u2014 TALKS TO CLOUDFLARE PAGES FUNCTION /api]\n// =========================================================================\nconst TOKEN_KEY = 'stockflow_cf_token_v1';\nlet AUTH_TOKEN = localStorage.getItem(TOKEN_KEY) || '';\nlet CURRENT_USER = null;\nlet APP_SETTINGS = { signupLocked: false };\nlet STATE = { skus: [], customers: [], sales: [], logs: [], users: [] };\nlet SALE_CART = [];\nlet SELECTED_SKU_IDS = new Set();\nlet MULTI_GRID_DRAFTS = {}; // { skuId: { qty, rate } }\nlet AUTH_TAB = 'login';\nlet POLL_TIMER = null;\n\nasync function apiCall(action, payload = null, method = 'POST') {\n  const headers = { 'Content-Type': 'application/json' };\n  if (AUTH_TOKEN) headers['Authorization'] = 'Bearer ' + AUTH_TOKEN;\n  const url = method === 'GET' ? `/api?action=${encodeURIComponent(action)}` : '/api';\n  const opts = { method, headers };\n  if (method === 'POST') opts.body = JSON.stringify({ action, ...(payload || {}) });\n\n  const res = await fetch(url, opts);\n  const text = await res.text();\n  let data;\n  try { data = JSON.parse(text); }\n  catch {\n    throw new Error('Worker API active nahi hai. Cloudflare me worker.js deploy hone ke baad Settings \u2192 Bindings me D1 database variable name DB add karein.');\n  }\n  if (!res.ok || !data.ok) {\n    if (data.code === 'UNAUTHORIZED') handleLogout(true);\n    const err = new Error(data.error || 'Server error');\n    err.code = data.code;\n    throw err;\n  }\n  return data;\n}\n\nasync function initApp() {\n  const badge = document.getElementById('serverStatusBadge');\n  const alertBox = document.getElementById('bindingAlertBox');\n  const alertText = document.getElementById('bindingAlertText');\n\n  try {\n    const h = await apiCall('health', null, 'GET');\n    badge.textContent = 'Cloudflare D1 Live';\n    badge.className = 'text-[11px] font-semibold px-2.5 py-1 rounded-full bg-emerald-500/20 text-emerald-300 border border-emerald-400/40';\n    alertBox.classList.add('hidden');\n    APP_SETTINGS.signupLocked = !!h.signupLocked;\n    document.getElementById('signupLockNotice').classList.toggle('hidden', !h.signupLocked);\n    if (!h.hasAdmin) {\n      document.getElementById('firstAdminHint').classList.remove('hidden');\n      toggleAuthMode('signup');\n    }\n    if (AUTH_TOKEN) {\n      await syncData(false);\n    }\n  } catch (err) {\n    badge.textContent = 'Setup Pending';\n    badge.className = 'text-[11px] font-semibold px-2.5 py-1 rounded-full bg-amber-500/20 text-amber-300 border border-amber-400/40';\n    alertBox.classList.remove('hidden');\n    alertText.textContent = err.message;\n  }\n}\n\nfunction toggleAuthMode(mode) {\n  if (mode === 'signup' && APP_SETTINGS.signupLocked) {\n    return toast('Admin ne Public Sign-Up lock kar rakha hai.', false);\n  }\n  AUTH_TAB = mode;\n  document.getElementById('signupNameGroup').classList.toggle('hidden', mode !== 'signup');\n  document.getElementById('authName').required = (mode === 'signup');\n  document.getElementById('authSubmitBtn').innerHTML = mode === 'signup'\n    ? '<i class=\"fa-solid fa-user-plus mr-1.5\"></i>Account Banayein'\n    : '<i class=\"fa-solid fa-right-to-bracket mr-1.5\"></i>Login Karein';\n  document.getElementById('btnShowLogin').className = mode === 'login'\n    ? 'py-2 rounded-lg text-sm font-semibold bg-white shadow text-blue-600'\n    : 'py-2 rounded-lg text-sm font-semibold text-slate-600';\n  document.getElementById('btnShowSignup').className = mode === 'signup'\n    ? 'py-2 rounded-lg text-sm font-semibold bg-white shadow text-blue-600'\n    : 'py-2 rounded-lg text-sm font-semibold text-slate-600';\n}\n\nasync function handleAuthSubmit(e) {\n  e.preventDefault();\n  const email = document.getElementById('authEmail').value.trim();\n  const password = document.getElementById('authPassword').value;\n  const name = document.getElementById('authName').value.trim();\n\n  try {\n    const res = await apiCall(AUTH_TAB, { email, password, name });\n    AUTH_TOKEN = res.token;\n    localStorage.setItem(TOKEN_KEY, AUTH_TOKEN);\n    CURRENT_USER = res.user;\n    toast(AUTH_TAB === 'signup' ? `Account ban gaya! Role: ${res.user.role}` : `Welcome ${res.user.name}!`, true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction handleLogout(silent = false) {\n  AUTH_TOKEN = '';\n  CURRENT_USER = null;\n  localStorage.removeItem(TOKEN_KEY);\n  if (POLL_TIMER) clearInterval(POLL_TIMER);\n  document.getElementById('mainApp').classList.add('hidden');\n  document.getElementById('authScreen').classList.remove('hidden');\n  if (!silent) toast('Logged out.', true);\n}\n\nasync function syncData(showToast = false) {\n  try {\n    const data = await apiCall('sync', {}, 'POST');\n    CURRENT_USER = data.user;\n    APP_SETTINGS = data.settings || { signupLocked: false };\n    STATE = {\n      skus: data.skus || [],\n      customers: data.customers || [],\n      sales: data.sales || [],\n      logs: data.logs || [],\n      users: data.users || []\n    };\n    enterMainApp();\n    if (showToast) toast('Live data sync ho gaya!', true);\n  } catch (err) {\n    if (showToast) toast(err.message, false);\n  }\n}\n\nfunction enterMainApp() {\n  document.getElementById('authScreen').classList.add('hidden');\n  document.getElementById('mainApp').classList.remove('hidden');\n  document.getElementById('headerUserInfo').textContent = `${CURRENT_USER.name} (${CURRENT_USER.role})`;\n\n  const isAdmin = CURRENT_USER.role === 'Admin';\n  const canWrite = CURRENT_USER.role === 'Admin' || CURRENT_USER.role === 'Staff';\n\n  document.getElementById('btnAdminTab').classList.toggle('hidden', !isAdmin);\n  document.getElementById('restoreBackupWrap').classList.toggle('hidden', !isAdmin);\n  document.querySelectorAll('.write-only').forEach(el => el.classList.toggle('hidden', !canWrite));\n  document.querySelectorAll('.admin-only').forEach(el => el.classList.toggle('hidden', !isAdmin));\n  const lockToggle = document.getElementById('toggleSignupLock');\n  if (lockToggle) lockToggle.checked = !!APP_SETTINGS.signupLocked;\n\n  renderAllUI();\n\n  if (!POLL_TIMER) {\n    POLL_TIMER = setInterval(() => {\n      if (AUTH_TOKEN && document.visibilityState === 'visible') syncData(false);\n    }, 10000);\n  }\n}\n\n// =========================================================================\n// [SKUS \u2014 SINGLE, BULK & 53 PRESET]\n// =========================================================================\nasync function submitSingleSku(e) {\n  e.preventDefault();\n  try {\n    const res = await apiCall('add_skus', {\n      items: [{\n        srNo: document.getElementById('sSrNo').value,\n        itemName: document.getElementById('sName').value,\n        category: document.getElementById('sCategory').value || 'General',\n        opening: document.getElementById('sOpening').value,\n        minAlert: document.getElementById('sMinAlert').value,\n        rate: document.getElementById('sRate').value\n      }]\n    });\n    toast(res.message, true);\n    document.getElementById('sSrNo').value = '';\n    document.getElementById('sName').value = '';\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nasync function loadPreset53Skus() {\n  if (!window.STOCKFLOW_PRESET_SKUS || !window.STOCKFLOW_PRESET_SKUS.length) {\n    return toast('skus-master-53.js file nahi mili.', false);\n  }\n  try {\n    const res = await apiCall('add_skus', { items: window.STOCKFLOW_PRESET_SKUS });\n    toast(res.message, true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction handleBulkFile(e) {\n  const file = e.target.files[0];\n  if (!file) return;\n  const reader = new FileReader();\n  reader.onload = (ev) => {\n    try {\n      const data = new Uint8Array(ev.target.result);\n      const wb = XLSX.read(data, { type: 'array' });\n      const ws = wb.Sheets[wb.SheetNames[0]];\n      const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });\n      const lines = [];\n      rows.forEach((r, idx) => {\n        if (!r || !r.length) return;\n        const joined = r.map(c => String(c ?? '').trim());\n        const hdr = joined.join(' ').toLowerCase();\n        if (idx === 0 && (hdr.includes('item name') || hdr.includes('sku'))) return;\n        if (joined.every(x => !x)) return;\n        lines.push(joined.join('\\t'));\n      });\n      document.getElementById('bulkPasteBox').value = lines.join('\\n');\n      toast(`${lines.length} rows load ho gayi. Ab \"Import All Bulk SKUs\" dabayein.`, true);\n    } catch (err) {\n      toast('File read error: ' + err.message, false);\n    }\n  };\n  reader.readAsArrayBuffer(file);\n}\n\nasync function submitBulkSkus() {\n  const raw = document.getElementById('bulkPasteBox').value.trim();\n  if (!raw) return toast('Excel/CSV file chunein ya niche paste karein.', false);\n  const lines = raw.split(/\\r?\\n/).filter(l => l.trim());\n  const items = lines.map(line => {\n    const parts = line.includes('\\t') ? line.split('\\t') : line.split(',');\n    if (parts.length === 1) return { itemName: parts[0].trim() };\n    return {\n      srNo: parts[0], itemName: parts[1], category: parts[2] || 'General',\n      opening: parts[3] || 0, minAlert: parts[4] || 20, rate: parts[5] || 0\n    };\n  });\n  try {\n    const res = await apiCall('add_skus', { items });\n    toast(res.message, true);\n    document.getElementById('bulkPasteBox').value = '';\n    document.getElementById('bulkFileInput').value = '';\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\n// =========================================================================\n// [STOCK PLUS / MINUS]\n// =========================================================================\nasync function adjustStock(skuId, type, qty, remark) {\n  try {\n    const res = await apiCall('adjust_stock', { skuId, type, qty: Number(qty), remark });\n    toast(res.message, true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction formatSkuChoice(s) {\n  return `${s.srNo} \u2014 ${s.itemName}`;\n}\n\nfunction findSkuByInput(rawVal) {\n  const q = String(rawVal || '').trim();\n  if (!q) return null;\n  const ql = q.toLowerCase();\n\n  // 1. Exact Code match (alphanumeric, case-insensitive)\n  let hit = STATE.skus.find(s => String(s.srNo || '').trim().toLowerCase() === ql);\n  if (hit) return hit;\n\n  // 2. Dropdown format \"CODE \u2014 ITEM NAME\"\n  if (q.includes(' \u2014 ')) {\n    const [codePart, ...nameParts] = q.split(' \u2014 ');\n    const cp = codePart.trim().toLowerCase();\n    const np = nameParts.join(' \u2014 ').trim().toLowerCase();\n    hit = STATE.skus.find(s => String(s.srNo || '').trim().toLowerCase() === cp)\n       || STATE.skus.find(s => s.itemName.trim().toLowerCase() === np);\n    if (hit) return hit;\n  }\n\n  // 3. Exact Item Name match\n  hit = STATE.skus.find(s => s.itemName.trim().toLowerCase() === ql);\n  if (hit) return hit;\n\n  return null;\n}\n\nfunction onQuickSkuInput() {\n  const input = document.getElementById('pmSkuInput');\n  const prev = document.getElementById('pmSkuPreview');\n  const val = input.value.trim();\n  if (!val) { prev.innerHTML = ''; return; }\n  const sku = findSkuByInput(val);\n  if (sku) {\n    prev.innerHTML = `<span class=\"text-emerald-700 font-bold\"><i class=\"fa-solid fa-circle-check mr-1\"></i>[${esc(sku.srNo)}] ${esc(sku.itemName)}</span> <span class=\"text-slate-600 font-semibold\">(Stock: ${sku.current} pcs)</span>`;\n  } else {\n    const partial = STATE.skus.filter(s => String(s.srNo).toLowerCase().includes(val.toLowerCase()) || s.itemName.toLowerCase().includes(val.toLowerCase()));\n    prev.innerHTML = partial.length\n      ? `<span class=\"text-blue-600\">${partial.length} matching SKUs mil rahe hain \u2014 dropdown se chunein ya poora Code likhein.</span>`\n      : `<span class=\"text-rose-600\">Is Code / naam ka koi SKU nahi mila.</span>`;\n  }\n}\n\nfunction onQuickSkuBlur() {\n  const input = document.getElementById('pmSkuInput');\n  const sku = findSkuByInput(input.value);\n  if (sku) {\n    input.value = formatSkuChoice(sku);\n    onQuickSkuInput();\n  }\n}\n\nasync function submitQuickStock() {\n  const raw = document.getElementById('pmSkuInput').value.trim();\n  const type = document.getElementById('pmAction').value;\n  const qty = document.getElementById('pmQty').value;\n  const remark = document.getElementById('pmRemark').value.trim();\n  const sku = findSkuByInput(raw);\n  if (!sku) return toast('Sahi Code ya SKU select karein.', false);\n  await adjustStock(sku.id, type, qty, remark);\n  document.getElementById('pmQty').value = '';\n  document.getElementById('pmRemark').value = '';\n  onQuickSkuInput();\n}\n\nfunction openEditSkuModal(skuId) {\n  const sku = STATE.skus.find(s => s.id === skuId);\n  if (!sku) return;\n  document.getElementById('editSkuId').value = sku.id;\n  document.getElementById('editSkuCode').value = sku.srNo || '';\n  document.getElementById('editSkuName').value = sku.itemName || '';\n  document.getElementById('editSkuCat').value = sku.category || 'General';\n  document.getElementById('editSkuAlert').value = sku.minAlert ?? 20;\n  document.getElementById('editSkuRate').value = sku.rate ?? 0;\n  document.getElementById('editSkuModal').classList.remove('hidden');\n}\n\nfunction closeEditSkuModal() {\n  document.getElementById('editSkuModal').classList.add('hidden');\n}\n\nasync function submitEditSku(e) {\n  e.preventDefault();\n  try {\n    const res = await apiCall('edit_sku', {\n      skuId: document.getElementById('editSkuId').value,\n      srNo: document.getElementById('editSkuCode').value.trim(),\n      itemName: document.getElementById('editSkuName').value.trim(),\n      category: document.getElementById('editSkuCat').value.trim() || 'General',\n      minAlert: Number(document.getElementById('editSkuAlert').value) || 0,\n      rate: Number(document.getElementById('editSkuRate').value) || 0\n    });\n    closeEditSkuModal();\n    toast(res.message, true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nasync function deleteSingleSku(skuId) {\n  const sku = STATE.skus.find(s => s.id === skuId);\n  if (!sku) return;\n  if (!confirm(`\u26a0\ufe0f Delete SKU Confirm Karein:\\n\\nCode: ${sku.srNo}\\nItem: ${sku.itemName}\\nCurrent Stock: ${sku.current} pcs\\n\\nKya aap is SKU ko permanently delete karna chahte hain?`)) return;\n  try {\n    const res = await apiCall('delete_skus', { skuIds: [skuId] });\n    SELECTED_SKU_IDS.delete(skuId);\n    toast(res.message, true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction toggleSkuSelection(skuId, checked) {\n  if (checked) SELECTED_SKU_IDS.add(skuId);\n  else SELECTED_SKU_IDS.delete(skuId);\n  updateBulkDeleteBtn();\n}\n\nfunction toggleSelectAllSkus(checked) {\n  const q = document.getElementById('stockSearch').value.trim().toLowerCase();\n  const cat = document.getElementById('stockCatFilter').value;\n  const visible = STATE.skus.filter(s => (!q || s.itemName.toLowerCase().includes(q) || String(s.srNo).toLowerCase().includes(q)) && (!cat || (s.category || 'General') === cat));\n  visible.forEach(s => {\n    if (checked) SELECTED_SKU_IDS.add(s.id);\n    else SELECTED_SKU_IDS.delete(s.id);\n  });\n  renderStockTable();\n}\n\nfunction updateBulkDeleteBtn() {\n  const btn = document.getElementById('btnBulkDeleteSku');\n  const cnt = document.getElementById('selSkuCount');\n  if (!btn || !cnt) return;\n  const isAdmin = CURRENT_USER && CURRENT_USER.role === 'Admin';\n  // Clean stale IDs\n  const liveIds = new Set(STATE.skus.map(s => s.id));\n  for (const id of Array.from(SELECTED_SKU_IDS)) {\n    if (!liveIds.has(id)) SELECTED_SKU_IDS.delete(id);\n  }\n  cnt.textContent = SELECTED_SKU_IDS.size;\n  btn.classList.toggle('hidden', !isAdmin || SELECTED_SKU_IDS.size === 0);\n}\n\nasync function bulkDeleteSelectedSkus() {\n  const ids = Array.from(SELECTED_SKU_IDS);\n  if (!ids.length) return;\n  if (!confirm(`\u26a0\ufe0f Bulk Delete Confirm Karein:\\n\\nKya aap selected ${ids.length} SKUs ko permanently delete karna chahte hain?`)) return;\n  try {\n    const res = await apiCall('delete_skus', { skuIds: ids });\n    SELECTED_SKU_IDS.clear();\n    const chkAll = document.getElementById('chkAllSkus');\n    if (chkAll) chkAll.checked = false;\n    toast(res.message, true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction inlineQuickAdjust(skuId, type) {\n  const sku = STATE.skus.find(s => s.id === skuId);\n  if (!sku) return;\n  const label = type === 'PLUS' ? '\u2795 PLUS (Stock In)' : '\u2796 MINUS (Stock Out)';\n  const qty = prompt(`${label}\\nItem: ${sku.itemName}\\nCurrent Stock: ${sku.current}\\n\\nQuantity dalein:`);\n  if (!qty) return;\n  const remark = prompt('Remark / Challan No. (Optional):') || '-';\n  adjustStock(skuId, type, qty, remark);\n}\n\n// =========================================================================\n// [CUSTOMER SALES]\n// =========================================================================\nfunction autoFillCustomerDetails() {\n  const val = document.getElementById('saleCustName').value.trim().toLowerCase();\n  const c = STATE.customers.find(x => x.name.toLowerCase() === val);\n  if (c) {\n    document.getElementById('saleCustMobile').value = c.mobile || '';\n    document.getElementById('saleCustCity').value = c.city || '';\n  }\n}\n\nfunction onCartSkuInput() {\n  const val = document.getElementById('cartSkuInput').value.trim();\n  const hint = document.getElementById('cartStockHint');\n  if (!val) { hint.innerHTML = ''; return; }\n  const s = findSkuByInput(val);\n  if (s) {\n    const stockColor = s.current <= s.minAlert ? 'text-rose-600' : 'text-emerald-700';\n    hint.innerHTML = `<span class=\"text-emerald-700 font-bold\"><i class=\"fa-solid fa-circle-check mr-1\"></i>[${esc(s.srNo)}] ${esc(s.itemName)}</span> \u2022 <span class=\"${stockColor} font-bold\">Stock: ${s.current} pcs</span>`;\n    if (s.rate) document.getElementById('cartRate').value = s.rate;\n  } else {\n    const partial = STATE.skus.filter(x => String(x.srNo).toLowerCase().includes(val.toLowerCase()) || x.itemName.toLowerCase().includes(val.toLowerCase()));\n    hint.innerHTML = partial.length\n      ? `<span class=\"text-blue-600\">${partial.length} matching SKUs \u2014 dropdown se chunein ya poora Code dalein.</span>`\n      : `<span class=\"text-rose-600\">Is Code / naam ka SKU nahi mila.</span>`;\n  }\n}\n\nfunction onCartSkuBlur() {\n  const input = document.getElementById('cartSkuInput');\n  const s = findSkuByInput(input.value);\n  if (s) {\n    input.value = formatSkuChoice(s);\n    onCartSkuInput();\n  }\n}\n\nfunction upsertCartItem(sku, qty, rate) {\n  const q = Math.round(Number(qty));\n  const r = Math.max(0, Number(rate) || 0);\n  if (!q || q <= 0) return { ok: false, msg: 'Valid Quantity dalein.' };\n\n  const existing = SALE_CART.find(i => i.skuId === sku.id);\n  const totalWanted = (existing ? existing.qty : 0) + q;\n  if (sku.current < totalWanted) {\n    return { ok: false, msg: `Stock kam hai (${sku.srNo}): Available ${sku.current} pcs` };\n  }\n  if (existing) {\n    existing.qty = totalWanted;\n    if (r > 0) existing.rate = r;\n    existing.amount = existing.qty * existing.rate;\n  } else {\n    SALE_CART.push({ skuId: sku.id, srNo: sku.srNo, itemName: sku.itemName, qty: q, rate: r, amount: q * r });\n  }\n  return { ok: true };\n}\n\nfunction addToSaleCart() {\n  const raw = document.getElementById('cartSkuInput').value.trim();\n  const qty = Number(document.getElementById('cartQty').value);\n  const rate = Math.max(0, Number(document.getElementById('cartRate').value) || 0);\n  const sku = findSkuByInput(raw);\n  if (!sku) return toast('Sahi Code ya SKU select karein.', false);\n  const res = upsertCartItem(sku, qty, rate || sku.rate || 0);\n  if (!res.ok) return toast(res.msg, false);\n\n  document.getElementById('cartSkuInput').value = '';\n  document.getElementById('cartQty').value = '';\n  document.getElementById('cartStockHint').innerHTML = '';\n  renderSaleCart();\n}\n\nfunction switchSaleMode(mode) {\n  ['multi', 'single', 'bulk'].forEach(m => {\n    const cap = m.charAt(0).toUpperCase() + m.slice(1);\n    document.getElementById('saleMode' + cap).classList.toggle('hidden', m !== mode);\n    const btn = document.getElementById('btnSaleMode' + cap);\n    if (m === mode) {\n      btn.className = 'flex-1 min-w-[140px] py-2 px-3 rounded-lg text-xs sm:text-sm font-bold bg-purple-600 text-white shadow';\n    } else {\n      btn.className = 'flex-1 min-w-[140px] py-2 px-3 rounded-lg text-xs sm:text-sm font-semibold text-slate-700 hover:bg-white';\n    }\n  });\n  if (mode === 'multi') renderMultiSkuGrid();\n}\n\nfunction renderMultiSkuGrid() {\n  const tbody = document.getElementById('multiSkuGridBody');\n  if (!tbody) return;\n  const q = (document.getElementById('multiSkuSearch')?.value || '').trim().toLowerCase();\n  const cat = document.getElementById('multiSkuCat')?.value || '';\n  const onlyInStock = document.getElementById('multiOnlyInStock')?.checked;\n\n  const filtered = [...STATE.skus]\n    .sort((a, b) => String(a.srNo).localeCompare(String(b.srNo), undefined, { numeric: true }))\n    .filter(s => {\n      if (onlyInStock && Number(s.current || 0) <= 0) return false;\n      if (cat && (s.category || 'General') !== cat) return false;\n      if (q && !s.itemName.toLowerCase().includes(q) && !String(s.srNo).toLowerCase().includes(q)) return false;\n      return true;\n    });\n\n  if (!filtered.length) {\n    tbody.innerHTML = '<tr><td colspan=\"5\" class=\"text-center py-6 text-slate-400\">Koi available SKU nahi mila. (\"Sirf Available Stock\" untick karke sab dekh sakte hain)</td></tr>';\n    updateMultiEnteredCount();\n    return;\n  }\n\n  tbody.innerHTML = filtered.map(s => {\n    const draft = MULTI_GRID_DRAFTS[s.id] || {};\n    const dQty = draft.qty !== undefined ? draft.qty : '';\n    const dRate = draft.rate !== undefined ? draft.rate : (s.rate || 0);\n    const inCartQty = SALE_CART.filter(i => i.skuId === s.id).reduce((a, b) => a + b.qty, 0);\n    const remAllowed = Math.max(0, Number(s.current || 0) - inCartQty);\n    const isRowActive = Number(dQty) > 0;\n    return `<tr class=\"${isRowActive ? 'bg-purple-50' : 'hover:bg-slate-50'}\">\n      <td class=\"px-3 py-1.5 font-bold text-blue-700 whitespace-nowrap\">${esc(s.srNo)}</td>\n      <td class=\"px-3 py-1.5 font-semibold text-slate-800\">\n        ${esc(s.itemName)}\n        ${inCartQty > 0 ? `<span class=\"ml-1 text-[10px] px-1.5 py-0.5 rounded bg-purple-100 text-purple-700 font-bold\">Bill me: ${inCartQty}</span>` : ''}\n      </td>\n      <td class=\"px-3 py-1.5 text-center font-bold ${remAllowed <= 0 ? 'text-rose-600' : 'text-emerald-700'}\">${remAllowed}</td>\n      <td class=\"px-3 py-1.5 text-center\">\n        <input type=\"number\" min=\"0\" max=\"${remAllowed}\" value=\"${esc(dQty)}\" placeholder=\"0\"\n          oninput=\"setMultiGridDraft('${s.id}', 'qty', this.value)\"\n          class=\"w-24 px-2 py-1 border ${isRowActive ? 'border-purple-500 ring-1 ring-purple-400' : 'border-slate-300'} rounded text-center text-xs sm:text-sm font-bold\" />\n      </td>\n      <td class=\"px-3 py-1.5 text-center\">\n        <input type=\"number\" min=\"0\" step=\"0.01\" value=\"${esc(dRate)}\"\n          oninput=\"setMultiGridDraft('${s.id}', 'rate', this.value)\"\n          class=\"w-24 px-2 py-1 border border-slate-300 rounded text-right text-xs sm:text-sm\" />\n      </td>\n    </tr>`;\n  }).join('');\n  updateMultiEnteredCount();\n}\n\nfunction setMultiGridDraft(skuId, field, value) {\n  if (!MULTI_GRID_DRAFTS[skuId]) {\n    const s = STATE.skus.find(x => x.id === skuId);\n    MULTI_GRID_DRAFTS[skuId] = { qty: '', rate: s ? (s.rate || 0) : 0 };\n  }\n  MULTI_GRID_DRAFTS[skuId][field] = value;\n  updateMultiEnteredCount();\n}\n\nfunction updateMultiEnteredCount() {\n  let cnt = 0;\n  Object.values(MULTI_GRID_DRAFTS).forEach(d => {\n    if (Number(d.qty) > 0) cnt++;\n  });\n  const el = document.getElementById('multiEnteredCount');\n  if (el) el.textContent = cnt;\n}\n\nfunction clearMultiGridInputs() {\n  MULTI_GRID_DRAFTS = {};\n  renderMultiSkuGrid();\n}\n\nfunction addAllMultiGridToCart() {\n  const entries = Object.entries(MULTI_GRID_DRAFTS).filter(([_, d]) => Number(d.qty) > 0);\n  if (!entries.length) return toast('Pehle grid me kisi SKU ke aage Order Qty dalein.', false);\n\n  let added = 0;\n  const errors = [];\n  entries.forEach(([skuId, d]) => {\n    const sku = STATE.skus.find(s => s.id === skuId);\n    if (!sku) return;\n    const res = upsertCartItem(sku, d.qty, d.rate);\n    if (res.ok) {\n      added++;\n      delete MULTI_GRID_DRAFTS[skuId];\n    } else {\n      errors.push(res.msg);\n    }\n  });\n\n  renderSaleCart();\n  renderMultiSkuGrid();\n  if (added > 0) toast(`${added} SKUs ek saath Customer Bill me add ho gaye!`, true);\n  if (errors.length) toast(errors.slice(0, 2).join(' | '), false);\n}\n\nfunction handleBulkSaleFile(e) {\n  const file = e.target.files[0];\n  if (!file) return;\n  const reader = new FileReader();\n  reader.onload = (ev) => {\n    try {\n      const data = new Uint8Array(ev.target.result);\n      const wb = XLSX.read(data, { type: 'array' });\n      const ws = wb.Sheets[wb.SheetNames[0]];\n      const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });\n      const lines = [];\n      rows.forEach((r, idx) => {\n        if (!r || !r.length) return;\n        const joined = r.map(c => String(c ?? '').trim());\n        const hdr = joined.join(' ').toLowerCase();\n        if (idx === 0 && (hdr.includes('qty') || hdr.includes('item') || hdr.includes('code'))) return;\n        if (joined.every(x => !x)) return;\n        lines.push(joined.join('\\t'));\n      });\n      document.getElementById('bulkSalePasteBox').value = lines.join('\\n');\n      toast(`${lines.length} order lines load ho gayi. Ab \"Load All Order SKUs into Bill\" click karein.`, true);\n    } catch (err) {\n      toast('File error: ' + err.message, false);\n    }\n  };\n  reader.readAsArrayBuffer(file);\n}\n\nfunction loadBulkSaleOrderToCart() {\n  const raw = document.getElementById('bulkSalePasteBox').value.trim();\n  if (!raw) return toast('Pehle order list paste karein ya file upload karein.', false);\n  const lines = raw.split(/\\r?\\n/).filter(l => l.trim());\n  let added = 0;\n  const errors = [];\n\n  lines.forEach((line, idx) => {\n    const parts = line.includes('\\t') ? line.split('\\t') : line.split(',');\n    const key = String(parts[0] || '').trim();\n    const qty = Number(parts[1]);\n    const rate = parts[2] !== undefined && String(parts[2]).trim() !== '' ? Number(parts[2]) : null;\n    if (!key) return;\n    const sku = findSkuByInput(key);\n    if (!sku) { errors.push(`Line ${idx + 1}: \"${key}\" nahi mila`); return; }\n    const res = upsertCartItem(sku, qty, rate !== null ? rate : (sku.rate || 0));\n    if (res.ok) added++;\n    else errors.push(`Line ${idx + 1}: ${res.msg}`);\n  });\n\n  renderSaleCart();\n  renderMultiSkuGrid();\n  if (added > 0) {\n    document.getElementById('bulkSalePasteBox').value = '';\n    document.getElementById('bulkSaleFileInput').value = '';\n    toast(`${added} SKUs bill me add ho gaye!`, true);\n  }\n  if (errors.length) {\n    toast(`Kuch lines skip hui: ${errors.slice(0, 3).join(' | ')}`, false);\n  }\n}\n\nfunction updateCartLine(idx, field, val) {\n  const item = SALE_CART[idx];\n  if (!item) return;\n  const sku = STATE.skus.find(s => s.id === item.skuId);\n  if (field === 'qty') {\n    const q = Math.round(Number(val));\n    if (!q || q <= 0) return;\n    if (sku && q > sku.current) {\n      toast(`Max available stock ${sku.current} pcs hai!`, false);\n      renderSaleCart();\n      return;\n    }\n    item.qty = q;\n  } else if (field === 'rate') {\n    item.rate = Math.max(0, Number(val) || 0);\n  }\n  item.amount = item.qty * item.rate;\n  renderSaleCart();\n  renderMultiSkuGrid();\n}\n\nfunction clearSaleCart() {\n  if (!SALE_CART.length) return;\n  if (!confirm('Poora current bill clear karna hai?')) return;\n  SALE_CART = [];\n  renderSaleCart();\n  renderMultiSkuGrid();\n}\n\nfunction removeCartItem(idx) {\n  SALE_CART.splice(idx, 1);\n  renderSaleCart();\n  renderMultiSkuGrid();\n}\n\nfunction renderSaleCart() {\n  const tbody = document.getElementById('saleCartBody');\n  const linesCountEl = document.getElementById('cartSkuLinesCount');\n  const footerSkuEl = document.getElementById('cartSkuCountFooter');\n  if (linesCountEl) linesCountEl.textContent = SALE_CART.length;\n  if (footerSkuEl) footerSkuEl.textContent = SALE_CART.length;\n\n  if (!SALE_CART.length) {\n    tbody.innerHTML = '<tr><td colspan=\"6\" class=\"text-center py-4 text-slate-400\">Abhi bill me koi item add nahi hua hai. Upar se 1 ya kai SKUs ek saath add karein.</td></tr>';\n    document.getElementById('cartTotalQty').textContent = '0';\n    document.getElementById('cartGrandTotal').textContent = '\u20b90.00';\n    return;\n  }\n  let tQty = 0, tAmt = 0;\n  tbody.innerHTML = SALE_CART.map((item, idx) => {\n    tQty += item.qty; tAmt += item.amount;\n    return `<tr>\n      <td class=\"px-3 py-2 font-bold text-blue-700 whitespace-nowrap\">${esc(item.srNo)}</td>\n      <td class=\"px-3 py-2 font-semibold\">${esc(item.itemName)}</td>\n      <td class=\"px-3 py-2 text-center\">\n        <input type=\"number\" min=\"1\" value=\"${item.qty}\" onchange=\"updateCartLine(${idx},'qty',this.value)\" class=\"w-20 px-2 py-1 border border-slate-300 rounded text-center font-bold text-xs sm:text-sm\" />\n      </td>\n      <td class=\"px-3 py-2 text-right\">\n        <input type=\"number\" min=\"0\" step=\"0.01\" value=\"${item.rate}\" onchange=\"updateCartLine(${idx},'rate',this.value)\" class=\"w-24 px-2 py-1 border border-slate-300 rounded text-right text-xs sm:text-sm\" />\n      </td>\n      <td class=\"px-3 py-2 text-right font-bold\">\u20b9${item.amount.toFixed(2)}</td>\n      <td class=\"px-3 py-2 text-center\"><button type=\"button\" onclick=\"removeCartItem(${idx})\" class=\"text-rose-600 hover:text-rose-800\"><i class=\"fa-solid fa-trash\"></i></button></td>\n    </tr>`;\n  }).join('');\n  document.getElementById('cartTotalQty').textContent = tQty;\n  document.getElementById('cartGrandTotal').textContent = '\u20b9' + tAmt.toFixed(2);\n}\n\nasync function submitCustomerSale() {\n  const customerName = document.getElementById('saleCustName').value.trim();\n  const mobile = document.getElementById('saleCustMobile').value.trim();\n  const city = document.getElementById('saleCustCity').value.trim();\n  const remark = document.getElementById('saleRemark').value.trim() || '-';\n\n  if (!customerName) return toast('Customer ka naam likhein.', false);\n  if (!SALE_CART.length) return toast('Kam se kam 1 SKU bill me add karein.', false);\n\n  try {\n    const res = await apiCall('customer_sale', { customerName, mobile, city, remark, items: SALE_CART });\n    const copy = [...SALE_CART];\n    SALE_CART = [];\n    renderSaleCart();\n    document.getElementById('saleRemark').value = '';\n    toast(res.message, true);\n    await syncData(false);\n    if (confirm('Sale save ho gayi! Kya aap iska Dispatch Slip print karna chahte hain?')) {\n      printDispatchSlip(customerName, mobile, city, remark, nowFormatted(), copy);\n    }\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction printDispatchSlip(cust, mob, city, rem, dt, items) {\n  const area = document.getElementById('printSlipArea');\n  const totalQty = items.reduce((a, b) => a + b.qty, 0);\n  const totalAmt = items.reduce((a, b) => a + b.amount, 0);\n  area.innerHTML = `\n    <div style=\"border:2px solid #000; padding:16px;\">\n      <h2 style=\"margin:0; text-align:center; font-size:20px;\">DISPATCH / SALE SLIP</h2>\n      <hr style=\"margin:10px 0;\">\n      <p style=\"margin:4px 0;\"><b>Date:</b> ${esc(dt)} &nbsp;&nbsp; <b>Entry By:</b> ${esc(CURRENT_USER.name)}</p>\n      <p style=\"margin:4px 0;\"><b>Customer:</b> ${esc(cust)} &nbsp;|&nbsp; <b>Mobile:</b> ${esc(mob)} &nbsp;|&nbsp; <b>City:</b> ${esc(city)}</p>\n      <p style=\"margin:4px 0;\"><b>Remark / Bill No:</b> ${esc(rem)}</p>\n      <table style=\"width:100%; border-collapse:collapse; margin-top:12px; font-size:13px;\" border=\"1\">\n        <thead><tr style=\"background:#eee;\">\n          <th style=\"padding:6px;\">Code</th><th style=\"padding:6px;\">Item Name</th><th style=\"padding:6px;\">Qty</th><th style=\"padding:6px;\">Rate</th><th style=\"padding:6px;\">Total</th>\n        </tr></thead>\n        <tbody>\n          ${items.map((i, idx) => `<tr>\n            <td style=\"padding:6px; text-align:center;\"><b>${esc(i.srNo)}</b></td>\n            <td style=\"padding:6px;\">${esc(i.itemName)}</td>\n            <td style=\"padding:6px; text-align:center;\">${i.qty}</td>\n            <td style=\"padding:6px; text-align:right;\">${i.rate.toFixed(2)}</td>\n            <td style=\"padding:6px; text-align:right;\">${i.amount.toFixed(2)}</td>\n          </tr>`).join('')}\n        </tbody>\n      </table>\n      <p style=\"text-align:right; font-weight:bold; margin-top:12px;\">Total Qty: ${totalQty} pcs &nbsp;|&nbsp; Grand Total: \u20b9${totalAmt.toFixed(2)}</p>\n    </div>`;\n  window.print();\n}\n\n// =========================================================================\n// [UI RENDERING & DISPLAY BOARD]\n// =========================================================================\nfunction esc(str) {\n  return String(str ?? '').replace(/[&<>\"']/g, m => ({ '&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;' }[m]));\n}\nfunction nowFormatted() {\n  const d = new Date(), p = n => String(n).padStart(2, '0');\n  return `${p(d.getDate())}-${p(d.getMonth() + 1)}-${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`;\n}\nfunction todayISO() {\n  const d = new Date();\n  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;\n}\n\nfunction renderAllUI() {\n  updateKPIs();\n  updateDatalistsAndCategories();\n  renderStockTable();\n  renderMultiSkuGrid();\n  renderCustomerDirectory();\n  renderSalesReport();\n  renderAuditLogs();\n  renderAdminUsers();\n  if (!document.getElementById('displayModeOverlay').classList.contains('hidden')) renderDisplayBoard();\n}\n\nfunction updateKPIs() {\n  document.getElementById('kpiSkus').textContent = STATE.skus.length;\n  let totalStock = 0, low = 0;\n  STATE.skus.forEach(s => {\n    totalStock += Number(s.current || 0);\n    if (Number(s.current || 0) <= Number(s.minAlert || 0)) low++;\n  });\n  document.getElementById('kpiStock').textContent = totalStock.toLocaleString('en-IN');\n  document.getElementById('kpiLow').textContent = low;\n  document.getElementById('kpiSales').textContent = STATE.sales.length;\n}\n\nfunction updateDatalistsAndCategories() {\n  const sorted = [...STATE.skus].sort((a, b) => String(a.srNo).localeCompare(String(b.srNo), undefined, { numeric: true }));\n  document.getElementById('skuDatalist').innerHTML = sorted.map(s => `<option value=\"${esc(formatSkuChoice(s))}\">Stock: ${s.current} pcs</option>`).join('');\n  document.getElementById('customerDatalist').innerHTML = STATE.customers.map(c => `<option value=\"${esc(c.name)}\">${esc(c.city || '')}</option>`).join('');\n\n  const catSel = document.getElementById('stockCatFilter');\n  const prevCat = catSel.value;\n  const cats = [...new Set(STATE.skus.map(s => s.category || 'General'))].sort();\n  const catOpts = '<option value=\"\">All Categories</option>' + cats.map(c => `<option value=\"${esc(c)}\">${esc(c)}</option>`).join('');\n  catSel.innerHTML = catOpts;\n  catSel.value = prevCat;\n  const multiCat = document.getElementById('multiSkuCat');\n  if (multiCat) {\n    const prevM = multiCat.value;\n    multiCat.innerHTML = catOpts;\n    multiCat.value = prevM;\n  }\n}\n\nfunction renderStockTable() {\n  const q = document.getElementById('stockSearch').value.trim().toLowerCase();\n  const cat = document.getElementById('stockCatFilter').value;\n  const isAdmin = CURRENT_USER && CURRENT_USER.role === 'Admin';\n  const canWrite = CURRENT_USER && (CURRENT_USER.role === 'Admin' || CURRENT_USER.role === 'Staff');\n\n  const filtered = [...STATE.skus]\n    .sort((a, b) => String(a.srNo).localeCompare(String(b.srNo), undefined, { numeric: true }))\n    .filter(s => (!q || s.itemName.toLowerCase().includes(q) || String(s.srNo).toLowerCase().includes(q)) && (!cat || (s.category || 'General') === cat));\n\n  const tbody = document.getElementById('stockTableBody');\n  if (!filtered.length) {\n    tbody.innerHTML = '<tr><td colspan=\"10\" class=\"text-center py-8 text-slate-400\">Koi SKU nahi mila. Upar <b>\"Load All 53 Screenshot SKUs\"</b> par click karein!</td></tr>';\n    updateBulkDeleteBtn();\n    return;\n  }\n\n  tbody.innerHTML = filtered.map(s => {\n    const isOut = s.current <= 0, isLow = s.current > 0 && s.current <= s.minAlert;\n    const isChecked = SELECTED_SKU_IDS.has(s.id);\n    const badge = isOut\n      ? '<span class=\"px-2 py-0.5 rounded-full text-[11px] font-bold bg-rose-100 text-rose-700\">OUT</span>'\n      : isLow\n        ? '<span class=\"px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-100 text-amber-800\">LOW</span>'\n        : '<span class=\"px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-100 text-emerald-700\">OK</span>';\n    return `<tr class=\"${isOut ? 'bg-rose-50/70' : isLow ? 'bg-amber-50/50' : 'hover:bg-slate-50'}\">\n      <td class=\"px-2 py-2 text-center ${isAdmin ? '' : 'hidden'}\">\n        <input type=\"checkbox\" ${isChecked ? 'checked' : ''} onchange=\"toggleSkuSelection('${s.id}', this.checked)\" class=\"w-4 h-4 accent-rose-600 cursor-pointer\" />\n      </td>\n      <td class=\"px-3 py-2 font-bold text-blue-700 whitespace-nowrap\">${esc(s.srNo)}</td>\n      <td class=\"px-3 py-2 font-bold text-slate-800\">${esc(s.itemName)}</td>\n      <td class=\"px-3 py-2 text-slate-600\">${esc(s.category)}</td>\n      <td class=\"px-3 py-2 text-center\">${s.opening}</td>\n      <td class=\"px-3 py-2 text-center text-emerald-700 font-semibold\">+${s.totalIn}</td>\n      <td class=\"px-3 py-2 text-center text-rose-600 font-semibold\">-${s.totalOut}</td>\n      <td class=\"px-3 py-2 text-center font-extrabold text-base text-slate-900\">${s.current}</td>\n      <td class=\"px-3 py-2 text-center\">${badge}</td>\n      <td class=\"px-3 py-2 text-center ${canWrite ? '' : 'hidden'}\">\n        <div class=\"inline-flex gap-1\">\n          <button onclick=\"inlineQuickAdjust('${s.id}','PLUS')\" class=\"px-2 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded text-xs font-bold\" title=\"Stock Plus\">+</button>\n          <button onclick=\"inlineQuickAdjust('${s.id}','MINUS')\" class=\"px-2 py-1 bg-amber-600 hover:bg-amber-700 text-white rounded text-xs font-bold\" title=\"Stock Minus\">-</button>\n          <button onclick=\"openEditSkuModal('${s.id}')\" class=\"px-2 py-1 bg-blue-600 hover:bg-blue-700 text-white rounded text-xs font-bold\" title=\"Edit Code / SKU\"><i class=\"fa-solid fa-pen\"></i></button>\n          ${isAdmin ? `<button onclick=\"deleteSingleSku('${s.id}')\" class=\"px-2 py-1 bg-rose-600 hover:bg-rose-700 text-white rounded text-xs font-bold\" title=\"Delete SKU (Admin)\"><i class=\"fa-solid fa-trash\"></i></button>` : ''}\n        </div>\n      </td>\n    </tr>`;\n  }).join('');\n  updateBulkDeleteBtn();\n}\n\nfunction renderCustomerDirectory() {\n  const q = document.getElementById('custDirSearch').value.trim().toLowerCase();\n  const map = {};\n  STATE.customers.forEach(c => { map[c.name.toLowerCase()] = { name: c.name, mobile: c.mobile || '-', city: c.city || '-', count: 0, qty: 0, total: 0 }; });\n  STATE.sales.forEach(s => {\n    const k = String(s.customerName || '').toLowerCase();\n    if (!map[k]) map[k] = { name: s.customerName, mobile: s.mobile || '-', city: s.city || '-', count: 0, qty: 0, total: 0 };\n    map[k].count += 1; map[k].qty += Number(s.qty || 0); map[k].total += Number(s.total || 0);\n  });\n  const list = Object.values(map).filter(c => !q || c.name.toLowerCase().includes(q) || c.city.toLowerCase().includes(q)).sort((a, b) => b.qty - a.qty);\n  const tbody = document.getElementById('custDirBody');\n  if (!list.length) {\n    tbody.innerHTML = '<tr><td colspan=\"7\" class=\"text-center py-5 text-slate-400\">Abhi koi customer sale entry nahi hui hai.</td></tr>';\n    return;\n  }\n  tbody.innerHTML = list.map(c => `<tr>\n    <td class=\"px-3 py-2 font-bold text-slate-800\">${esc(c.name)}</td>\n    <td class=\"px-3 py-2\">${esc(c.mobile)}</td>\n    <td class=\"px-3 py-2\">${esc(c.city)}</td>\n    <td class=\"px-3 py-2 text-center\">${c.count}</td>\n    <td class=\"px-3 py-2 text-center font-bold text-blue-700\">${c.qty}</td>\n    <td class=\"px-3 py-2 text-right font-bold text-emerald-700\">\u20b9${c.total.toFixed(2)}</td>\n    <td class=\"px-3 py-2 text-center\">\n      <button onclick=\"exportSingleCustomerExcel('${esc(c.name).replace(/'/g, \"\\\\'\")}')\" class=\"px-2.5 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded text-xs font-semibold\">\n        <i class=\"fa-solid fa-file-excel mr-1\"></i>Excel\n      </button>\n    </td>\n  </tr>`).join('');\n}\n\nfunction getFilteredSales() {\n  const q = document.getElementById('repSearch').value.trim().toLowerCase();\n  const from = document.getElementById('repFromDate').value;\n  const to = document.getElementById('repToDate').value;\n  return STATE.sales.filter(s => {\n    const matchQ = !q || String(s.customerName).toLowerCase().includes(q) || String(s.itemName).toLowerCase().includes(q) || String(s.srNo || '').toLowerCase().includes(q) || String(s.entryBy).toLowerCase().includes(q);\n    const matchFrom = !from || (s.dateISO && s.dateISO >= from);\n    const matchTo = !to || (s.dateISO && s.dateISO <= to);\n    return matchQ && matchFrom && matchTo;\n  });\n}\n\nfunction renderSalesReport() {\n  const list = getFilteredSales();\n  const tbody = document.getElementById('salesReportBody');\n  if (!list.length) {\n    tbody.innerHTML = '<tr><td colspan=\"10\" class=\"text-center py-6 text-slate-400\">Koi matching sales record nahi mila.</td></tr>';\n    return;\n  }\n  tbody.innerHTML = list.map(s => `<tr class=\"hover:bg-slate-50\">\n    <td class=\"px-3 py-2 whitespace-nowrap text-xs\">${esc(s.dateTime)}</td>\n    <td class=\"px-3 py-2 font-bold\">${esc(s.customerName)}</td>\n    <td class=\"px-3 py-2\">${esc(s.city || '-')}</td>\n    <td class=\"px-3 py-2 font-bold text-blue-700\">${esc(s.srNo || '-')}</td>\n    <td class=\"px-3 py-2\">${esc(s.itemName)}</td>\n    <td class=\"px-3 py-2 text-center font-bold text-purple-700\">${s.qty}</td>\n    <td class=\"px-3 py-2 text-right\">${Number(s.rate || 0).toFixed(2)}</td>\n    <td class=\"px-3 py-2 text-right font-bold\">\u20b9${Number(s.total || 0).toFixed(2)}</td>\n    <td class=\"px-3 py-2 text-xs text-slate-600\">${esc(s.remark || '-')}</td>\n    <td class=\"px-3 py-2 text-xs text-slate-500\">${esc(s.entryBy)}</td>\n  </tr>`).join('');\n}\n\nfunction clearReportFilters() {\n  document.getElementById('repSearch').value = '';\n  document.getElementById('repFromDate').value = '';\n  document.getElementById('repToDate').value = '';\n  renderSalesReport();\n}\n\nfunction renderAuditLogs() {\n  const tbody = document.getElementById('auditLogsBody');\n  if (!STATE.logs.length) {\n    tbody.innerHTML = '<tr><td colspan=\"8\" class=\"text-center py-5 text-slate-400\">Abhi koi activity log nahi hai.</td></tr>';\n    return;\n  }\n  tbody.innerHTML = STATE.logs.slice(0, 150).map(l => {\n    const color = l.type === 'PLUS' || l.type === 'OPENING' ? 'text-emerald-700' : 'text-rose-600';\n    return `<tr>\n      <td class=\"px-3 py-2 whitespace-nowrap text-xs\">${esc(l.dateTime)}</td>\n      <td class=\"px-3 py-2 font-bold text-blue-700\">${esc(l.srNo || '-')}</td>\n      <td class=\"px-3 py-2 font-semibold\">${esc(l.itemName)}</td>\n      <td class=\"px-3 py-2 text-center font-bold ${color}\">${esc(l.type)}</td>\n      <td class=\"px-3 py-2 text-center font-bold\">${l.qty}</td>\n      <td class=\"px-3 py-2 text-center font-bold\">${l.balanceAfter}</td>\n      <td class=\"px-3 py-2 text-xs\">${esc(l.remark)}</td>\n      <td class=\"px-3 py-2 text-xs text-slate-500\">${esc(l.entryBy)}</td>\n    </tr>`;\n  }).join('');\n}\n\nfunction toggleDisplayMode(show) {\n  document.getElementById('displayModeOverlay').classList.toggle('hidden', !show);\n  if (show) renderDisplayBoard();\n}\n\nfunction renderDisplayBoard() {\n  const q = document.getElementById('displaySearch').value.trim().toLowerCase();\n  const sorted = [...STATE.skus]\n    .sort((a, b) => String(a.srNo).localeCompare(String(b.srNo), undefined, { numeric: true }))\n    .filter(s => !q || s.itemName.toLowerCase().includes(q) || String(s.srNo).toLowerCase().includes(q));\n  document.getElementById('displayLastSync').textContent = 'Last Synced: ' + nowFormatted();\n  document.getElementById('displayBoardBody').innerHTML = sorted.map(s => {\n    const isOut = s.current <= 0, isLow = s.current > 0 && s.current <= s.minAlert;\n    const status = isOut\n      ? '<span class=\"px-3 py-1 rounded-full bg-rose-600 text-white text-xs font-bold\">OUT OF STOCK</span>'\n      : isLow\n        ? '<span class=\"px-3 py-1 rounded-full bg-amber-500 text-slate-900 text-xs font-bold\">LOW STOCK</span>'\n        : '<span class=\"px-3 py-1 rounded-full bg-emerald-600 text-white text-xs font-bold\">AVAILABLE</span>';\n    return `<tr class=\"hover:bg-slate-800/60\">\n      <td class=\"px-4 py-3 text-slate-400 font-bold\">${esc(s.srNo)}</td>\n      <td class=\"px-4 py-3 font-bold text-white\">${esc(s.itemName)}</td>\n      <td class=\"px-4 py-3 text-slate-300\">${esc(s.category)}</td>\n      <td class=\"px-4 py-3 text-center font-extrabold text-2xl ${isOut ? 'text-rose-400' : isLow ? 'text-amber-300' : 'text-emerald-400'}\">${s.current}</td>\n      <td class=\"px-4 py-3 text-center\">${status}</td>\n    </tr>`;\n  }).join('');\n}\n\n// =========================================================================\n// [ADMIN & EXPORTS]\n// =========================================================================\nfunction renderAdminUsers() {\n  if (!CURRENT_USER || CURRENT_USER.role !== 'Admin') return;\n  document.getElementById('adminUsersBody').innerHTML = STATE.users.map(u => {\n    const isMe = u.uid === CURRENT_USER.uid;\n    return `<tr>\n      <td class=\"px-3 py-2 font-bold\">${esc(u.name)} ${isMe ? '<span class=\"text-[10px] bg-blue-100 text-blue-700 px-1.5 py-0.5 rounded\">YOU</span>' : ''}</td>\n      <td class=\"px-3 py-2 text-xs\">${esc(u.email)}</td>\n      <td class=\"px-3 py-2\">\n        <select onchange=\"updateUserField('${u.uid}','role',this.value)\" ${isMe ? 'disabled' : ''} class=\"px-2 py-1 border rounded text-xs font-semibold\">\n          <option value=\"Admin\" ${u.role === 'Admin' ? 'selected' : ''}>Admin</option>\n          <option value=\"Staff\" ${u.role === 'Staff' ? 'selected' : ''}>Staff</option>\n          <option value=\"Viewer\" ${u.role === 'Viewer' ? 'selected' : ''}>Viewer</option>\n        </select>\n      </td>\n      <td class=\"px-3 py-2\">\n        <select onchange=\"updateUserField('${u.uid}','status',this.value)\" ${isMe ? 'disabled' : ''} class=\"px-2 py-1 border rounded text-xs font-semibold\">\n          <option value=\"Active\" ${u.status !== 'Inactive' ? 'selected' : ''}>Active</option>\n          <option value=\"Inactive\" ${u.status === 'Inactive' ? 'selected' : ''}>Inactive</option>\n        </select>\n      </td>\n    </tr>`;\n  }).join('');\n}\n\nasync function updateUserField(uid, field, value) {\n  try {\n    await apiCall('update_user', { uid, [field]: value });\n    toast('User permission updated!', true);\n    await syncData(false);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nasync function saveSignupLock() {\n  const locked = document.getElementById('toggleSignupLock').checked;\n  try {\n    await apiCall('set_signup_lock', { locked });\n    toast(locked ? 'Public Sign-Up LOCKED!' : 'Public Sign-Up UNLOCKED!', true);\n  } catch (err) {\n    toast(err.message, false);\n  }\n}\n\nfunction exportStockOnlyExcel() {\n  const rows = STATE.skus.map(s => ({ 'CODE': s.srNo, 'ITEM NAME': s.itemName, 'Category': s.category, 'Opening': s.opening, 'Total (+)': s.totalIn, 'Total (-)': s.totalOut, 'Remaining Stock': s.current, 'Min Alert': s.minAlert, 'Updated': s.updatedAt }));\n  const wb = XLSX.utils.book_new();\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Live_Stock');\n  XLSX.writeFile(wb, `Live_Stock_${todayISO()}.xlsx`);\n}\n\nfunction exportFilteredSalesExcel() {\n  const list = getFilteredSales();\n  if (!list.length) return toast('Koi sales record nahi hai.', false);\n  const rows = list.map(s => ({ 'Date Time': s.dateTime, 'Customer': s.customerName, 'Mobile': s.mobile, 'City': s.city, 'CODE': s.srNo, 'Item': s.itemName, 'Qty': s.qty, 'Rate': s.rate, 'Total': s.total, 'Remark': s.remark, 'Entry By': s.entryBy }));\n  const wb = XLSX.utils.book_new();\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Customer_Sales');\n  XLSX.writeFile(wb, `Customer_Sales_${todayISO()}.xlsx`);\n}\n\nfunction exportSingleCustomerExcel(custName) {\n  const list = STATE.sales.filter(s => String(s.customerName).toLowerCase() === custName.toLowerCase());\n  const rows = list.map(s => ({ 'Date Time': s.dateTime, 'Customer': s.customerName, 'Item': s.itemName, 'Qty': s.qty, 'Rate': s.rate, 'Total': s.total, 'Remark': s.remark, 'Entry By': s.entryBy }));\n  const wb = XLSX.utils.book_new();\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Customer_History');\n  XLSX.writeFile(wb, `Customer_${custName.replace(/[^a-z0-9]/gi, '_')}_${todayISO()}.xlsx`);\n}\n\nfunction exportMasterExcel() {\n  const wb = XLSX.utils.book_new();\n  const s1 = STATE.skus.map(s => ({ 'CODE': s.srNo, 'ITEM NAME': s.itemName, 'Category': s.category, 'Opening': s.opening, 'Total (+)': s.totalIn, 'Total (-)': s.totalOut, 'Remaining Stock': s.current, 'Min Alert': s.minAlert, 'Updated': s.updatedAt }));\n  const s2 = STATE.sales.map(s => ({ 'Date Time': s.dateTime, 'Customer': s.customerName, 'Mobile': s.mobile, 'City': s.city, 'Item': s.itemName, 'Qty': s.qty, 'Rate': s.rate, 'Total': s.total, 'Remark': s.remark, 'Entry By': s.entryBy }));\n  const s3 = STATE.customers.map(c => ({ 'Customer Name': c.name, 'Mobile': c.mobile, 'City': c.city }));\n  const s4 = STATE.logs.map(l => ({ 'Date Time': l.dateTime, 'SKU': l.itemName, 'Type': l.type, 'Qty': l.qty, 'Balance After': l.balanceAfter, 'Remark': l.remark, 'Entry By': l.entryBy }));\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(s1.length ? s1 : [{}]), 'Live_Stock');\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(s2.length ? s2 : [{}]), 'Customer_Sales');\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(s3.length ? s3 : [{}]), 'Customers');\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(s4.length ? s4 : [{}]), 'Stock_Audit_Logs');\n  XLSX.writeFile(wb, `StockFlow_Master_${todayISO()}.xlsx`);\n}\n\nfunction downloadBulkTemplateExcel() {\n  const sample = (window.STOCKFLOW_PRESET_SKUS || []).slice(0, 10).map(x => ({ 'CODE': x.srNo, 'ITEM NAME': x.itemName, 'CATEGORY': x.category, 'OPENING STOCK': 100, 'MIN ALERT': x.minAlert, 'RATE': x.rate }));\n  const wb = XLSX.utils.book_new();\n  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sample), 'Bulk_SKUs_Template');\n  XLSX.writeFile(wb, 'Sample_Bulk_SKU_Upload.xlsx');\n}\n\nfunction downloadJsonBackup() {\n  const payload = { exportedAt: new Date().toISOString(), exportedBy: CURRENT_USER?.email || 'admin', data: { skus: STATE.skus, customers: STATE.customers, sales: STATE.sales, logs: STATE.logs } };\n  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });\n  const a = document.createElement('a');\n  a.href = URL.createObjectURL(blob);\n  a.download = `StockFlow_Cloudflare_Backup_${todayISO()}.json`;\n  a.click();\n  toast('Full JSON Backup download ho gaya!', true);\n}\n\nasync function restoreJsonBackup(e) {\n  const file = e.target.files[0];\n  if (!file) return;\n  if (!confirm('Kya aap sure hain? Backup file ka data Cloudflare D1 me restore hoga.')) return;\n  try {\n    const parsed = JSON.parse(await file.text());\n    const res = await apiCall('restore_backup', { data: parsed.data || parsed });\n    toast(res.message, true);\n    await syncData(false);\n  } catch (err) {\n    toast('Restore error: ' + err.message, false);\n  }\n  e.target.value = '';\n}\n\nfunction switchTab(tabId, btn) {\n  document.querySelectorAll('.tab-panel').forEach(p => p.classList.add('hidden'));\n  document.getElementById(tabId).classList.remove('hidden');\n  document.querySelectorAll('.nav-tab').forEach(b => { b.classList.remove('tab-active'); b.classList.add('tab-inactive'); });\n  btn.classList.remove('tab-inactive');\n  btn.classList.add('tab-active');\n}\n\nfunction toast(msg, ok = true) {\n  const box = document.getElementById('toastBox');\n  const div = document.createElement('div');\n  div.className = `px-4 py-3 rounded-xl shadow-lg text-xs sm:text-sm font-semibold text-white flex items-center gap-2 ${ok ? 'bg-emerald-600' : 'bg-rose-600'}`;\n  div.innerHTML = `<i class=\"fa-solid ${ok ? 'fa-circle-check' : 'fa-circle-exclamation'}\"></i><span>${esc(msg)}</span>`;\n  box.appendChild(div);\n  setTimeout(() => div.remove(), 4200);\n}\n\nwindow.addEventListener('DOMContentLoaded', initApp);\n</script>\n</body>\n</html>\n";

// =========================================================================
// StockFlow Pro — Cloudflare Pages Function + D1 Backend (/api)
// Zero Firebase, Zero CLI, 100% Free on Cloudflare Pages + D1
// Required Cloudflare Binding: D1 Database -> Variable Name: DB
// =========================================================================

const JSON_HEADERS = {
  "Content-Type": "application/json; charset=utf-8",
  "Cache-Control": "no-store"
};

function ok(data = {}, status = 200) {
  return new Response(JSON.stringify({ ok: true, ...data }), { status, headers: JSON_HEADERS });
}

function fail(message, status = 400, extra = {}) {
  return new Response(JSON.stringify({ ok: false, error: message, ...extra }), { status, headers: JSON_HEADERS });
}

// Crypto Helpers (Web Crypto API built into Cloudflare Workers)
async function sha256Hex(text) {
  const bytes = new TextEncoder().encode(text);
  const hash = await crypto.subtle.digest("SHA-256", bytes);
  return Array.from(new Uint8Array(hash)).map(b => b.toString(16).padStart(2, "0")).join("");
}

async function hashPassword(password, salt) {
  return await sha256Hex(`${salt}:${password}:stockflow_v1`);
}

function toBase64Url(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = "";
  bytes.forEach(b => (bin += String.fromCharCode(b)));
  return btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function fromBase64Url(b64) {
  const norm = b64.replace(/-/g, "+").replace(/_/g, "/") + "==".slice(0, (4 - (b64.length % 4)) % 4);
  const bin = atob(norm);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new TextDecoder().decode(bytes);
}

async function signToken(payloadObj, secret) {
  const body = toBase64Url(JSON.stringify(payloadObj));
  const sig = await sha256Hex(`${body}.${secret}`);
  return `${body}.${sig}`;
}

async function verifyToken(token, secret) {
  if (!token || !token.includes(".")) return null;
  const [body, sig] = token.split(".");
  const expected = await sha256Hex(`${body}.${secret}`);
  if (sig !== expected) return null;
  try {
    const payload = JSON.parse(fromBase64Url(body));
    if (payload.exp && Date.now() > payload.exp) return null;
    return payload;
  } catch {
    return null;
  }
}

function nowIST() {
  const d = new Date(Date.now() + 5.5 * 60 * 60 * 1000);
  const p = n => String(n).padStart(2, "0");
  return {
    dateTime: `${p(d.getUTCDate())}-${p(d.getUTCMonth() + 1)}-${d.getUTCFullYear()} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`,
    dateISO: `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`,
    ts: Date.now()
  };
}

function slugId(prefix, text) {
  const clean = String(text || "").toLowerCase().replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "").slice(0, 64);
  return `${prefix}_${clean || "item"}_${Math.floor(Math.random() * 10000)}`;
}

// Auto-initialize all SQLite tables on first request
let SCHEMA_READY = false;
async function ensureSchema(db) {
  if (SCHEMA_READY) return;
  await db.batch([
    db.prepare(`CREATE TABLE IF NOT EXISTS settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS users (
      uid TEXT PRIMARY KEY,
      email TEXT UNIQUE NOT NULL,
      name TEXT NOT NULL,
      password_hash TEXT NOT NULL,
      salt TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'Staff',
      status TEXT NOT NULL DEFAULT 'Active',
      created_at INTEGER NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS skus (
      id TEXT PRIMARY KEY,
      sr_no TEXT NOT NULL,
      item_name TEXT UNIQUE NOT NULL,
      category TEXT NOT NULL DEFAULT 'General',
      opening INTEGER NOT NULL DEFAULT 0,
      total_in INTEGER NOT NULL DEFAULT 0,
      total_out INTEGER NOT NULL DEFAULT 0,
      current_stock INTEGER NOT NULL DEFAULT 0 CHECK(current_stock >= 0),
      min_alert INTEGER NOT NULL DEFAULT 20,
      rate REAL NOT NULL DEFAULT 0,
      updated_at TEXT NOT NULL,
      updated_ts INTEGER NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS customers (
      id TEXT PRIMARY KEY,
      name TEXT UNIQUE NOT NULL,
      mobile TEXT DEFAULT '',
      city TEXT DEFAULT '',
      created_by TEXT DEFAULT '',
      updated_at TEXT NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS sales (
      id TEXT PRIMARY KEY,
      date_time TEXT NOT NULL,
      date_iso TEXT NOT NULL,
      timestamp INTEGER NOT NULL,
      customer_name TEXT NOT NULL,
      mobile TEXT DEFAULT '',
      city TEXT DEFAULT '',
      sr_no TEXT DEFAULT '',
      item_name TEXT NOT NULL,
      qty INTEGER NOT NULL,
      rate REAL NOT NULL DEFAULT 0,
      total REAL NOT NULL DEFAULT 0,
      remark TEXT DEFAULT '-',
      entry_by TEXT NOT NULL
    )`),
    db.prepare(`CREATE TABLE IF NOT EXISTS stock_logs (
      id TEXT PRIMARY KEY,
      date_time TEXT NOT NULL,
      date_iso TEXT NOT NULL,
      timestamp INTEGER NOT NULL,
      sr_no TEXT DEFAULT '',
      item_name TEXT NOT NULL,
      type TEXT NOT NULL,
      qty INTEGER NOT NULL,
      balance_after INTEGER NOT NULL,
      remark TEXT DEFAULT '-',
      entry_by TEXT NOT NULL
    )`)
  ]);
  SCHEMA_READY = true;
}

async function getSetting(db, key, fallback = null) {
  const row = await db.prepare("SELECT value FROM settings WHERE key = ?").bind(key).first();
  return row ? row.value : fallback;
}

async function getSecret(db) {
  let sec = await getSetting(db, "auth_secret");
  if (!sec) {
    sec = crypto.randomUUID() + "-" + crypto.randomUUID();
    await db.prepare("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)").bind("auth_secret", sec).run();
    sec = await getSetting(db, "auth_secret");
  }
  return sec;
}

async function getAuthUser(request, db) {
  const auth = request.headers.get("Authorization") || "";
  if (!auth.startsWith("Bearer ")) return null;
  const token = auth.slice(7).trim();
  const secret = await getSecret(db);
  const payload = await verifyToken(token, secret);
  if (!payload || !payload.uid) return null;
  const user = await db.prepare("SELECT uid, email, name, role, status FROM users WHERE uid = ?").bind(payload.uid).first();
  if (!user || user.status === "Inactive") return null;
  return user;
}

async function handleApi(request, env) {

  if (request.method === "OPTIONS") {
    return new Response(null, { status: 204, headers: JSON_HEADERS });
  }

  const db = env.DB;
  if (!db) {
    return fail(
      "Cloudflare D1 database binding 'DB' set nahi hai. Cloudflare Worker (j-b-plastic) -> Settings -> Bindings -> Add -> D1 database me Variable name 'DB' select karke Save/Deploy karein.",
      503,
      { code: "NO_DB_BINDING" }
    );
  }

  try {
    await ensureSchema(db);
  } catch (err) {
    return fail("Database init error: " + err.message, 500);
  }

  const url = new URL(request.url);
  const action = url.searchParams.get("action") || "";

  // Health / Public status endpoint
  if (request.method === "GET" && action === "health") {
    const signupLocked = (await getSetting(db, "signup_locked", "0")) === "1";
    const userCountRow = await db.prepare("SELECT COUNT(*) AS cnt FROM users").first();
    return ok({
      connected: true,
      signupLocked,
      hasAdmin: Number(userCountRow?.cnt || 0) > 0
    });
  }

  let body = {};
  if (request.method === "POST") {
    try {
      body = await request.json();
    } catch {
      return fail("Invalid JSON request body.");
    }
  }

  const act = action || body.action || "";

  // ==================== PUBLIC AUTH ROUTES ====================
  if (act === "signup") {
    const email = String(body.email || "").trim().toLowerCase();
    const password = String(body.password || "");
    const name = String(body.name || "").trim() || email.split("@")[0];

    if (!email || !email.includes("@")) return fail("Sahi Email ID dalein.");
    if (password.length < 6) return fail("Password kam se kam 6 characters ka hona chahiye.");

    const locked = (await getSetting(db, "signup_locked", "0")) === "1";
    const countRow = await db.prepare("SELECT COUNT(*) AS cnt FROM users").first();
    const isFirstUser = Number(countRow?.cnt || 0) === 0;

    if (locked && !isFirstUser) {
      return fail("Admin ne naya Sign-Up lock kar rakha hai.", 403);
    }

    const exists = await db.prepare("SELECT uid FROM users WHERE email = ?").bind(email).first();
    if (exists) return fail("Ye Email ID pehle se registered hai.");

    const uid = "u_" + crypto.randomUUID().replace(/-/g, "").slice(0, 16);
    const salt = crypto.randomUUID();
    const pwHash = await hashPassword(password, salt);
    const role = isFirstUser ? "Admin" : "Staff";

    await db.prepare(
      "INSERT INTO users (uid, email, name, password_hash, salt, role, status, created_at) VALUES (?, ?, ?, ?, ?, ?, 'Active', ?)"
    ).bind(uid, email, name, pwHash, salt, role, Date.now()).run();

    const secret = await getSecret(db);
    const token = await signToken({ uid, exp: Date.now() + 1000 * 60 * 60 * 24 * 14 }, secret);
    return ok({ token, user: { uid, email, name, role, status: "Active" } });
  }

  if (act === "login") {
    const email = String(body.email || "").trim().toLowerCase();
    const password = String(body.password || "");
    const u = await db.prepare("SELECT * FROM users WHERE email = ?").bind(email).first();
    if (!u) return fail("Galat Email ID ya Password!", 401);
    if (u.status === "Inactive") return fail("Aapka account Inactive hai. Admin se sampark karein.", 403);

    const pwHash = await hashPassword(password, u.salt);
    if (pwHash !== u.password_hash) return fail("Galat Email ID ya Password!", 401);

    const secret = await getSecret(db);
    const token = await signToken({ uid: u.uid, exp: Date.now() + 1000 * 60 * 60 * 24 * 14 }, secret);
    return ok({
      token,
      user: { uid: u.uid, email: u.email, name: u.name, role: u.role, status: u.status }
    });
  }

  // ==================== PROTECTED ROUTES ====================
  const user = await getAuthUser(request, db);
  if (!user) return fail("Session expire ho gaya. Dubara login karein.", 401, { code: "UNAUTHORIZED" });

  const isAdmin = user.role === "Admin";
  const canWrite = user.role === "Admin" || user.role === "Staff";
  const entryBy = `${user.name} (${user.email})`;

  // 1. FETCH ALL DATA
  if (act === "sync") {
    const [skusRes, custRes, salesRes, logsRes, signupLocked] = await Promise.all([
      db.prepare("SELECT * FROM skus").all(),
      db.prepare("SELECT * FROM customers ORDER BY name ASC").all(),
      db.prepare("SELECT * FROM sales ORDER BY timestamp DESC LIMIT 1000").all(),
      db.prepare("SELECT * FROM stock_logs ORDER BY timestamp DESC LIMIT 500").all(),
      getSetting(db, "signup_locked", "0")
    ]);

    let users = [];
    if (isAdmin) {
      const uRes = await db.prepare("SELECT uid, email, name, role, status, created_at FROM users ORDER BY created_at ASC").all();
      users = uRes.results || [];
    }

    return ok({
      user,
      settings: { signupLocked: signupLocked === "1" },
      skus: (skusRes.results || []).map(r => ({
        id: r.id, srNo: r.sr_no, itemName: r.item_name, category: r.category,
        opening: r.opening, totalIn: r.total_in, totalOut: r.total_out,
        current: r.current_stock, minAlert: r.min_alert, rate: r.rate,
        updatedAt: r.updated_at, updatedTs: r.updated_ts
      })),
      customers: (custRes.results || []).map(r => ({
        id: r.id, name: r.name, mobile: r.mobile, city: r.city, updatedAt: r.updated_at
      })),
      sales: (salesRes.results || []).map(r => ({
        id: r.id, dateTime: r.date_time, dateISO: r.date_iso, timestamp: r.timestamp,
        customerName: r.customer_name, mobile: r.mobile, city: r.city,
        srNo: r.sr_no, itemName: r.item_name, qty: r.qty, rate: r.rate,
        total: r.total, remark: r.remark, entryBy: r.entry_by
      })),
      logs: (logsRes.results || []).map(r => ({
        id: r.id, dateTime: r.date_time, dateISO: r.date_iso, timestamp: r.timestamp,
        srNo: r.sr_no, itemName: r.item_name, type: r.type, qty: r.qty,
        balanceAfter: r.balance_after, remark: r.remark, entryBy: r.entry_by
      })),
      users
    });
  }

  // 2. ADD SINGLE OR BULK SKUS
  if (act === "add_skus") {
    if (!canWrite) return fail("Viewer role ko edit permission nahi hai.", 403);
    const items = Array.isArray(body.items) ? body.items : [];
    if (!items.length) return fail("Koi SKU data nahi mila.");

    const existingRows = await db.prepare("SELECT sr_no, item_name FROM skus").all();
    const existingSet = new Set((existingRows.results || []).map(r => String(r.item_name).trim().toLowerCase()));
    const existingCodes = new Set((existingRows.results || []).map(r => String(r.sr_no || "").trim().toLowerCase()));
    let nextSr = existingSet.size + 1;

    const { dateTime, dateISO, ts } = nowIST();
    const stmts = [];
    let added = 0, skipped = 0;

    for (const raw of items) {
      const name = String(raw.itemName || "").trim();
      if (!name) continue;
      if (existingSet.has(name.toLowerCase())) { skipped++; continue; }
      existingSet.add(name.toLowerCase());

      const id = slugId("sku", name);
      let srNo = String(raw.srNo || "").trim();
      if (!srNo) {
        while (existingCodes.has(String(nextSr).toLowerCase())) nextSr++;
        srNo = String(nextSr++);
      } else if (existingCodes.has(srNo.toLowerCase())) {
        if (items.length === 1) return fail(`Code "${srNo}" pehle se kisi aur SKU me use ho raha hai. Dusra Code dalein.`);
        skipped++;
        continue;
      }
      existingCodes.add(srNo.toLowerCase());
      const cat = String(raw.category || "General").trim();
      const opening = Math.max(0, Math.round(Number(raw.opening) || 0));
      const minAlert = Math.max(0, Math.round(Number(raw.minAlert) || 20));
      const rate = Math.max(0, Number(raw.rate) || 0);

      stmts.push(
        db.prepare(
          `INSERT INTO skus (id, sr_no, item_name, category, opening, total_in, total_out, current_stock, min_alert, rate, updated_at, updated_ts)
           VALUES (?, ?, ?, ?, ?, 0, 0, ?, ?, ?, ?, ?)`
        ).bind(id, srNo, name, cat, opening, opening, minAlert, rate, dateTime, ts)
      );
      if (opening > 0) {
        stmts.push(
          db.prepare(
            `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
             VALUES (?, ?, ?, ?, ?, ?, 'OPENING', ?, ?, 'Initial Opening Stock', ?)`
          ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts, srNo, name, opening, opening, entryBy)
        );
      }
      added++;
    }

    if (added === 0) return fail(`Koi naya SKU add nahi hua (${skipped} duplicate skip).`);

    // Execute in chunks of 50 statements
    for (let i = 0; i < stmts.length; i += 50) {
      await db.batch(stmts.slice(i, i + 50));
    }

    return ok({ added, skipped, message: `${added} naye SKUs add ho gaye! (${skipped} duplicate skip)` });
  }

  // 2B. EDIT EXISTING SKU CODE / NAME / DETAILS
  if (act === "edit_sku") {
    if (!canWrite) return fail("Viewer role ko edit permission nahi hai.", 403);
    const skuId = String(body.skuId || "").trim();
    const newCode = String(body.srNo || "").trim();
    const newName = String(body.itemName || "").trim();
    const newCat = String(body.category || "General").trim();
    const newAlert = Math.max(0, Math.round(Number(body.minAlert) || 0));
    const newRate = Math.max(0, Number(body.rate) || 0);

    if (!skuId || !newCode || !newName) return fail("Code aur Item Name dono zaroori hain.");

    const dupCode = await db.prepare("SELECT id, item_name FROM skus WHERE LOWER(sr_no) = LOWER(?) AND id != ?").bind(newCode, skuId).first();
    if (dupCode) return fail(`Code "${newCode}" pehle se "${dupCode.item_name}" me use ho raha hai!`);

    const dupName = await db.prepare("SELECT id FROM skus WHERE LOWER(item_name) = LOWER(?) AND id != ?").bind(newName, skuId).first();
    if (dupName) return fail(`Item Name "${newName}" pehle se exist karta hai!`);

    const { dateTime, ts } = nowIST();
    await db.prepare(
      "UPDATE skus SET sr_no = ?, item_name = ?, category = ?, min_alert = ?, rate = ?, updated_at = ?, updated_ts = ? WHERE id = ?"
    ).bind(newCode, newName, newCat, newAlert, newRate, dateTime, ts, skuId).run();

    return ok({ message: `Updated! Code: ${newCode} — ${newName}` });
  }

  // 2C. DELETE SKU(S) — ADMIN ONLY WITH AUDIT LOG
  if (act === "delete_skus") {
    if (!isAdmin) return fail("Sirf Admin SKU delete kar sakta hai (Data Security).", 403);
    const ids = Array.isArray(body.skuIds) ? body.skuIds.map(x => String(x || "").trim()).filter(Boolean) : [];
    if (!ids.length) return fail("Delete karne ke liye kam se kam 1 SKU select karein.");

    const { dateTime, dateISO, ts } = nowIST();
    const stmts = [];
    let deletedCount = 0;

    for (const id of ids) {
      const row = await db.prepare("SELECT * FROM skus WHERE id = ?").bind(id).first();
      if (!row) continue;
      stmts.push(db.prepare("DELETE FROM skus WHERE id = ?").bind(id));
      stmts.push(
        db.prepare(
          `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, 'DELETED', ?, 0, 'SKU Deleted by Admin', ?)`
        ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts + deletedCount, row.sr_no, row.item_name, row.current_stock, entryBy)
      );
      deletedCount++;
    }

    if (deletedCount === 0) return fail("Koi matching SKU nahi mila.");
    for (let i = 0; i < stmts.length; i += 50) {
      await db.batch(stmts.slice(i, i + 50));
    }

    return ok({ deleted: deletedCount, message: `${deletedCount} SKU permanently delete ho gaya!` });
  }

  // 3. ATOMIC PLUS / MINUS STOCK
  if (act === "adjust_stock") {
    if (!canWrite) return fail("Viewer role ko stock update permission nahi hai.", 403);
    const skuId = String(body.skuId || "").trim();
    const type = body.type === "MINUS" ? "MINUS" : "PLUS";
    const qty = Math.round(Number(body.qty));
    const remark = String(body.remark || "-").trim() || "-";

    if (!skuId || !qty || qty <= 0) return fail("Valid SKU aur Quantity (> 0) dalein.");

    const sku = await db.prepare("SELECT * FROM skus WHERE id = ?").bind(skuId).first();
    if (!sku) return fail("SKU database me nahi mila.");

    const { dateTime, dateISO, ts } = nowIST();

    if (type === "PLUS") {
      await db.prepare(
        "UPDATE skus SET total_in = total_in + ?, current_stock = current_stock + ?, updated_at = ?, updated_ts = ? WHERE id = ?"
      ).bind(qty, qty, dateTime, ts, skuId).run();
    } else {
      const res = await db.prepare(
        "UPDATE skus SET total_out = total_out + ?, current_stock = current_stock - ?, updated_at = ?, updated_ts = ? WHERE id = ? AND current_stock >= ?"
      ).bind(qty, qty, dateTime, ts, skuId, qty).run();
      if (!res.meta || res.meta.changes === 0) {
        return fail(`Insufficient Stock! Available: ${sku.current_stock} pcs`);
      }
    }

    const updated = await db.prepare("SELECT current_stock FROM skus WHERE id = ?").bind(skuId).first();
    const newBal = updated ? updated.current_stock : 0;

    await db.prepare(
      `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts, sku.sr_no, sku.item_name, type, qty, newBal, remark, entryBy).run();

    return ok({ balance: newBal, message: `Stock updated! Naya Balance: ${newBal} pcs` });
  }

  // 4. CUSTOMER SALE (MULTI-ITEM ATOMIC TRANSACTION)
  if (act === "customer_sale") {
    if (!canWrite) return fail("Viewer role ko sale entry permission nahi hai.", 403);
    const customerName = String(body.customerName || "").trim();
    const mobile = String(body.mobile || "").trim();
    const city = String(body.city || "").trim();
    const remark = String(body.remark || "-").trim() || "-";
    const items = Array.isArray(body.items) ? body.items : [];

    if (!customerName) return fail("Customer ka naam zaroori hai.");
    if (!items.length) return fail("Kam se kam 1 SKU bill me add karein.");

    // Aggregate quantities by SKU and verify live stock
    const qtyBySku = {};
    for (const item of items) {
      const q = Math.round(Number(item.qty));
      if (!item.skuId || !q || q <= 0) return fail("Invalid item quantity.");
      qtyBySku[item.skuId] = (qtyBySku[item.skuId] || 0) + q;
    }

    const skuMap = {};
    for (const skuId of Object.keys(qtyBySku)) {
      const row = await db.prepare("SELECT * FROM skus WHERE id = ?").bind(skuId).first();
      if (!row) return fail("Selected SKU database me nahi mila.");
      if (row.current_stock < qtyBySku[skuId]) {
        return fail(`Stock kam hai: ${row.item_name} (Available: ${row.current_stock} pcs)`);
      }
      skuMap[skuId] = row;
    }

    const { dateTime, dateISO, ts } = nowIST();
    const stmts = [];

    // Upsert customer
    const custId = "cust_" + customerName.toLowerCase().replace(/[^a-z0-9]+/g, "_").slice(0, 50);
    stmts.push(
      db.prepare(
        `INSERT INTO customers (id, name, mobile, city, created_by, updated_at)
         VALUES (?, ?, ?, ?, ?, ?)
         ON CONFLICT(name) DO UPDATE SET mobile = excluded.mobile, city = excluded.city, updated_at = excluded.updated_at`
      ).bind(custId, customerName, mobile, city, entryBy, dateTime)
    );

    // Deduct stock (CHECK constraint on current_stock >= 0 ensures full rollback on race condition)
    const afterBal = {};
    for (const skuId of Object.keys(qtyBySku)) {
      const need = qtyBySku[skuId];
      afterBal[skuId] = skuMap[skuId].current_stock - need;
      stmts.push(
        db.prepare(
          "UPDATE skus SET total_out = total_out + ?, current_stock = current_stock - ?, updated_at = ?, updated_ts = ? WHERE id = ?"
        ).bind(need, need, dateTime, ts, skuId)
      );
    }

    // Insert sales + audit logs
    items.forEach((item, idx) => {
      const row = skuMap[item.skuId];
      const q = Math.round(Number(item.qty));
      const r = Math.max(0, Number(item.rate) || 0);
      const amt = q * r;
      stmts.push(
        db.prepare(
          `INSERT INTO sales (id, date_time, date_iso, timestamp, customer_name, mobile, city, sr_no, item_name, qty, rate, total, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind("sale_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts + idx, customerName, mobile, city, row.sr_no, row.item_name, q, r, amt, remark, entryBy)
      );
      stmts.push(
        db.prepare(
          `INSERT INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, 'SALE (-)', ?, ?, ?, ?)`
        ).bind("log_" + crypto.randomUUID().slice(0, 12), dateTime, dateISO, ts + idx, row.sr_no, row.item_name, q, afterBal[item.skuId], `Customer: ${customerName} | ${remark}`, entryBy)
      );
    });

    try {
      // Split atomic stock updates + customer upsert first, then sales & logs in safe chunks of 50
      const coreCount = 1 + Object.keys(qtyBySku).length;
      const coreStmts = stmts.slice(0, coreCount);
      const recordStmts = stmts.slice(coreCount);
      for (let i = 0; i < coreStmts.length; i += 50) {
        await db.batch(coreStmts.slice(i, i + 50));
      }
      for (let i = 0; i < recordStmts.length; i += 50) {
        await db.batch(recordStmts.slice(i, i + 50));
      }
    } catch (err) {
      return fail("Stock transaction fail hui (shayad stock kisi aur staff ne minus kar diya): " + err.message);
    }

    return ok({ message: "Customer Sale save ho gayi aur stock minus ho gaya!" });
  }

  // 5. ADMIN: UPDATE USER ROLE / STATUS
  if (act === "update_user") {
    if (!isAdmin) return fail("Sirf Admin user permissions badal sakta hai.", 403);
    const targetUid = String(body.uid || "");
    if (targetUid === user.uid) return fail("Apna khud ka role/status change nahi kar sakte.");
    const role = ["Admin", "Staff", "Viewer"].includes(body.role) ? body.role : null;
    const status = ["Active", "Inactive"].includes(body.status) ? body.status : null;

    if (role) await db.prepare("UPDATE users SET role = ? WHERE uid = ?").bind(role, targetUid).run();
    if (status) await db.prepare("UPDATE users SET status = ? WHERE uid = ?").bind(status, targetUid).run();
    return ok({ message: "User permission update ho gayi!" });
  }

  // 6. ADMIN: LOCK / UNLOCK PUBLIC SIGN-UP
  if (act === "set_signup_lock") {
    if (!isAdmin) return fail("Sirf Admin security setting badal sakta hai.", 403);
    const locked = body.locked ? "1" : "0";
    await db.prepare("INSERT OR REPLACE INTO settings (key, value) VALUES ('signup_locked', ?)").bind(locked).run();
    return ok({ signupLocked: locked === "1" });
  }

  // 7. ADMIN: RESTORE JSON BACKUP
  if (act === "restore_backup") {
    if (!isAdmin) return fail("Sirf Admin backup restore kar sakta hai.", 403);
    const d = body.data || {};
    const stmts = [];
    const { dateTime, dateISO, ts } = nowIST();

    for (const s of (d.skus || [])) {
      if (!s.itemName) continue;
      stmts.push(
        db.prepare(
          `INSERT INTO skus (id, sr_no, item_name, category, opening, total_in, total_out, current_stock, min_alert, rate, updated_at, updated_ts)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
           ON CONFLICT(item_name) DO UPDATE SET
             sr_no = excluded.sr_no, category = excluded.category, opening = excluded.opening,
             total_in = excluded.total_in, total_out = excluded.total_out, current_stock = excluded.current_stock,
             min_alert = excluded.min_alert, rate = excluded.rate, updated_at = excluded.updated_at`
        ).bind(
          s.id || slugId("sku", s.itemName), String(s.srNo || "1"), String(s.itemName),
          String(s.category || "General"), Number(s.opening || 0), Number(s.totalIn || 0),
          Number(s.totalOut || 0), Math.max(0, Number(s.current || 0)), Number(s.minAlert || 20),
          Number(s.rate || 0), s.updatedAt || dateTime, Number(s.updatedTs || ts)
        )
      );
    }

    for (const c of (d.customers || [])) {
      if (!c.name) continue;
      stmts.push(
        db.prepare(
          `INSERT OR REPLACE INTO customers (id, name, mobile, city, created_by, updated_at) VALUES (?, ?, ?, ?, ?, ?)`
        ).bind(c.id || slugId("cust", c.name), String(c.name), String(c.mobile || ""), String(c.city || ""), entryBy, c.updatedAt || dateTime)
      );
    }

    for (const s of (d.sales || [])) {
      if (!s.customerName || !s.itemName) continue;
      stmts.push(
        db.prepare(
          `INSERT OR IGNORE INTO sales (id, date_time, date_iso, timestamp, customer_name, mobile, city, sr_no, item_name, qty, rate, total, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind(
          s.id || "sale_" + crypto.randomUUID().slice(0, 12), s.dateTime || dateTime, s.dateISO || dateISO,
          Number(s.timestamp || ts), String(s.customerName), String(s.mobile || ""), String(s.city || ""),
          String(s.srNo || ""), String(s.itemName), Number(s.qty || 0), Number(s.rate || 0),
          Number(s.total || 0), String(s.remark || "-"), String(s.entryBy || entryBy)
        )
      );
    }

    for (const l of (d.logs || [])) {
      if (!l.itemName) continue;
      stmts.push(
        db.prepare(
          `INSERT OR IGNORE INTO stock_logs (id, date_time, date_iso, timestamp, sr_no, item_name, type, qty, balance_after, remark, entry_by)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        ).bind(
          l.id || "log_" + crypto.randomUUID().slice(0, 12), l.dateTime || dateTime, l.dateISO || dateISO,
          Number(l.timestamp || ts), String(l.srNo || ""), String(l.itemName), String(l.type || "LOG"),
          Number(l.qty || 0), Number(l.balanceAfter || 0), String(l.remark || "-"), String(l.entryBy || entryBy)
        )
      );
    }

    for (let i = 0; i < stmts.length; i += 50) {
      await db.batch(stmts.slice(i, i + 50));
    }

    return ok({ message: "Backup successfully Cloudflare D1 me restore ho gaya!" });
  }

  return fail("Unknown API action: " + act, 404);
}


export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);
    if (url.pathname === "/api" || url.pathname === "/api/") {
      return await handleApi(request, env);
    }
    return new Response(HTML_PAGE, {
      status: 200,
      headers: {
        "Content-Type": "text/html; charset=utf-8",
        "Cache-Control": "no-cache"
      }
    });
  }
};
