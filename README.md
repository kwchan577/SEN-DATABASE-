<!DOCTYPE html>
<html lang="zh-HK">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>SEN 學生資料庫系統</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
  <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
  <style>
    @keyframes fadeInUp { from { opacity: 0; transform: translateY(10px); } to { opacity: 1; transform: translateY(0); } }
    .animate-fade-in-up { animation: fadeInUp 0.3s ease-out forwards; }
    .hidden { display: none !important; }
    
    /* 確保表格內的文字不會擠成一坨，並且適當換行 */
    table td { vertical-align: top; }
  </style>
</head>
<body class="bg-gray-50 text-gray-800 font-sans relative">
  
  <!-- 刪除確認 Modal -->
  <div id="deleteModal" class="fixed inset-0 bg-black/50 z-50 hidden flex items-center justify-center p-4 backdrop-blur-sm">
    <div class="bg-white rounded-xl shadow-2xl max-w-sm w-full p-6 animate-fade-in-up">
      <div class="flex items-center gap-3 mb-4">
        <div class="bg-red-100 text-red-600 p-3 rounded-full flex-shrink-0"><i class="fas fa-exclamation-triangle text-xl"></i></div>
        <h3 class="text-lg font-bold text-gray-900">確定要刪除嗎？</h3>
      </div>
      <p class="text-gray-600 mb-6 text-sm ml-1">此動作將無法復原，並會同步從 Google Sheets 中移除該學生的所有資料。</p>
      <div class="flex justify-end gap-3">
        <button id="cancelDeleteBtn" class="px-4 py-2 text-sm font-medium text-gray-700 bg-gray-100 hover:bg-gray-200 rounded-md transition-colors">取消</button>
        <button id="confirmDeleteBtn" class="px-4 py-2 text-sm font-medium text-white bg-red-600 hover:bg-red-700 rounded-md transition-colors flex items-center gap-2">
          <i class="fas fa-trash-alt"></i> 確定刪除
        </button>
      </div>
    </div>
  </div>

  <!-- 系統主介面 -->
  <div id="mainApp" class="flex min-h-screen flex-col">
    <!-- 導航列 -->
    <nav class="bg-white shadow-sm border-b border-gray-200 sticky top-0 z-10">
      <div class="max-w-[95%] mx-auto px-4 sm:px-6 lg:px-8">
        <div class="flex justify-between h-16">
          <div class="flex items-center">
            <div class="flex-shrink-0 flex items-center gap-2">
              <div class="bg-blue-600 p-2 rounded-lg text-white"><i class="fas fa-users text-xl"></i></div>
              <span class="font-bold text-lg text-gray-900 tracking-tight">SEN 學生資料庫</span>
            </div>
          </div>
          <div class="flex space-x-1 sm:space-x-4 items-center" id="navTabs">
            <button data-tab="list" class="nav-btn px-3 py-2 rounded-md text-sm font-medium bg-blue-50 text-blue-700 flex items-center gap-2"><i class="fas fa-list text-base"></i> <span class="hidden sm:inline">名單檢視</span></button>
            <button data-tab="stats" class="nav-btn px-3 py-2 rounded-md text-sm font-medium text-gray-600 hover:bg-gray-100 flex items-center gap-2"><i class="fas fa-chart-pie text-base"></i> <span class="hidden sm:inline">統計分析</span></button>
            <button data-tab="supports" class="nav-btn px-3 py-2 rounded-md text-sm font-medium text-gray-600 hover:bg-gray-100 flex items-center gap-2"><i class="fas fa-hands-helping text-base"></i> <span class="hidden sm:inline">支援服務</span></button>
            <button data-tab="form" class="nav-btn px-3 py-2 rounded-md text-sm font-medium text-gray-600 hover:bg-gray-100 flex items-center gap-2"><i class="fas fa-user-plus text-base"></i> <span class="hidden sm:inline">新增資料</span></button>
            <button data-tab="settings" class="nav-btn px-3 py-2 rounded-md text-sm font-medium text-gray-600 hover:bg-gray-100 flex items-center gap-2"><i class="fas fa-cog text-base"></i> <span class="hidden sm:inline">同步設定</span></button>
          </div>
        </div>
      </div>
    </nav>

    <!-- 提示訊息 -->
    <div id="toastContainer" class="fixed bottom-4 right-4 z-50 hidden animate-fade-in-up">
      <div id="toastContent" class="flex items-center gap-2 px-4 py-3 rounded-lg shadow-lg border"><i id="toastIcon" class="fas text-xl"></i><span id="toastMessage" class="font-medium"></span></div>
    </div>

    <main class="max-w-[95%] mx-auto px-4 sm:px-6 lg:px-8 py-8 flex-grow w-full">
      
      <!-- 名單檢視 -->
      <div id="tab-list" class="tab-content bg-white shadow-sm rounded-xl border border-gray-200 overflow-hidden block">
        <div class="px-6 py-5 border-b border-gray-200 flex justify-between items-center bg-gray-50/50 flex-wrap gap-4">
          <div class="flex items-center gap-4">
            <h2 class="text-lg font-semibold text-gray-800">學生名單總覽</h2>
            
            <!-- 年級篩選器 -->
            <div class="flex items-center gap-2 bg-white px-3 py-1.5 rounded-lg border border-gray-300 shadow-sm">
              <i class="fas fa-filter text-blue-500 text-sm"></i>
              <select id="gradeFilter" class="border-none bg-transparent text-sm font-bold text-gray-700 focus:ring-0 cursor-pointer outline-none" onchange="handleFilterChange(this.value)">
                <option value="all">全部年級</option>
                <option value="1">1 年級</option>
                <option value="2">2 年級</option>
                <option value="3">3 年級</option>
                <option value="4">4 年級</option>
                <option value="5">5 年級</option>
                <option value="6">6 年級</option>
                <option value="other">其他</option>
              </select>
            </div>
          </div>
          
          <div class="flex items-center gap-3">
            <span id="studentCount" class="inline-flex items-center justify-center px-3 py-1 rounded-full text-xs font-bold bg-gray-100 text-gray-800 border">共 0 名學生</span>
            
            <button id="btnDownloadCloud" class="inline-flex items-center gap-1.5 px-3 py-1.5 text-sm font-bold rounded-md transition-colors bg-blue-50 text-blue-700 hover:bg-blue-100 border border-blue-200 shadow-sm" title="從 Google Sheets 手動強制下載最新資料">
              <i id="downloadIcon" class="fas fa-sync-alt text-base"></i>
              <span id="downloadText">同步最新資料</span>
            </button>

            <input type="file" accept=".xlsx, .xls, .csv" class="hidden" id="excel-upload" />
            <label for="excel-upload" id="uploadLabel" class="inline-flex items-center gap-1.5 px-3 py-1.5 text-sm font-bold rounded-md transition-colors cursor-pointer bg-green-50 text-green-700 hover:bg-green-100 border border-green-200">
              <i id="uploadIcon" class="fas fa-file-excel text-base"></i>
              <span id="uploadText">匯入 Excel</span>
            </label>
          </div>
        </div>
        <div class="overflow-x-auto">
          <table class="min-w-full divide-y divide-gray-200">
            <thead id="studentTableHead" class="bg-gray-50">
              <!-- 表頭由 JS 動態產生以支援點擊排序 -->
            </thead>
            <tbody id="studentTableBody" class="bg-white divide-y divide-gray-200">
              <!-- 學生資料由 JS 產生 -->
            </tbody>
          </table>
        </div>
      </div>

      <!-- 統計分析 -->
      <div id="tab-stats" class="tab-content bg-white shadow-sm rounded-xl border border-gray-200 overflow-hidden hidden">
        <div class="px-6 py-5 border-b border-gray-200 bg-gray-50/50 flex justify-between items-center">
          <h2 class="text-lg font-semibold text-gray-800"><i class="fas fa-chart-pie text-blue-600 mr-2"></i>SEN 類別統計 (確診 vs 懷疑)</h2>
          <span id="totalSenCountBadge" class="inline-flex items-center justify-center px-3 py-1 rounded-full text-xs font-bold bg-blue-100 text-blue-800 border">有 SEN 紀錄：0 人</span>
        </div>
        <div class="p-6">
          <div class="overflow-x-auto rounded-lg border border-gray-200">
            <table class="min-w-full divide-y divide-gray-200">
              <thead class="bg-gray-100">
                <tr>
                  <th class="px-6 py-4 text-left text-sm font-bold text-gray-700 whitespace-nowrap border-b border-gray-200">SEN 類別</th>
                  <th class="px-6 py-4 text-center text-sm font-bold text-blue-700 whitespace-nowrap border-b border-gray-200 border-l border-gray-200">確診人數</th>
                  <th class="px-6 py-4 text-center text-sm font-bold text-amber-600 whitespace-nowrap border-b border-gray-200 border-l border-gray-200">懷疑人數</th>
                  <th class="px-6 py-4 text-center text-sm font-black text-gray-900 whitespace-nowrap border-b border-gray-200 border-l border-gray-200">總人次</th>
                </tr>
              </thead>
              <tbody id="statsTableBody" class="bg-white divide-y divide-gray-200">
                <!-- 由 JS 動態產生 -->
              </tbody>
              <tfoot id="statsTableFoot" class="bg-gray-50">
                <!-- 由 JS 動態產生 -->
              </tfoot>
            </table>
          </div>
          <p class="text-xs text-gray-500 mt-4"><i class="fas fa-info-circle mr-1"></i>備註：系統會自動辨識選項字眼。若學生的 SEN 類別包含「懷疑」二字（例如：懷疑確診ADHD），將自動歸類為「懷疑人數」；未包含則歸類為「確診人數」。若同一學生有多重 SEN 類別，各類別會分別獨立計算「人次」。</p>
        </div>
      </div>

      <!-- 支援服務檢視 -->
      <div id="tab-supports" class="tab-content bg-white shadow-sm rounded-xl border border-gray-200 overflow-hidden hidden">
        <div class="px-6 py-5 border-b border-gray-200 bg-gray-50/50 flex justify-between items-center flex-wrap gap-4">
          <div class="flex items-center gap-4">
            <h2 class="text-lg font-semibold text-gray-800"><i class="fas fa-hands-helping text-green-600 mr-2"></i>學生支援服務名單</h2>
            
            <!-- 支援服務篩選器 -->
            <div class="flex items-center gap-2 bg-white px-3 py-1.5 rounded-lg border border-gray-300 shadow-sm">
              <i class="fas fa-filter text-green-500 text-sm"></i>
              <select id="supportFilter" class="border-none bg-transparent text-sm font-bold text-gray-700 focus:ring-0 cursor-pointer outline-none" onchange="handleSupportFilterChange(this.value)">
                <option value="all">全部支援服務</option>
                <!-- 動態產生 -->
              </select>
            </div>
          </div>
          <span id="supportStudentCount" class="inline-flex items-center justify-center px-3 py-1 rounded-full text-xs font-bold bg-green-100 text-green-800 border border-green-200">接受支援：0 名學生</span>
        </div>
        <div class="overflow-x-auto">
          <table class="min-w-full divide-y divide-gray-200">
            <thead class="bg-gray-50">
              <tr>
                <th class="px-6 py-4 text-left text-sm font-bold text-gray-700 whitespace-nowrap w-24">班別</th>
                <th class="px-6 py-4 text-left text-sm font-bold text-gray-700 whitespace-nowrap w-24">學號</th>
                <th class="px-6 py-4 text-left text-sm font-bold text-gray-700 min-w-[120px] w-48">姓名</th>
                <th class="px-6 py-4 text-left text-sm font-bold text-gray-700">所接受的支援服務</th>
              </tr>
            </thead>
            <tbody id="supportsTableBody" class="bg-white divide-y divide-gray-200">
              <!-- 動態產生 -->
            </tbody>
          </table>
        </div>
      </div>

      <!-- 新增/編輯 表單 -->
      <div id="tab-form" class="tab-content bg-white shadow-sm rounded-xl border border-gray-200 max-w-4xl mx-auto overflow-hidden hidden">
        <div class="px-6 py-5 border-b border-gray-200 bg-gray-50/50">
          <h2 id="formTitle" class="text-xl font-bold text-gray-800 flex items-center gap-2"><i class="fas fa-user-plus text-blue-600"></i> <span>新增學生資料</span></h2>
        </div>
        <form id="studentForm" class="p-8 space-y-8">
          
          <!-- 基本資料區塊 -->
          <div class="bg-gray-50 p-6 rounded-xl border border-gray-100">
            <h3 class="text-sm font-bold text-gray-500 uppercase tracking-wider mb-4 border-b pb-2"><i class="fas fa-id-card mr-2"></i>基本資料</h3>
            <div class="grid grid-cols-1 gap-y-6 gap-x-6 sm:grid-cols-2 lg:grid-cols-3">
              <div class="sm:col-span-1"><label class="block text-sm font-bold text-gray-700 mb-1">進入資料庫日期 *</label><input type="date" id="addedDate" required class="w-full rounded-lg border border-gray-300 px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 text-sm" /></div>
              <div class="sm:col-span-1"><label class="block text-sm font-bold text-gray-700 mb-1">最後更新日期 *</label><input type="date" id="lastUpdatedDate" required class="w-full rounded-lg border border-gray-300 px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 text-sm" /></div>
              <div class="sm:col-span-1"><label class="block text-sm font-bold text-gray-700 mb-1">學生編號 *</label><input type="text" id="studentId" required class="w-full rounded-lg border border-gray-300 px-4 py-2.5 disabled:bg-gray-100 font-medium text-sm" placeholder="例如: 2023001" /></div>
              <div class="sm:col-span-1"><label class="block text-sm font-bold text-gray-700 mb-1">姓名 *</label><input type="text" id="name" required class="w-full rounded-lg border border-gray-300 px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 font-bold text-sm" placeholder="學生姓名" /></div>
              <div class="sm:col-span-1"><label class="block text-sm font-bold text-gray-700 mb-1">班別</label><input type="text" id="className" class="w-full rounded-lg border border-gray-300 px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 text-sm" placeholder="例如: 3A" /></div>
              <div class="sm:col-span-1"><label class="block text-sm font-bold text-gray-700 mb-1">學號</label><input type="text" id="classNumber" class="w-full rounded-lg border border-gray-300 px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 text-sm" placeholder="例如: 15" /></div>
            </div>
          </div>

          <!-- 狀態與勾選區塊 -->
          <div>
            <div class="grid grid-cols-1 gap-8">
              
              <div>
                <label class="block text-base font-bold text-gray-800 mb-3"><i class="fas fa-tags text-gray-400 mr-2"></i>行政與特殊狀態</label>
                <div class="flex flex-wrap gap-4">
                  <label class="flex items-center gap-3 p-4 rounded-xl border-2 border-red-100 bg-red-50/30 cursor-pointer hover:bg-red-50 hover:border-red-200 transition-all"><input type="checkbox" id="medication" class="h-5 w-5 text-red-600 rounded" /><span class="text-sm font-bold text-red-800">需服食藥物</span></label>
                  <label class="flex items-center gap-3 p-4 rounded-xl border-2 border-indigo-100 bg-indigo-50/30 cursor-pointer hover:bg-indigo-50 hover:border-indigo-200 transition-all"><input type="checkbox" id="parentConsent" class="h-5 w-5 text-indigo-600 rounded" /><span class="text-sm font-bold text-indigo-800">家長同意檔案交教育局</span></label>
                  <label class="flex items-center gap-3 p-4 rounded-xl border-2 border-purple-100 bg-purple-50/30 cursor-pointer hover:bg-purple-50 hover:border-purple-200 transition-all"><input type="checkbox" id="semisEntered" class="h-5 w-5 text-purple-600 rounded" /><span class="text-sm font-bold text-purple-800">已入 SEMIS 系統</span></label>
                </div>
              </div>

              <div>
                <label class="block text-base font-bold text-gray-800 mb-3"><i class="fas fa-brain text-gray-400 mr-2"></i>SEN 類別</label>
                <div class="bg-white p-5 rounded-xl border-2 border-gray-100 shadow-sm space-y-4">
                  <div id="senTypesContainer" class="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3"></div>
                  <div class="flex gap-3 pt-4 border-t border-gray-100"><input type="text" id="newSenTypeInput" placeholder="新增自訂類別..." class="flex-1 rounded-lg border-2 border-gray-200 p-3 text-sm focus:border-blue-500 focus:ring-0" /><button type="button" id="btnAddSenType" class="bg-gray-800 hover:bg-gray-900 text-white rounded-lg px-6 font-bold transition-colors"><i class="fas fa-plus mr-2"></i>新增</button></div>
                </div>
              </div>

              <div>
                <label class="block text-base font-bold text-gray-800 mb-3"><i class="fas fa-hands-helping text-green-500 mr-2"></i>支援服務</label>
                <div class="bg-green-50/30 p-5 rounded-xl border-2 border-green-100 shadow-sm space-y-4">
                  <div id="supportsContainer" class="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3"></div>
                  <div class="flex gap-3 pt-4 border-t border-green-100"><input type="text" id="newSupportInput" placeholder="新增自訂活動..." class="flex-1 rounded-lg border-2 border-green-200 p-3 text-sm focus:border-green-500 focus:ring-0" /><button type="button" id="btnAddSupport" class="bg-green-700 hover:bg-green-800 text-white rounded-lg px-6 font-bold transition-colors"><i class="fas fa-plus mr-2"></i>新增</button></div>
                </div>
              </div>

              <div>
                <label class="block text-base font-bold text-gray-800 mb-3"><i class="fas fa-clipboard-check text-blue-500 mr-2"></i>調適項目</label>
                <div class="bg-blue-50/30 p-5 rounded-xl border-2 border-blue-100 shadow-sm space-y-4">
                  <div id="accommodationsContainer" class="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3"></div>
                  <!-- 調適項目的自訂輸入區塊 -->
                  <div class="flex gap-3 pt-4 border-t border-blue-100"><input type="text" id="newAccInput" placeholder="新增自訂調適..." class="flex-1 rounded-lg border-2 border-blue-200 p-3 text-sm focus:border-blue-500 focus:ring-0" /><button type="button" id="btnAddAcc" class="bg-blue-700 hover:bg-blue-800 text-white rounded-lg px-6 font-bold transition-colors"><i class="fas fa-plus mr-2"></i>新增</button></div>
                </div>
              </div>

              <div>
                <label class="block text-base font-bold text-gray-800 mb-3"><i class="fas fa-comment-dots text-yellow-500 mr-2"></i>備註 / 策略建議</label>
                <textarea id="notes" rows="4" class="w-full rounded-xl border-2 border-yellow-100 bg-yellow-50/20 p-4 text-sm focus:border-yellow-400 focus:ring-0" placeholder="記錄學生的特殊需求、考試調適或建議的教學策略..."></textarea>
              </div>
            </div>
          </div>

          <div class="flex justify-end gap-4 pt-6 border-t border-gray-200">
            <button type="button" id="btnCancel" class="px-6 py-3 font-bold text-gray-600 bg-white border-2 border-gray-200 hover:bg-gray-50 rounded-xl transition-colors">
              取消返回
            </button>
            <button type="submit" id="btnSave" class="px-8 py-3 font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-xl transition-all shadow-md hover:shadow-lg flex items-center gap-2">
              <i id="saveIcon" class="fas fa-save text-lg"></i> <span id="saveText" class="text-base">儲存並同步至 Google Sheets</span>
            </button>
          </div>
        </form>
      </div>

      <!-- 同步設定 -->
      <div id="tab-settings" class="tab-content bg-white shadow-sm rounded-xl border max-w-2xl mx-auto hidden">
        <div class="px-6 py-5 border-b bg-gray-50/50"><h2 class="text-lg font-semibold flex items-center gap-2"><i class="fas fa-cog"></i> 系統與 Google Sheets 同步設定</h2></div>
        <div class="p-6 space-y-4">
          <div class="bg-blue-50 border border-blue-200 rounded-lg p-4 text-sm text-blue-800"><p class="font-semibold mb-1">連線設定</p><p>請確保您的 Google Apps Script 已設定為「所有人」可存取，並將部署網址貼在下方。設定完成後，每次開啟系統都會自動載入最新的雲端資料。</p></div>
          <input type="text" id="gasUrl" class="w-full rounded-md border p-3 font-mono text-sm" placeholder="https://script.google.com/macros/s/..." />
          <button id="btnSaveSettings" class="w-full bg-gray-800 text-white py-3 font-bold rounded-md hover:bg-black transition-colors"><i class="fas fa-save"></i> 儲存設定</button>
        </div>
      </div>
    </main>
  </div>

  <script>
    // 輔助：安全讀寫 LocalStorage
    const safeSetLocal = (key, val) => {
      try { localStorage.setItem(key, val); } catch (e) { console.warn('LocalStorage error:', e); }
    };
    const safeGetLocal = (key, defaultVal) => {
      try { const val = localStorage.getItem(key); return val ? JSON.parse(val) : defaultVal; } catch (e) { return defaultVal; }
    };

    // 輔助：將任何日期字串轉為 YYYY-MM-DD
    const formatInternalDate = (dateStr) => {
      if (!dateStr) return '';
      if (/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return dateStr; 
      try {
        const d = new Date(dateStr);
        if (!isNaN(d.getTime())) return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
      } catch(e) {}
      return dateStr; 
    };

    // 輔助：將 YYYY-MM-DD 轉為 日/月/年 (DD/MM/YYYY)
    const toDisplayDate = (dateStr) => {
      if (!dateStr) return '-';
      if (/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
        const parts = dateStr.split('-');
        return `${parts[2]}/${parts[1]}/${parts[0]}`;
      }
      return dateStr;
    };

    let cachedStudents = safeGetLocal('sen_data', []);
    cachedStudents = cachedStudents.map(s => ({
      ...s,
      addedDate: formatInternalDate(s.addedDate),
      lastUpdatedDate: formatInternalDate(s.lastUpdatedDate)
    }));

    // 加入篩選與排序狀態
    const AppState = {
      students: cachedStudents,
      editingStudentId: null, studentToDelete: null,
      filterGrade: 'all',          
      filterSupport: 'all',        
      sortKey: 'className',        
      sortDir: 'asc',              
      gasUrl: (function(){ try { return localStorage.getItem('sen_gas_url') || ''; } catch(e) { return ''; } })(),
      senTypesList: safeGetLocal('sen_types_list', ['ASD (自閉症)', 'ADHD (過度活躍)', 'SpLD (學習困難)', 'SLI (言語障礙)', 'HI (聽力障礙)', 'VI (視力障礙)', 'PD (肢體傷殘)', 'ID (智力障礙)', 'MI (精神病)', 'Others (其他)']),
      supportsList: safeGetLocal('sen_supports_list', ['言語治療 (ST)', '職業治療 (OT)', '讀寫訓練小組', '社交訓練小組', '功輔班', '個別輔導']),
      accommodationsList: safeGetLocal('sen_accommodations_list', ['評估加時', '減功課', '減默書範圍', 'ASD/ADHD座位調適', 'ASD/ADHD試行加時']),
      formData: { senTypes: new Set(), supports: new Set(), accommodations: new Set() }
    };

    if(!localStorage.getItem('sen_supports_list') && localStorage.getItem('sen_custom_supports')){
      AppState.supportsList = [...AppState.supportsList, ...JSON.parse(localStorage.getItem('sen_custom_supports'))];
      localStorage.setItem('sen_supports_list', JSON.stringify(AppState.supportsList));
    }

    const Ele = {
      navTabs: document.querySelectorAll('.nav-btn'), tabContents: document.querySelectorAll('.tab-content'),
      studentTableHead: document.getElementById('studentTableHead'),
      studentTableBody: document.getElementById('studentTableBody'), studentCount: document.getElementById('studentCount'),
      supportsTableBody: document.getElementById('supportsTableBody'), supportFilter: document.getElementById('supportFilter'), supportStudentCount: document.getElementById('supportStudentCount'),
      toast: document.getElementById('toastContainer'), toastMsg: document.getElementById('toastMessage'), toastIcon: document.getElementById('toastIcon'),
      studentForm: document.getElementById('studentForm'), gasUrlInput: document.getElementById('gasUrl'),
      deleteModal: document.getElementById('deleteModal'), confirmDeleteBtn: document.getElementById('confirmDeleteBtn'),
      btnDownloadCloud: document.getElementById('btnDownloadCloud'),
      statsTableBody: document.getElementById('statsTableBody'), statsTableFoot: document.getElementById('statsTableFoot'), totalSenCountBadge: document.getElementById('totalSenCountBadge')
    };

    const showToast = (type, msg) => {
      Ele.toastMsg.textContent = msg;
      document.getElementById('toastContent').className = `flex items-center gap-2 px-5 py-4 rounded-xl shadow-2xl border ${type === 'success' ? 'bg-green-50 border-green-200 text-green-800' : 'bg-red-50 border-red-200 text-red-800'}`;
      Ele.toastIcon.className = `fas ${type === 'success' ? 'fa-check-circle text-green-500' : 'fa-exclamation-circle text-red-500'} text-2xl`;
      Ele.toast.classList.remove('hidden');
      setTimeout(() => Ele.toast.classList.add('hidden'), 4000);
    };

    const switchTab = (tab) => {
      Ele.navTabs.forEach(b => b.className = b.dataset.tab === tab ? "nav-btn px-4 py-2.5 rounded-lg text-sm font-bold transition-colors flex items-center gap-2 bg-blue-50 text-blue-700" : "nav-btn px-4 py-2.5 rounded-lg text-sm font-bold transition-colors flex items-center gap-2 text-gray-600 hover:bg-gray-100 hover:text-gray-900");
      Ele.tabContents.forEach(c => c.classList.toggle('hidden', c.id !== `tab-${tab}`));
    };

    window.handleFilterChange = (val) => { AppState.filterGrade = val; renderTable(); };
    window.handleSort = (key) => {
      if (AppState.sortKey === key) { AppState.sortDir = AppState.sortDir === 'asc' ? 'desc' : 'asc'; } 
      else { AppState.sortKey = key; AppState.sortDir = 'asc'; }
      renderTable();
    };
    
    window.handleSupportFilterChange = (val) => { AppState.filterSupport = val; renderSupportsTable(); };

    const renderStats = () => {
      const statsMap = {};
      let totalSuspected = 0, totalConfirmed = 0;
      const uniqueSenStudents = new Set();

      const categories = [
        { id: 'ASD', label: 'ASD (自閉症譜系障礙)', keywords: ['ASD', '自閉'] },
        { id: 'ADHD', label: 'ADHD (注意力不足/過度活躍)', keywords: ['ADHD', '注意力', '活躍'] },
        { id: 'SpLD', label: 'SpLD (特殊學習困難)', keywords: ['SPLD', '學習困難', '讀寫', '學障'] },
        { id: 'SLI', label: 'SLI (言語障礙)', keywords: ['SLI', '言語', '語言', '構音'] },
        { id: 'HI', label: 'HI (聽力障礙)', keywords: ['HI', '聽力', '聽障', '失聰'] },
        { id: 'VI', label: 'VI (視力障礙)', keywords: ['VI', '視力', '視障', '失明'] },
        { id: 'PD', label: 'PD (肢體傷殘)', keywords: ['PD', '肢體', '傷殘', '大腦麻痺'] },
        { id: 'ID', label: 'ID (智力障礙)', keywords: ['ID', '智力', '智障'] },
        { id: 'MI', label: 'MI (精神病)', keywords: ['MI', '精神'] },
        { id: 'Others', label: 'Others (其他)', keywords: ['OTHER', '其他'] }
      ];

      categories.forEach(c => { statsMap[c.id] = { label: c.label, confirmed: 0, suspected: 0 }; });
      const customStatsMap = {};

      AppState.students.forEach(s => {
        if (!s.senTypes || s.senTypes.length === 0) return;
        let hasCountedThisStudent = false;
        const studentCatStatus = {}; 

        s.senTypes.forEach(t => {
          if(!hasCountedThisStudent) { uniqueSenStudents.add(s.studentId); hasCountedThisStudent = true; }
          const tagUpper = t.toUpperCase();
          const isSuspected = tagUpper.includes('懷疑');
          let matchedCatId = null;

          for (const cat of categories) {
            if (cat.keywords.some(kw => tagUpper.includes(kw))) { matchedCatId = cat.id; break; }
          }

          if (matchedCatId) {
            if (!studentCatStatus[matchedCatId] || (!isSuspected && studentCatStatus[matchedCatId] === 'suspected')) studentCatStatus[matchedCatId] = isSuspected ? 'suspected' : 'confirmed';
          } else {
            const customLabel = t.replace(/懷疑|確診/g, '').replace(/[()（）]/g, '').trim() || "未分類";
            if (!studentCatStatus[customLabel] || (!isSuspected && studentCatStatus[customLabel] === 'suspected')) studentCatStatus[customLabel] = isSuspected ? 'suspected' : 'confirmed';
          }
        });

        for (const [catId, status] of Object.entries(studentCatStatus)) {
          if (status === 'suspected') totalSuspected++; else totalConfirmed++;
          if (statsMap[catId]) {
            if (status === 'suspected') statsMap[catId].suspected++; else statsMap[catId].confirmed++;
          } else {
            if (!customStatsMap[catId]) customStatsMap[catId] = { label: catId, confirmed: 0, suspected: 0 };
            if (status === 'suspected') customStatsMap[catId].suspected++; else customStatsMap[catId].confirmed++;
          }
        }
      });

      Ele.totalSenCountBadge.textContent = `有 SEN 紀錄：${uniqueSenStudents.size} 人`;

      let html = '';
      for (const data of Object.values(statsMap)) {
        const total = data.confirmed + data.suspected;
        if (total === 0) continue; 
        html += `
          <tr class="hover:bg-blue-50/30 transition-colors">
            <td class="px-6 py-4 font-bold text-gray-800 border-b border-gray-200">${data.label}</td>
            <td class="px-6 py-4 text-center font-bold text-blue-600 border-b border-gray-200 border-l border-gray-200">${data.confirmed > 0 ? data.confirmed : '-'}</td>
            <td class="px-6 py-4 text-center font-bold text-amber-500 border-b border-gray-200 border-l border-gray-200">${data.suspected > 0 ? data.suspected : '-'}</td>
            <td class="px-6 py-4 text-center font-black text-gray-900 border-b border-gray-200 border-l border-gray-200">${total}</td>
          </tr>
        `;
      }
      for (const data of Object.values(customStatsMap)) {
        const total = data.confirmed + data.suspected;
        html += `
          <tr class="hover:bg-blue-50/30 transition-colors bg-gray-50/30">
            <td class="px-6 py-4 font-bold text-gray-600 border-b border-gray-200">${data.label} <span class="text-xs font-normal text-gray-400">(自訂)</span></td>
            <td class="px-6 py-4 text-center font-bold text-blue-600 border-b border-gray-200 border-l border-gray-200">${data.confirmed > 0 ? data.confirmed : '-'}</td>
            <td class="px-6 py-4 text-center font-bold text-amber-500 border-b border-gray-200 border-l border-gray-200">${data.suspected > 0 ? data.suspected : '-'}</td>
            <td class="px-6 py-4 text-center font-black text-gray-900 border-b border-gray-200 border-l border-gray-200">${total}</td>
          </tr>
        `;
      }
      if (!html) html = `<tr><td colspan="4" class="px-6 py-10 text-center text-gray-400 font-medium">尚無統計數據</td></tr>`;
      
      Ele.statsTableBody.innerHTML = html;
      Ele.statsTableFoot.innerHTML = `
        <tr>
          <td class="px-6 py-4 text-right font-black text-gray-800">總人次 (含多重 SEN)：</td>
          <td class="px-6 py-4 text-center font-black text-blue-700 text-lg border-l border-gray-200">${totalConfirmed}</td>
          <td class="px-6 py-4 text-center font-black text-amber-600 text-lg border-l border-gray-200">${totalSuspected}</td>
          <td class="px-6 py-4 text-center font-black text-gray-900 text-xl border-l border-gray-200">${totalConfirmed + totalSuspected}</td>
        </tr>
      `;
    };

    const renderSupportsTable = () => {
      const currentVal = AppState.filterSupport;
      Ele.supportFilter.innerHTML = `<option value="all">全部支援服務</option>` + AppState.supportsList.map(sp => `<option value="${sp}">${sp}</option>`).join('');
      Ele.supportFilter.value = AppState.supportsList.includes(currentVal) ? currentVal : 'all';
      AppState.filterSupport = Ele.supportFilter.value;

      let processedStudents = AppState.students.filter(s => {
        if (!s.supports || s.supports.length === 0) return false;
        if (AppState.filterSupport === 'all') return true;
        return s.supports.includes(AppState.filterSupport);
      });

      processedStudents = processedStudents.sort((a, b) => {
        const classCompare = String(a.className || '').localeCompare(String(b.className || ''), undefined, { numeric: true });
        if (classCompare !== 0) return classCompare;
        return String(a.classNumber || '').localeCompare(String(b.classNumber || ''), undefined, { numeric: true });
      });

      Ele.supportStudentCount.textContent = AppState.filterSupport === 'all' ? `總計：${processedStudents.length} 名學生有支援紀錄` : `篩選後：${processedStudents.length} 名學生`;

      Ele.supportsTableBody.innerHTML = processedStudents.length ? processedStudents.map(s => `
        <tr class="hover:bg-green-50/40 transition-colors border-b border-gray-100">
          <td class="px-6 py-4 text-sm font-bold text-gray-900 whitespace-nowrap">${s.className || '-'}</td>
          <td class="px-6 py-4 text-sm text-gray-500 font-mono whitespace-nowrap">${s.classNumber || '-'}</td>
          <td class="px-6 py-4 text-sm font-black text-gray-900 whitespace-nowrap min-w-[120px]">${s.name}</td>
          <td class="px-6 py-4">
            <div class="flex flex-wrap gap-2">
              ${(s.supports||[]).map(sp => `<span class="bg-green-50 text-green-700 border border-green-200 px-2.5 py-1.5 rounded-md text-xs font-bold shadow-sm">${sp}</span>`).join('')}
            </div>
          </td>
        </tr>
      `).join('') : '<tr><td colspan="4" class="py-12 text-center text-gray-400 font-medium text-lg"><i class="fas fa-box-open block text-4xl mb-3 text-gray-200"></i>目前沒有符合條件的學生資料</td></tr>';
    };

    const renderTable = () => {
      let processedStudents = AppState.students.filter(s => {
        if (AppState.filterGrade === 'all') return true;
        const match = s.className ? String(s.className).match(/\d+/) : null;
        const grade = match ? match[0] : 'other';
        if (AppState.filterGrade === 'other') return !match || parseInt(grade) > 6 || parseInt(grade) < 1;
        return grade === AppState.filterGrade;
      });

      processedStudents = processedStudents.sort((a, b) => {
        let valA = a[AppState.sortKey], valB = b[AppState.sortKey];
        if (AppState.sortKey === 'tags') {
          valA = `${a.medication?'1':'0'}${a.parentConsent?'1':'0'}${a.semisEntered?'1':'0'}`;
          valB = `${b.medication?'1':'0'}${b.parentConsent?'1':'0'}${b.semisEntered?'1':'0'}`;
        } else {
          if (Array.isArray(valA)) valA = valA.join(', ');
          if (Array.isArray(valB)) valB = valB.join(', ');
          valA = String(valA || '').toLowerCase(); valB = String(valB || '').toLowerCase();
        }
        const compare = valA.localeCompare(valB, undefined, { numeric: true });
        return AppState.sortDir === 'asc' ? compare : -compare;
      });

      Ele.studentCount.textContent = `篩選後：共 ${processedStudents.length} 名學生`;

      const getIcon = (key) => {
        if (AppState.sortKey !== key) return '<i class="fas fa-sort text-gray-300 ml-1 opacity-50 group-hover:opacity-100 transition-opacity"></i>';
        return AppState.sortDir === 'asc' ? '<i class="fas fa-sort-up text-blue-500 ml-1"></i>' : '<i class="fas fa-sort-down text-blue-500 ml-1"></i>';
      };

      renderStats();
      renderSupportsTable();

      Ele.studentTableHead.innerHTML = `
        <tr>
          <th class="px-4 py-3 text-center text-sm font-bold text-gray-700 whitespace-nowrap border-b-2 border-blue-500 w-12 shadow-sm">序號</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('studentId')">學生編號 ${getIcon('studentId')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('className')">班別 ${getIcon('className')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('classNumber')">學號 ${getIcon('classNumber')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 min-w-[100px] cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('name')">姓名 ${getIcon('name')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 min-w-[160px] cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('senTypes')">SEN 類別 ${getIcon('senTypes')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 min-w-[180px] cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('supports')">支援 ${getIcon('supports')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 min-w-[180px] cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('accommodations')">調適 ${getIcon('accommodations')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('tags')">標記 ${getIcon('tags')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('addedDate')">進入日期 ${getIcon('addedDate')}</th>
          <th class="px-4 py-3 text-left text-sm font-bold text-gray-700 whitespace-nowrap cursor-pointer select-none hover:bg-gray-100 transition-colors group" onclick="handleSort('lastUpdatedDate')">最後更新 ${getIcon('lastUpdatedDate')}</th>
          <th class="px-4 py-3 text-right text-sm font-bold text-gray-700 whitespace-nowrap">操作</th>
        </tr>
      `;

      Ele.studentTableBody.innerHTML = processedStudents.length ? processedStudents.map((s, index) => `
        <tr class="hover:bg-blue-50/40 transition-colors border-b border-gray-100">
          <td class="px-4 py-4 text-sm font-black text-gray-400 text-center bg-gray-50/50 border-r border-gray-100">${index + 1}</td>
          <td class="px-4 py-4 text-sm font-bold text-gray-900 whitespace-nowrap">${s.studentId}</td>
          <td class="px-4 py-4 text-sm font-medium whitespace-nowrap">${s.className}</td>
          <td class="px-4 py-4 text-sm text-gray-500 font-mono whitespace-nowrap">${s.classNumber}</td>
          <td class="px-4 py-4 text-sm font-black text-gray-900 min-w-[100px]">${s.name}</td>
          <td class="px-4 py-4 min-w-[160px]">
            <div class="flex flex-wrap gap-1.5">${(s.senTypes||[]).map(t=>`<span class="bg-gray-100 border border-gray-200 px-2 py-1 rounded-md text-xs font-bold text-gray-800 shadow-sm">${t.split(' ')[0]}</span>`).join('')}</div>
          </td>
          <td class="px-4 py-4 min-w-[180px]">
            <div class="flex flex-wrap gap-1.5">${(s.supports||[]).map(sp=>`<span class="bg-green-50 text-green-700 border border-green-200 px-2 py-1 rounded-md text-xs font-bold shadow-sm">${sp}</span>`).join('')}</div>
          </td>
          <td class="px-4 py-4 min-w-[180px]">
            <div class="flex flex-wrap gap-1.5">${(s.accommodations||[]).map(a=>`<span class="bg-blue-50 text-blue-700 border border-blue-200 px-2 py-1 rounded-md text-xs font-bold shadow-sm">${a}</span>`).join('')}</div>
          </td>
          <td class="px-4 py-4">
            <div class="flex flex-col gap-1.5">
              ${s.medication ? `<span class="bg-red-100 text-red-800 text-xs px-2 py-1 rounded-md w-fit font-bold shadow-sm">服藥</span>` : ''}
              ${s.parentConsent ? `<span class="bg-indigo-100 text-indigo-800 text-xs px-2 py-1 rounded-md w-fit font-bold shadow-sm">已交教局</span>` : ''}
              ${s.semisEntered ? `<span class="bg-purple-100 text-purple-800 text-xs px-2 py-1 rounded-md w-fit font-bold shadow-sm">SEMIS</span>` : ''}
            </div>
          </td>
          <td class="px-4 py-4 text-gray-500 text-xs font-medium whitespace-nowrap">${toDisplayDate(s.addedDate)}</td>
          <td class="px-4 py-4 text-gray-500 text-xs font-medium whitespace-nowrap">${toDisplayDate(s.lastUpdatedDate)}</td>
          <td class="px-4 py-4 text-right whitespace-nowrap">
            <button onclick="editS('${s.studentId}')" class="text-indigo-600 hover:text-indigo-800 mr-3 transition-colors p-2 hover:bg-indigo-50 rounded-lg"><i class="fas fa-edit text-lg"></i></button>
            <button onclick="deleteS('${s.studentId}')" class="text-red-500 hover:text-red-700 transition-colors p-2 hover:bg-red-50 rounded-lg"><i class="fas fa-trash-alt text-lg"></i></button>
          </td>
        </tr>
      `).join('') : '<tr><td colspan="12" class="py-12 text-center text-gray-400 font-medium text-lg"><i class="fas fa-folder-open block text-4xl mb-3 text-gray-200"></i>目前沒有符合條件的學生資料</td></tr>';
    };

    const renderChecks = () => {
      const build = (cont, list, type, current) => {
        cont.innerHTML = Array.from(new Set([...list, ...AppState.students.flatMap(s=>s[type]||[])])).map(item => `
          <div class="flex items-center justify-between hover:bg-white p-2 rounded-lg border border-transparent hover:border-gray-200 transition-all group shadow-sm bg-white/50">
            <label class="flex items-center gap-3 cursor-pointer flex-1 text-sm font-bold text-gray-700"><input type="checkbox" value="${item}" ${current.has(item)?'checked':''} onchange="toggleC('${type}', '${item}', this.checked)" class="h-4 w-4 rounded border-gray-300 text-blue-600 focus:ring-blue-500" />${item}</label>
            <button type="button" onclick="delOpt('${type}','${item}')" class="opacity-0 group-hover:opacity-100 text-red-400 hover:text-red-600 p-1"><i class="fas fa-times text-sm"></i></button>
          </div>
        `).join('');
      };
      build(document.getElementById('senTypesContainer'), AppState.senTypesList, 'senTypes', AppState.formData.senTypes);
      build(document.getElementById('supportsContainer'), AppState.supportsList, 'supports', AppState.formData.supports);
      build(document.getElementById('accommodationsContainer'), AppState.accommodationsList, 'accommodations', AppState.formData.accommodations);
    };

    window.toggleC = (t, v, c) => c ? AppState.formData[t].add(v) : AppState.formData[t].delete(v);
    
    window.delOpt = (t, v) => {
      if(AppState.students.some(s => (s[t] || []).includes(v))) return showToast('error', '無法刪除：仍有學生正在使用這個選項！');
      AppState[`${t}List`] = AppState[`${t}List`].filter(i => i !== v);
      
      let storageKey = 'sen_types_list';
      if (t === 'supports') storageKey = 'sen_supports_list';
      if (t === 'accommodations') storageKey = 'sen_accommodations_list';
      
      safeSetLocal(storageKey, JSON.stringify(AppState[`${t}List`]));
      AppState.formData[t].delete(v); 
      renderChecks(); 
      showToast('success', '選項已永久刪除');
    };

    const getCleanUrl = () => {
      let url = AppState.gasUrl.trim();
      if (!url) return null;
      if (url.includes('/edit')) url = url.replace(/\/edit.*/, '/exec');
      return url;
    };

    const syncGAS = async (action, data) => {
      const url = getCleanUrl();
      if(!url) return true;
      try {
        const formData = new URLSearchParams();
        formData.append('payload', JSON.stringify({ action: action, data: data }));
        await fetch(url, { method: 'POST', body: formData });
        return true;
      } catch(e) { console.error(e); return false; }
    };

    const fetchCloudData = async (isAutoFetch = false) => {
      const url = getCleanUrl();
      if (!url) {
        if(!isAutoFetch) showToast('error', '請先至「同步設定」貼上 Google Sheets 網址。');
        return;
      }
      
      if (!isAutoFetch) {
        Ele.btnDownloadCloud.disabled = true;
        document.getElementById('downloadIcon').className = 'fas fa-spinner fa-spin text-base';
        document.getElementById('downloadText').textContent = '同步中...';
      } else {
        showToast('success', '正在自動載入雲端最新資料...');
      }

      try {
        const separator = url.includes('?') ? '&' : '?';
        const fetchUrl = url + separator + 't=' + new Date().getTime(); 
        const response = await fetch(fetchUrl);
        if (!response.ok) throw new Error('HTTP Status ' + response.status);
        
        const result = await response.json();
        if(result.status === 'success') {
          AppState.students = result.data.map(s => ({
            ...s,
            addedDate: formatInternalDate(s.addedDate),
            lastUpdatedDate: formatInternalDate(s.lastUpdatedDate)
          }));
          safeSetLocal('sen_data', JSON.stringify(AppState.students));

          AppState.students.forEach(s => {
            (s.senTypes || []).forEach(t => { if(!AppState.senTypesList.includes(t)) AppState.senTypesList.push(t); });
            (s.supports || []).forEach(sp => { if(!AppState.supportsList.includes(sp)) AppState.supportsList.push(sp); });
            (s.accommodations || []).forEach(a => { if(!AppState.accommodationsList.includes(a)) AppState.accommodationsList.push(a); });
          });
          safeSetLocal('sen_types_list', JSON.stringify(AppState.senTypesList));
          safeSetLocal('sen_supports_list', JSON.stringify(AppState.supportsList));
          safeSetLocal('sen_accommodations_list', JSON.stringify(AppState.accommodationsList));

          renderTable();
          renderChecks(); 
          showToast('success', `已同步雲端最新名單！ (共 ${result.data.length} 筆)`);
        } else {
          if(!isAutoFetch) showToast('error', '下載失敗：' + (result.message || '未知錯誤'));
        }
      } catch (error) {
        console.error("Fetch 錯誤:", error);
        if(!isAutoFetch) showToast('error', '連線失敗。請確認網址正確且 Apps Script 設為「所有人」存取。');
      } finally {
        if (!isAutoFetch) {
          Ele.btnDownloadCloud.disabled = false;
          document.getElementById('downloadIcon').className = 'fas fa-sync-alt text-base';
          document.getElementById('downloadText').textContent = '同步最新資料';
        }
      }
    };

    Ele.btnDownloadCloud.onclick = () => fetchCloudData(false);

    Ele.studentForm.onsubmit = async (e) => {
      e.preventDefault();
      const sId = document.getElementById('studentId').value.trim();
      const finalData = {
        studentId: sId, name: document.getElementById('name').value.trim(),
        className: document.getElementById('className').value.trim(), classNumber: document.getElementById('classNumber').value.trim(),
        addedDate: document.getElementById('addedDate').value, 
        lastUpdatedDate: document.getElementById('lastUpdatedDate').value,
        notes: document.getElementById('notes').value.trim(),
        medication: document.getElementById('medication').checked, parentConsent: document.getElementById('parentConsent').checked, semisEntered: document.getElementById('semisEntered').checked,
        senTypes: [...AppState.formData.senTypes], supports: [...AppState.formData.supports], accommodations: [...AppState.formData.accommodations]
      };

      document.getElementById('btnSave').disabled = true;
      document.getElementById('saveText').textContent = "正在同步...";
      
      const success = await syncGAS(AppState.editingStudentId ? 'edit' : 'add', finalData);
      
      if(success) {
        if(AppState.editingStudentId) AppState.students = AppState.students.map(s => s.studentId === sId ? finalData : s);
        else AppState.students.push(finalData);

        safeSetLocal('sen_data', JSON.stringify(AppState.students));
        showToast('success', '資料已成功儲存並同步至 Google Sheets！');
      } else {
        showToast('error', '無法連線到 Google Sheets，請檢查網址。');
      }

      document.getElementById('btnSave').disabled = false;
      document.getElementById('saveText').textContent = "儲存並同步至 Google Sheets";
      resetF(); renderTable(); switchTab('list');
    };

    window.editS = (id) => {
      const s = AppState.students.find(i => i.studentId === id);
      AppState.editingStudentId = id;
      document.getElementById('studentId').value = s.studentId; document.getElementById('studentId').disabled = true;
      document.getElementById('name').value = s.name; document.getElementById('className').value = s.className;
      document.getElementById('classNumber').value = s.classNumber; 
      document.getElementById('addedDate').value = s.addedDate;
      document.getElementById('lastUpdatedDate').value = s.lastUpdatedDate || new Date().toISOString().split('T')[0];
      document.getElementById('notes').value = s.notes;
      document.getElementById('medication').checked = s.medication; document.getElementById('parentConsent').checked = s.parentConsent; document.getElementById('semisEntered').checked = s.semisEntered;
      AppState.formData.senTypes = new Set(s.senTypes); AppState.formData.supports = new Set(s.supports); AppState.formData.accommodations = new Set(s.accommodations);
      document.getElementById('formTitle').innerHTML = `<i class="fas fa-user-edit text-blue-600"></i> <span>編輯學生資料 (${s.name})</span>`;
      renderChecks(); switchTab('form');
    };

    window.deleteS = (id) => { AppState.studentToDelete = id; Ele.deleteModal.classList.remove('hidden'); };

    Ele.confirmDeleteBtn.onclick = async () => {
      const id = AppState.studentToDelete;
      Ele.confirmDeleteBtn.disabled = true; Ele.confirmDeleteBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> 刪除中...';
      
      const success = await syncGAS('delete', { studentId: id });
      
      if(success) {
        AppState.students = AppState.students.filter(s => s.studentId !== id);
        safeSetLocal('sen_data', JSON.stringify(AppState.students));
        renderTable(); 
        showToast('success', '已從系統與雲端永久刪除');
      } else {
        showToast('error', '刪除失敗，無法連線到 Google Sheets。');
      }

      Ele.deleteModal.classList.add('hidden');
      Ele.confirmDeleteBtn.disabled = false; Ele.confirmDeleteBtn.innerHTML = '<i class="fas fa-trash-alt"></i> 確定刪除';
    };

    document.getElementById('cancelDeleteBtn').onclick = () => Ele.deleteModal.classList.add('hidden');

    const resetF = () => {
      AppState.editingStudentId = null; Ele.studentForm.reset();
      document.getElementById('studentId').disabled = false; 
      document.getElementById('addedDate').value = new Date().toISOString().split('T')[0];
      document.getElementById('lastUpdatedDate').value = new Date().toISOString().split('T')[0];
      AppState.formData.senTypes.clear(); AppState.formData.supports.clear(); AppState.formData.accommodations.clear();
      document.getElementById('formTitle').innerHTML = `<i class="fas fa-user-plus text-blue-600"></i> <span>新增學生資料</span>`;
      renderChecks();
    };

    // 系統啟動初始化
    document.getElementById('gasUrl').value = AppState.gasUrl; 
    resetF(); 
    renderTable();
    if (AppState.gasUrl) {
      fetchCloudData(true); 
    }

    document.getElementById('btnSaveSettings').onclick = () => {
      AppState.gasUrl = Ele.gasUrlInput.value.trim();
      safeSetLocal('sen_gas_url', AppState.gasUrl);
      showToast('success', '同步網址已儲存！'); switchTab('list');
      if(AppState.gasUrl) fetchCloudData(false);
    };

    Ele.navTabs.forEach(b => b.onclick = () => { if(b.dataset.tab === 'form') resetF(); switchTab(b.dataset.tab); });
    document.getElementById('btnCancel').onclick = () => { resetF(); switchTab('list'); };
    
    document.getElementById('btnAddSenType').onclick = () => { const v = document.getElementById('newSenTypeInput').value.trim(); if(v){ AppState.senTypesList.push(v); AppState.formData.senTypes.add(v); safeSetLocal('sen_types_list', JSON.stringify(AppState.senTypesList)); document.getElementById('newSenTypeInput').value=''; renderChecks(); }};
    document.getElementById('newSenTypeInput').addEventListener('keydown', (e) => { if(e.key === 'Enter') { e.preventDefault(); document.getElementById('btnAddSenType').click(); }});
    
    document.getElementById('btnAddSupport').onclick = () => { const v = document.getElementById('newSupportInput').value.trim(); if(v){ AppState.supportsList.push(v); AppState.formData.supports.add(v); safeSetLocal('sen_supports_list', JSON.stringify(AppState.supportsList)); document.getElementById('newSupportInput').value=''; renderChecks(); }};
    document.getElementById('newSupportInput').addEventListener('keydown', (e) => { if(e.key === 'Enter') { e.preventDefault(); document.getElementById('btnAddSupport').click(); }});
    
    document.getElementById('btnAddAcc').onclick = () => { const v = document.getElementById('newAccInput').value.trim(); if(v){ AppState.accommodationsList.push(v); AppState.formData.accommodations.add(v); safeSetLocal('sen_accommodations_list', JSON.stringify(AppState.accommodationsList)); document.getElementById('newAccInput').value=''; renderChecks(); }};
    document.getElementById('newAccInput').addEventListener('keydown', (e) => { if(e.key === 'Enter') { e.preventDefault(); document.getElementById('btnAddAcc').click(); }});

    document.getElementById('excel-upload').addEventListener('change', async (e) => {
      const file = e.target.files[0]; if (!file) return;
      document.getElementById('uploadLabel').classList.add('bg-gray-100', 'text-gray-400');
      document.getElementById('uploadIcon').className = 'fas fa-sync-alt animate-spin';
      document.getElementById('uploadText').textContent = '處理中...';
      
      try {
        const data = await file.arrayBuffer(); const workbook = XLSX.read(data);
        const jsonData = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { defval: "" });
        let imported = 0, skipped = 0;
        
        jsonData.forEach(row => {
          const stId = (row['學生編號'] || row['studentId'] || '').toString().trim();
          if (!stId) return; 
          if (AppState.students.some(s => s.studentId === stId)) { skipped++; return; }
          const parseArray = (str) => str ? str.toString().split(/[,、，]/).map(s => s.trim()).filter(Boolean) : [];
          
          const rSupports = parseArray(row['支援服務'] || row['支援'] || '');
          rSupports.forEach(sup => { if(!AppState.supportsList.includes(sup)) AppState.supportsList.push(sup); });
          
          const rSenTypes = parseArray(row['SEN 類別'] || '');
          rSenTypes.forEach(t => { if(!AppState.senTypesList.includes(t)) AppState.senTypesList.push(t); });
          
          const rAccs = parseArray(row['調適項目'] || row['調適'] || '');
          rAccs.forEach(a => { if(!AppState.accommodationsList.includes(a)) AppState.accommodationsList.push(a); });

          AppState.students.push({
            studentId: stId, className: (row['班別'] || '').toString(), classNumber: (row['學號'] || '').toString(), name: (row['姓名'] || '').toString(),
            senTypes: rSenTypes, supports: rSupports, accommodations: rAccs,
            medication: (row['服藥狀況'] === '是' || row['需服藥'] === '是'), parentConsent: (row['家長同意交教育局'] === '是' || row['家長同意檔案交教育局'] === '是'), semisEntered: (row['已入SEMIS系統'] === '是' || row['已入SEMIS'] === '是'),
            notes: (row['備註'] || '').toString(), 
            addedDate: formatInternalDate(row['進入資料庫日期'] || row['新增日期'] || new Date().toISOString().split('T')[0]),
            lastUpdatedDate: formatInternalDate(row['最後更新日期'] || new Date().toISOString().split('T')[0])
          });
          imported++;
        });
        safeSetLocal('sen_types_list', JSON.stringify(AppState.senTypesList));
        safeSetLocal('sen_supports_list', JSON.stringify(AppState.supportsList));
        safeSetLocal('sen_accommodations_list', JSON.stringify(AppState.accommodationsList));
        renderTable(); renderChecks();
        showToast(imported > 0 ? 'success' : 'error', imported > 0 ? `成功匯入 ${imported} 筆，略過重複 ${skipped} 筆` : '未匯入任何資料');
      } catch(e) { showToast('error', '解析失敗，請確保上傳的是正確的 Excel 檔案'); } finally { e.target.value = ''; document.getElementById('uploadLabel').classList.remove('bg-gray-100', 'text-gray-400'); document.getElementById('uploadIcon').className = 'fas fa-file-excel'; document.getElementById('uploadText').textContent = '匯入 Excel'; }
    });

  </script>
</body>
</html># SEN-DATABASE-
