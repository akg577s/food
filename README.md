
<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>訂餐系統</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@300;400;500;700&family=DM+Mono:wght@400;500&display=swap');

  :root {
    --bg: #0f0f13;
    --surface: #1a1a24;
    --surface2: #22222f;
    --border: #2e2e42;
    --accent: #e8b86d;
    --accent2: #6d9fe8;
    --text: #e8e8f0;
    --text-muted: #7a7a9a;
    --danger: #e87070;
    --success: #70e8a0;
    --radius: 10px;
  }

  * { box-sizing: border-box; margin: 0; padding: 0; }

  body {
    background: var(--bg);
    color: var(--text);
    font-family: 'Noto Sans TC', sans-serif;
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    padding: 20px;
  }

  header {
    width: 100%;
    max-width: 860px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 18px 0 28px;
    border-bottom: 1px solid var(--border);
    margin-bottom: 32px;
  }

  .logo {
    font-family: 'DM Mono', monospace;
    font-size: 22px;
    font-weight: 500;
    color: var(--accent);
    letter-spacing: 2px;
  }

  .logo span { color: var(--text-muted); font-size: 13px; display: block; font-weight: 300; letter-spacing: 1px; margin-top: 2px; }

  .mode-btn {
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text-muted);
    padding: 8px 18px;
    border-radius: 6px;
    cursor: pointer;
    font-family: 'Noto Sans TC', sans-serif;
    font-size: 13px;
    transition: all .2s;
  }
  .mode-btn:hover { border-color: var(--accent); color: var(--accent); }

  .main { width: 100%; max-width: 860px; }

  /* Cards */
  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 28px;
    margin-bottom: 20px;
  }

  .card-title {
    font-size: 13px;
    font-weight: 500;
    color: var(--text-muted);
    letter-spacing: 2px;
    text-transform: uppercase;
    margin-bottom: 20px;
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .card-title::before {
    content: '';
    display: inline-block;
    width: 4px;
    height: 14px;
    background: var(--accent);
    border-radius: 2px;
  }

  /* Form elements */
  label { font-size: 13px; color: var(--text-muted); display: block; margin-bottom: 6px; }

  input, select {
    width: 100%;
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 10px 14px;
    border-radius: 6px;
    font-family: 'Noto Sans TC', sans-serif;
    font-size: 14px;
    outline: none;
    transition: border-color .2s;
  }
  input:focus, select:focus { border-color: var(--accent2); }
  select option { background: var(--surface); }

  .form-row { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 16px; }
  .form-row.three { grid-template-columns: 1fr 1fr 1fr; }
  .form-col { display: flex; flex-direction: column; }

  /* Buttons */
  .btn {
    padding: 11px 24px;
    border-radius: 6px;
    border: none;
    cursor: pointer;
    font-family: 'Noto Sans TC', sans-serif;
    font-size: 14px;
    font-weight: 500;
    transition: all .2s;
    display: inline-flex;
    align-items: center;
    gap: 6px;
  }
  .btn-primary { background: var(--accent); color: #1a1208; }
  .btn-primary:hover { background: #f0c87a; }
  .btn-secondary { background: var(--surface2); border: 1px solid var(--border); color: var(--text); }
  .btn-secondary:hover { border-color: var(--accent2); color: var(--accent2); }
  .btn-danger { background: transparent; border: 1px solid var(--danger); color: var(--danger); }
  .btn-danger:hover { background: var(--danger); color: #fff; }
  .btn-success { background: var(--success); color: #0a2018; }
  .btn-sm { padding: 6px 14px; font-size: 12px; }

  /* Table */
  table { width: 100%; border-collapse: collapse; }
  th {
    font-size: 11px;
    color: var(--text-muted);
    text-transform: uppercase;
    letter-spacing: 1px;
    text-align: left;
    padding: 8px 12px;
    border-bottom: 1px solid var(--border);
  }
  td { padding: 10px 12px; font-size: 14px; border-bottom: 1px solid var(--border); }
  tr:last-child td { border-bottom: none; }
  tr:hover td { background: var(--surface2); }

  /* Tags */
  .tag {
    display: inline-block;
    padding: 2px 10px;
    border-radius: 20px;
    font-size: 11px;
    font-weight: 500;
  }
  .tag-accent { background: rgba(232,184,109,.15); color: var(--accent); border: 1px solid rgba(232,184,109,.3); }
  .tag-blue { background: rgba(109,159,232,.15); color: var(--accent2); border: 1px solid rgba(109,159,232,.3); }

  /* Alert */
  .alert {
    padding: 12px 16px;
    border-radius: 6px;
    font-size: 13px;
    margin-bottom: 16px;
    display: flex;
    align-items: flex-start;
    gap: 8px;
  }
  .alert-warn { background: rgba(232,184,109,.1); border: 1px solid rgba(232,184,109,.3); color: var(--accent); }
  .alert-err  { background: rgba(232,112,112,.1); border: 1px solid rgba(232,112,112,.3); color: var(--danger); }
  .alert-ok   { background: rgba(112,232,160,.1); border: 1px solid rgba(112,232,160,.3); color: var(--success); }

  /* Section divider */
  .divider { height: 1px; background: var(--border); margin: 20px 0; }

  /* Summary block */
  .summary-block {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 20px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-top: 16px;
  }
  .summary-total { font-size: 26px; font-weight: 700; color: var(--accent); font-family: 'DM Mono', monospace; }
  .summary-label { font-size: 12px; color: var(--text-muted); margin-bottom: 4px; }

  /* Order items list */
  .order-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 12px 0;
    border-bottom: 1px solid var(--border);
  }
  .order-item:last-child { border-bottom: none; }
  .order-item-name { font-weight: 500; font-size: 14px; }
  .order-item-meta { font-size: 12px; color: var(--text-muted); margin-top: 2px; }
  .order-item-price { font-family: 'DM Mono', monospace; color: var(--accent); font-size: 15px; }

  /* Qty controls */
  .qty-ctrl { display: flex; align-items: center; gap: 8px; }
  .qty-btn {
    width: 28px; height: 28px;
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text);
    border-radius: 4px;
    cursor: pointer;
    font-size: 16px;
    display: flex; align-items: center; justify-content: center;
    transition: all .15s;
  }
  .qty-btn:hover { border-color: var(--accent); color: var(--accent); }
  .qty-num { font-family: 'DM Mono', monospace; font-size: 15px; min-width: 24px; text-align: center; }

  /* Menu item grid */
  .menu-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 12px; }
  .menu-card {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 16px;
    cursor: pointer;
    transition: all .2s;
    position: relative;
  }
  .menu-card:hover { border-color: var(--accent2); transform: translateY(-1px); }
  .menu-card.selected { border-color: var(--accent); background: rgba(232,184,109,.05); }
  .menu-card-name { font-weight: 500; font-size: 14px; margin-bottom: 4px; }
  .menu-card-cat { font-size: 11px; color: var(--text-muted); margin-bottom: 8px; }
  .menu-card-price { font-family: 'DM Mono', monospace; color: var(--accent); font-size: 16px; font-weight: 500; }

  /* Step indicator */
  .steps { display: flex; gap: 0; margin-bottom: 28px; }
  .step {
    flex: 1;
    padding: 10px 16px;
    font-size: 12px;
    color: var(--text-muted);
    border-bottom: 2px solid var(--border);
    cursor: default;
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .step.active { color: var(--accent); border-bottom-color: var(--accent); }
  .step.done { color: var(--success); border-bottom-color: var(--success); }
  .step-num {
    width: 20px; height: 20px;
    border-radius: 50%;
    background: var(--border);
    display: flex; align-items: center; justify-content: center;
    font-size: 11px; font-weight: 700;
    flex-shrink: 0;
  }
  .step.active .step-num { background: var(--accent); color: #1a1208; }
  .step.done .step-num { background: var(--success); color: #0a2018; }

  /* Password overlay */
  .overlay {
    position: fixed; inset: 0;
    background: rgba(0,0,0,.85);
    display: flex; align-items: center; justify-content: center;
    z-index: 100;
  }
  .overlay-box {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 36px;
    width: 340px;
    text-align: center;
  }
  .overlay-title { font-size: 18px; font-weight: 700; margin-bottom: 8px; }
  .overlay-sub { font-size: 13px; color: var(--text-muted); margin-bottom: 24px; }
  .pw-input {
    text-align: center;
    font-size: 22px;
    font-family: 'DM Mono', monospace;
    letter-spacing: 8px;
    margin-bottom: 16px;
  }

  /* Admin panel */
  .admin-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }

  /* Category tabs */
  .cat-tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 20px; }
  .cat-tab {
    padding: 6px 14px;
    border-radius: 20px;
    font-size: 12px;
    cursor: pointer;
    border: 1px solid var(--border);
    color: var(--text-muted);
    transition: all .15s;
    background: none;
  }
  .cat-tab.active { background: var(--accent); color: #1a1208; border-color: var(--accent); font-weight: 600; }
  .cat-tab:hover:not(.active) { border-color: var(--accent2); color: var(--accent2); }

  /* Confirm modal */
  .modal-mask {
    position: fixed; inset: 0;
    background: rgba(0,0,0,.7);
    display: flex; align-items: center; justify-content: center;
    z-index: 200;
  }
  .modal-box {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 32px;
    width: 420px;
    max-width: 95vw;
  }
  .modal-title { font-size: 18px; font-weight: 700; margin-bottom: 12px; }
  .modal-body { font-size: 14px; color: var(--text-muted); margin-bottom: 24px; line-height: 1.7; }
  .modal-actions { display: flex; gap: 10px; justify-content: flex-end; }

  /* Receipt */
  .receipt-header {
    text-align: center;
    padding-bottom: 16px;
    border-bottom: 1px dashed var(--border);
    margin-bottom: 16px;
  }
  .receipt-title { font-size: 20px; font-weight: 700; color: var(--accent); margin-bottom: 4px; }
  .receipt-sub { font-size: 12px; color: var(--text-muted); }

  .hidden { display: none !important; }

  @media (max-width: 600px) {
    .form-row { grid-template-columns: 1fr; }
    .form-row.three { grid-template-columns: 1fr; }
    .admin-grid { grid-template-columns: 1fr; }
    .menu-grid { grid-template-columns: 1fr 1fr; }
  }

  input[type=number]::-webkit-inner-spin-button { -webkit-appearance: none; }

  .notice-bar {
    background: rgba(232,184,109,.08);
    border: 1px solid rgba(232,184,109,.2);
    border-radius: 6px;
    padding: 10px 16px;
    font-size: 12px;
    color: var(--text-muted);
    margin-bottom: 20px;
    line-height: 1.6;
  }
  .notice-bar strong { color: var(--accent); }
</style>
</head>
<body>

<header>
  <div class="logo">
    🍱 MEAL ORDER
    <span>訂餐管理系統</span>
  </div>
  <button class="mode-btn" id="adminBtn" onclick="showAdminLogin()">⚙ 系統管理</button>
</header>

<div class="main" id="mainArea">
  <!-- ORDER FLOW -->
  <div id="orderSection">
    <div class="steps">
      <div class="step active" id="step1"><span class="step-num">1</span>身份驗證</div>
      <div class="step" id="step2"><span class="step-num">2</span>選擇配送</div>
      <div class="step" id="step3"><span class="step-num">3</span>選擇餐點</div>
      <div class="step" id="step4"><span class="step-num">4</span>確認訂單</div>
    </div>

    <!-- STEP 1: Card Login -->
    <div id="s1" class="card">
      <div class="card-title">輸入員工卡號</div>
      <div class="form-row" style="align-items:flex-end">
        <div class="form-col">
          <label>卡號 Card Number</label>
          <input type="text" id="cardNum" placeholder="請輸入卡號" maxlength="20" style="font-family:'DM Mono',monospace;font-size:18px;letter-spacing:4px">
        </div>
        <button class="btn btn-primary" onclick="doLogin()">驗證 →</button>
      </div>
      <div id="loginErr" class="hidden"></div>
    </div>

    <!-- STEP 2: Delivery info -->
    <div id="s2" class="card hidden">
      <div class="card-title">選擇配送資訊</div>
      <div class="notice-bar" id="noticeBar"></div>
      <div class="form-row three">
        <div class="form-col">
          <label>訂餐日期</label>
          <select id="delivDate"></select>
        </div>
        <div class="form-col">
          <label>到達時間</label>
          <select id="delivTime">
            <option value="">-- 請選擇 --</option>
            <option value="10:00">10:00</option>
            <option value="15:00">15:00</option>
            <option value="17:00">17:00</option>
          </select>
        </div>
        <div class="form-col">
          <label>配送地點</label>
          <select id="delivLoc"></select>
        </div>
      </div>
      <div id="delivErr" class="hidden"></div>
      <div style="display:flex;gap:10px;margin-top:8px">
        <button class="btn btn-secondary" onclick="goStep(1)">← 返回</button>
        <button class="btn btn-primary" onclick="goDelivery()">下一步 →</button>
      </div>
    </div>

    <!-- STEP 3: Menu -->
    <div id="s3" class="card hidden">
      <div class="card-title">選擇餐點</div>
      <div class="cat-tabs" id="catTabs"></div>
      <div class="menu-grid" id="menuGrid"></div>
      <div class="divider"></div>
      <div id="cartArea" class="hidden">
        <div class="card-title">已選清單</div>
        <div id="cartList"></div>
      </div>
      <div id="menuErr" class="hidden"></div>
      <div style="display:flex;gap:10px;margin-top:16px">
        <button class="btn btn-secondary" onclick="goStep(2)">← 返回</button>
        <button class="btn btn-primary" onclick="goConfirm()">確認訂單 →</button>
      </div>
    </div>

    <!-- STEP 4: Confirm -->
    <div id="s4" class="card hidden">
      <div class="receipt-header">
        <div class="receipt-title">🧾 訂單確認</div>
        <div class="receipt-sub" id="rcptSub"></div>
      </div>
      <div id="rcptItems"></div>
      <div class="summary-block">
        <div>
          <div class="summary-label">訂單合計</div>
          <div class="summary-total" id="rcptTotal"></div>
        </div>
        <div id="rcptInfo" style="text-align:right;font-size:13px;color:var(--text-muted)"></div>
      </div>
      <div style="display:flex;gap:10px;margin-top:20px">
        <button class="btn btn-secondary" onclick="goStep(3)">← 修改</button>
        <button class="btn btn-primary" onclick="submitOrder()">✓ 送出訂單</button>
      </div>
    </div>

    <!-- SUCCESS -->
    <div id="sSuccess" class="card hidden" style="text-align:center;padding:48px">
      <div style="font-size:48px;margin-bottom:16px">✅</div>
      <div style="font-size:22px;font-weight:700;margin-bottom:8px">訂單成功！</div>
      <div style="color:var(--text-muted);font-size:14px;margin-bottom:24px">您的訂單已送出，請準時至指定地點領取。</div>
      <div class="summary-block" style="max-width:320px;margin:0 auto 24px">
        <div>
          <div class="summary-label">本次合計</div>
          <div class="summary-total" id="successTotal"></div>
        </div>
      </div>
      <button class="btn btn-secondary" onclick="resetOrder()">再次訂餐</button>
    </div>
  </div>
</div>

<!-- ADMIN PANEL -->
<div id="adminPanel" class="main hidden">
  <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:24px">
    <div style="font-size:18px;font-weight:700;color:var(--accent)">⚙ 系統管理介面</div>
    <div style="display:flex;gap:10px">
      <button class="btn btn-success" onclick="exportExcel()">📥 匯出 Excel</button>
      <button class="btn btn-secondary" onclick="exitAdmin()">← 返回訂餐</button>
    </div>
  </div>

  <div class="admin-grid">
    <!-- Menu Management -->
    <div class="card">
      <div class="card-title">菜單管理</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:12px">
        <div class="form-col">
          <label>餐點名稱</label>
          <input type="text" id="aMenuName" placeholder="例：雞腿便當">
        </div>
        <div class="form-col">
          <label>類別</label>
          <input type="text" id="aMenuCat" placeholder="例：便當">
        </div>
        <div class="form-col">
          <label>價格 (元)</label>
          <input type="number" id="aMenuPrice" placeholder="80">
        </div>
      </div>
      <button class="btn btn-primary btn-sm" onclick="addMenuItem()">＋ 新增餐點</button>
      <div class="divider"></div>
      <div style="max-height:280px;overflow-y:auto">
        <table>
          <thead><tr><th>名稱</th><th>類別</th><th>價格</th><th></th></tr></thead>
          <tbody id="menuAdminList"></tbody>
        </table>
      </div>
    </div>

    <!-- Location Management -->
    <div class="card">
      <div class="card-title">配送地點管理</div>
      <div style="display:flex;gap:10px;margin-bottom:12px;align-items:flex-end">
        <div class="form-col" style="flex:1">
          <label>地點名稱</label>
          <input type="text" id="aLocName" placeholder="例：研發部 3F">
        </div>
        <button class="btn btn-primary btn-sm" onclick="addLocation()">＋ 新增</button>
      </div>
      <table>
        <thead><tr><th>地點</th><th></th></tr></thead>
        <tbody id="locAdminList"></tbody>
      </table>
    </div>
  </div>

  <!-- Orders -->
  <div class="card">
    <div class="card-title">訂單記錄</div>
    <div style="overflow-x:auto">
      <table>
        <thead><tr><th>日期</th><th>到達時間</th><th>卡號</th><th>餐點</th><th>數量</th><th>地點</th><th>合計</th></tr></thead>
        <tbody id="orderAdminList"></tbody>
      </table>
      <div id="noOrders" style="text-align:center;padding:32px;color:var(--text-muted);font-size:14px">尚無訂單記錄</div>
    </div>
  </div>
</div>

<!-- Password Overlay -->
<div class="overlay hidden" id="pwOverlay">
  <div class="overlay-box">
    <div class="overlay-title">🔐 系統管理</div>
    <div class="overlay-sub">請輸入管理員密碼</div>
    <input type="password" class="pw-input" id="pwInput" placeholder="••••" maxlength="10" onkeydown="if(event.key==='Enter') checkPw()">
    <div id="pwErr" class="hidden alert alert-err" style="margin-bottom:12px"></div>
    <div style="display:flex;gap:10px">
      <button class="btn btn-secondary" style="flex:1" onclick="closePw()">取消</button>
      <button class="btn btn-primary" style="flex:1" onclick="checkPw()">進入</button>
    </div>
  </div>
</div>

<!-- Confirm Modal -->
<div class="modal-mask hidden" id="confirmModal">
  <div class="modal-box">
    <div class="modal-title" id="modalTitle"></div>
    <div class="modal-body" id="modalBody"></div>
    <div class="modal-actions">
      <button class="btn btn-secondary" onclick="closeModal()">取消</button>
      <button class="btn btn-danger" id="modalConfirmBtn">確認刪除</button>
    </div>
  </div>
</div>

<script>
// ─── DATA ──────────────────────────────────────────────
const ADMIN_PW = '6460';
const DELIVERY_TIMES = ['10:00','15:00','17:00'];
const CUTOFF_MINUTES = 90; // 1.5 hours

let state = {
  menu: [
    { id:1, name:'雞腿便當', cat:'便當', price:90 },
    { id:2, name:'排骨便當', cat:'便當', price:85 },
    { id:3, name:'素食便當', cat:'便當', price:75 },
    { id:4, name:'蛋炒飯', cat:'炒飯', price:65 },
    { id:5, name:'鮮蝦炒飯', cat:'炒飯', price:80 },
    { id:6, name:'牛肉麵', cat:'麵食', price:95 },
    { id:7, name:'陽春麵', cat:'麵食', price:60 },
    { id:8, name:'珍珠奶茶', cat:'飲料', price:55 },
    { id:9, name:'紅茶', cat:'飲料', price:30 },
  ],
  locations: ['研發部 3F','行政部 2F','會議室 A','員工餐廳'],
  orders: [],
  cart: {},         // { menuId: qty }
  currentCard: '',
  delivDate: '',
  delivTime: '',
  delivLoc: '',
  currentStep: 1,
  menuNextId: 10,
  selectedCat: 'ALL',
};

// Load from localStorage
function loadState() {
  try {
    const s = localStorage.getItem('mealSysState');
    if (s) {
      const saved = JSON.parse(s);
      state.menu = saved.menu || state.menu;
      state.locations = saved.locations || state.locations;
      state.orders = saved.orders || state.orders;
      state.menuNextId = saved.menuNextId || state.menuNextId;
    }
  } catch(e){}
}

function saveState() {
  localStorage.setItem('mealSysState', JSON.stringify({
    menu: state.menu,
    locations: state.locations,
    orders: state.orders,
    menuNextId: state.menuNextId,
  }));
}

// ─── DATE HELPERS ──────────────────────────────────────
function isWeekend(date) {
  const d = date.getDay();
  return d === 0 || d === 6;
}

// Returns workdays available for a given delivery datetime
// Rule: can order from 2 workdays before delivery date up to 1.5h before delivery time
function getAvailableDates() {
  const now = new Date();
  // We generate the next 14 days and filter
  const candidates = [];
  for (let i = 0; i <= 14; i++) {
    const d = new Date(now);
    d.setHours(0,0,0,0);
    d.setDate(d.getDate() + i);
    if (!isWeekend(d)) candidates.push(d);
  }
  // Only show dates where at least one delivery time is still orderable
  const result = [];
  for (const d of candidates) {
    for (const t of DELIVERY_TIMES) {
      const [h,m] = t.split(':').map(Number);
      const delivDT = new Date(d);
      delivDT.setHours(h, m, 0, 0);
      const cutoff = new Date(delivDT.getTime() - CUTOFF_MINUTES * 60000);
      // Order start: 2 workdays before delivery date at 00:00
      const orderStart = nWorkdaysBefore(d, 2);
      orderStart.setHours(0,0,0,0);
      if (now >= orderStart && now <= cutoff) {
        if (!result.find(r => r.toDateString() === d.toDateString())) {
          result.push(d);
        }
        break;
      }
    }
  }
  return result;
}

function nWorkdaysBefore(date, n) {
  let d = new Date(date);
  let count = 0;
  while (count < n) {
    d.setDate(d.getDate() - 1);
    if (!isWeekend(d)) count++;
  }
  return d;
}

function formatDate(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth()+1).padStart(2,'0');
  const d = String(date.getDate()).padStart(2,'0');
  const days = ['日','一','二','三','四','五','六'];
  return `${m}/${d}（${days[date.getDay()]}）`;
}

function isTimeOrderable(dateStr, timeStr) {
  const [m,d] = dateStr.split('/');
  const [h,min] = timeStr.split(':').map(Number);
  const now = new Date();
  const year = now.getFullYear();
  const delivDT = new Date(year, parseInt(m)-1, parseInt(d.replace(/[^0-9]/g,'')), h, min, 0, 0);
  const cutoff = new Date(delivDT.getTime() - CUTOFF_MINUTES * 60000);
  const delivDate = new Date(year, parseInt(m)-1, parseInt(d.replace(/[^0-9]/g,'')));
  const orderStart = nWorkdaysBefore(delivDate, 2);
  orderStart.setHours(0,0,0,0);
  return now >= orderStart && now <= cutoff;
}

// ─── STEP NAVIGATION ────────────────────────────────────
function goStep(n) {
  state.currentStep = n;
  document.querySelectorAll('.step').forEach((el,i) => {
    el.classList.remove('active','done');
    if (i+1 < n) el.classList.add('done');
    if (i+1 === n) el.classList.add('active');
  });
  ['s1','s2','s3','s4','sSuccess'].forEach((id,i) => {
    document.getElementById(id).classList.toggle('hidden', i+1 !== n && id !== 'sSuccess');
  });
  document.getElementById('sSuccess').classList.add('hidden');
}

// ─── STEP 1: Login ──────────────────────────────────────
function doLogin() {
  const card = document.getElementById('cardNum').value.trim();
  const err = document.getElementById('loginErr');
  if (!card) {
    showAlert(err, 'err', '請輸入卡號');
    return;
  }
  err.classList.add('hidden');
  state.currentCard = card;
  buildDeliveryStep();
  goStep(2);
}

// ─── STEP 2: Delivery ───────────────────────────────────
function buildDeliveryStep() {
  const dates = getAvailableDates();
  const sel = document.getElementById('delivDate');
  sel.innerHTML = '<option value="">-- 請選擇日期 --</option>';
  if (dates.length === 0) {
    sel.innerHTML = '<option value="">目前無可訂餐日期</option>';
  }
  dates.forEach(d => {
    const o = document.createElement('option');
    o.value = formatDate(d);
    o.textContent = formatDate(d);
    sel.appendChild(o);
  });

  // Locations
  const locSel = document.getElementById('delivLoc');
  locSel.innerHTML = '<option value="">-- 請選擇地點 --</option>';
  state.locations.forEach(l => {
    const o = document.createElement('option');
    o.value = l; o.textContent = l;
    locSel.appendChild(o);
  });

  // Notice
  document.getElementById('noticeBar').innerHTML =
    `<strong>📌 訂餐規則：</strong>配送日期為前2個工作日起至配送時間前 <strong>1.5小時</strong> 截止。<br>` +
    `例：5月6日10:00配送 → 可在5月4日~5月6日08:30之間訂餐。`;

  // Update available times on date change
  document.getElementById('delivDate').onchange = updateAvailableTimes;
  document.getElementById('delivTime').onchange = () => {};
  updateAvailableTimes();
}

function updateAvailableTimes() {
  const dateVal = document.getElementById('delivDate').value;
  const timeSel = document.getElementById('delivTime');
  timeSel.innerHTML = '<option value="">-- 請選擇 --</option>';
  if (!dateVal) return;
  DELIVERY_TIMES.forEach(t => {
    if (isTimeOrderable(dateVal, t)) {
      const o = document.createElement('option');
      o.value = t; o.textContent = t;
      timeSel.appendChild(o);
    }
  });
  if (timeSel.options.length === 1) {
    timeSel.innerHTML = '<option value="">此日期已無可訂時段</option>';
  }
}

function goDelivery() {
  const date = document.getElementById('delivDate').value;
  const time = document.getElementById('delivTime').value;
  const loc  = document.getElementById('delivLoc').value;
  const err  = document.getElementById('delivErr');
  if (!date || !time || !loc) {
    showAlert(err, 'err', '請完整填寫日期、時間及配送地點');
    return;
  }
  if (!isTimeOrderable(date, time)) {
    showAlert(err, 'err', '此配送時段已超過截止時間（配送前1.5小時）');
    return;
  }
  err.classList.add('hidden');
  state.delivDate = date;
  state.delivTime = time;
  state.delivLoc  = loc;
  buildMenuStep();
  goStep(3);
}

// ─── STEP 3: Menu ───────────────────────────────────────
function buildMenuStep() {
  state.cart = {};
  renderCatTabs();
  renderMenu();
  renderCart();
}

function renderCatTabs() {
  const cats = ['ALL', ...new Set(state.menu.map(m => m.cat))];
  const tabs = document.getElementById('catTabs');
  tabs.innerHTML = '';
  cats.forEach(c => {
    const btn = document.createElement('button');
    btn.className = 'cat-tab' + (state.selectedCat === c ? ' active' : '');
    btn.textContent = c === 'ALL' ? '全部' : c;
    btn.onclick = () => { state.selectedCat = c; renderCatTabs(); renderMenu(); };
    tabs.appendChild(btn);
  });
}

function renderMenu() {
  const grid = document.getElementById('menuGrid');
  grid.innerHTML = '';
  const items = state.selectedCat === 'ALL' ? state.menu : state.menu.filter(m => m.cat === state.selectedCat);
  items.forEach(item => {
    const card = document.createElement('div');
    card.className = 'menu-card' + (state.cart[item.id] ? ' selected' : '');
    card.innerHTML = `
      <div class="menu-card-name">${item.name}</div>
      <div class="menu-card-cat"><span class="tag tag-blue">${item.cat}</span></div>
      <div style="display:flex;align-items:center;justify-content:space-between;margin-top:10px">
        <div class="menu-card-price">$${item.price}</div>
        <div class="qty-ctrl">
          <button class="qty-btn" onclick="changeQty(${item.id},-1)">−</button>
          <span class="qty-num">${state.cart[item.id]||0}</span>
          <button class="qty-btn" onclick="changeQty(${item.id},1)">＋</button>
        </div>
      </div>`;
    grid.appendChild(card);
  });
}

function changeQty(id, delta) {
  const cur = state.cart[id] || 0;
  const next = Math.max(0, cur + delta);
  if (next === 0) delete state.cart[id];
  else state.cart[id] = next;
  renderMenu();
  renderCart();
}

function renderCart() {
  const area = document.getElementById('cartArea');
  const list = document.getElementById('cartList');
  const ids = Object.keys(state.cart).map(Number);
  if (ids.length === 0) { area.classList.add('hidden'); return; }
  area.classList.remove('hidden');
  list.innerHTML = '';
  ids.forEach(id => {
    const item = state.menu.find(m => m.id === id);
    if (!item) return;
    const qty = state.cart[id];
    const div = document.createElement('div');
    div.className = 'order-item';
    div.innerHTML = `
      <div>
        <div class="order-item-name">${item.name}</div>
        <div class="order-item-meta">${item.cat} · $${item.price} × ${qty}</div>
      </div>
      <div class="order-item-price">$${item.price * qty}</div>`;
    list.appendChild(div);
  });
}

function goConfirm() {
  const err = document.getElementById('menuErr');
  if (Object.keys(state.cart).length === 0) {
    showAlert(err, 'err', '請至少選擇一項餐點');
    return;
  }
  err.classList.add('hidden');
  buildConfirm();
  goStep(4);
}

// ─── STEP 4: Confirm ────────────────────────────────────
function buildConfirm() {
  document.getElementById('rcptSub').textContent =
    `${state.delivDate} ${state.delivTime} · ${state.delivLoc} · 卡號 ${state.currentCard}`;

  const rcptItems = document.getElementById('rcptItems');
  rcptItems.innerHTML = '';
  let total = 0;
  Object.entries(state.cart).forEach(([id, qty]) => {
    const item = state.menu.find(m => m.id === Number(id));
    if (!item) return;
    const subtotal = item.price * qty;
    total += subtotal;
    const div = document.createElement('div');
    div.className = 'order-item';
    div.innerHTML = `
      <div>
        <div class="order-item-name">${item.name}</div>
        <div class="order-item-meta">${item.cat} × ${qty}</div>
      </div>
      <div class="order-item-price">$${subtotal}</div>`;
    rcptItems.appendChild(div);
  });
  document.getElementById('rcptTotal').textContent = `$${total}`;
  document.getElementById('rcptInfo').innerHTML =
    `<div>📅 ${state.delivDate}</div><div>🕐 ${state.delivTime}</div><div>📍 ${state.delivLoc}</div>`;
}

function submitOrder() {
  // Final time check
  if (!isTimeOrderable(state.delivDate, state.delivTime)) {
    alert('訂餐截止時間已過，無法送出訂單。');
    return;
  }

  let total = 0;
  const orderItems = [];
  Object.entries(state.cart).forEach(([id, qty]) => {
    const item = state.menu.find(m => m.id === Number(id));
    if (!item) return;
    total += item.price * qty;
    orderItems.push({ name: item.name, qty, price: item.price, subtotal: item.price * qty });
  });

  const order = {
    date: state.delivDate,
    time: state.delivTime,
    card: state.currentCard,
    loc: state.delivLoc,
    items: orderItems,
    total,
    createdAt: new Date().toISOString(),
  };
  state.orders.push(order);
  saveState();

  document.getElementById('successTotal').textContent = `$${total}`;
  ['s1','s2','s3','s4'].forEach(id => document.getElementById(id).classList.add('hidden'));
  document.getElementById('sSuccess').classList.remove('hidden');
}

function resetOrder() {
  state.cart = {};
  state.currentCard = '';
  state.delivDate = '';
  state.delivTime = '';
  state.delivLoc = '';
  document.getElementById('cardNum').value = '';
  goStep(1);
}

// ─── ADMIN ──────────────────────────────────────────────
function showAdminLogin() {
  document.getElementById('pwInput').value = '';
  document.getElementById('pwErr').classList.add('hidden');
  document.getElementById('pwOverlay').classList.remove('hidden');
  setTimeout(() => document.getElementById('pwInput').focus(), 100);
}

function closePw() { document.getElementById('pwOverlay').classList.add('hidden'); }

function checkPw() {
  const pw = document.getElementById('pwInput').value;
  if (pw === ADMIN_PW) {
    closePw();
    enterAdmin();
  } else {
    showAlert(document.getElementById('pwErr'), 'err', '密碼錯誤，請重試');
    document.getElementById('pwInput').value = '';
    document.getElementById('pwInput').focus();
  }
}

function enterAdmin() {
  document.getElementById('orderSection').classList.add('hidden');
  document.getElementById('adminPanel').classList.remove('hidden');
  renderAdminMenu();
  renderAdminLoc();
  renderAdminOrders();
}

function exitAdmin() {
  document.getElementById('adminPanel').classList.add('hidden');
  document.getElementById('orderSection').classList.remove('hidden');
}

function renderAdminMenu() {
  const tbody = document.getElementById('menuAdminList');
  tbody.innerHTML = '';
  state.menu.forEach(item => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${item.name}</td>
      <td><span class="tag tag-blue">${item.cat}</span></td>
      <td><span class="tag tag-accent">$${item.price}</span></td>
      <td><button class="btn btn-danger btn-sm" onclick="deleteMenuItem(${item.id})">刪除</button></td>`;
    tbody.appendChild(tr);
  });
}

function addMenuItem() {
  const name  = document.getElementById('aMenuName').value.trim();
  const cat   = document.getElementById('aMenuCat').value.trim();
  const price = parseInt(document.getElementById('aMenuPrice').value);
  if (!name || !cat || isNaN(price) || price <= 0) { alert('請完整填寫餐點資訊'); return; }
  state.menu.push({ id: state.menuNextId++, name, cat, price });
  saveState();
  document.getElementById('aMenuName').value = '';
  document.getElementById('aMenuCat').value = '';
  document.getElementById('aMenuPrice').value = '';
  renderAdminMenu();
}

function deleteMenuItem(id) {
  showConfirm('刪除餐點', '確定要刪除此餐點嗎？此操作無法復原。', () => {
    state.menu = state.menu.filter(m => m.id !== id);
    saveState();
    renderAdminMenu();
  });
}

function renderAdminLoc() {
  const tbody = document.getElementById('locAdminList');
  tbody.innerHTML = '';
  state.locations.forEach((loc, i) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${loc}</td>
      <td><button class="btn btn-danger btn-sm" onclick="deleteLoc(${i})">刪除</button></td>`;
    tbody.appendChild(tr);
  });
}

function addLocation() {
  const name = document.getElementById('aLocName').value.trim();
  if (!name) { alert('請輸入地點名稱'); return; }
  if (state.locations.includes(name)) { alert('此地點已存在'); return; }
  state.locations.push(name);
  saveState();
  document.getElementById('aLocName').value = '';
  renderAdminLoc();
}

function deleteLoc(i) {
  showConfirm('刪除地點', `確定要刪除「${state.locations[i]}」嗎？`, () => {
    state.locations.splice(i, 1);
    saveState();
    renderAdminLoc();
  });
}

function renderAdminOrders() {
  const tbody = document.getElementById('orderAdminList');
  const noOrders = document.getElementById('noOrders');
  tbody.innerHTML = '';
  if (state.orders.length === 0) { noOrders.classList.remove('hidden'); return; }
  noOrders.classList.add('hidden');
  state.orders.forEach(o => {
    o.items.forEach((item, idx) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td>${idx === 0 ? o.date : ''}</td>
        <td>${idx === 0 ? o.time : ''}</td>
        <td>${idx === 0 ? `<span class="tag tag-accent">${o.card}</span>` : ''}</td>
        <td>${item.name}</td>
        <td>${item.qty}</td>
        <td>${idx === 0 ? o.loc : ''}</td>
        <td>${idx === 0 ? `<strong>$${o.total}</strong>` : ''}</td>`;
      tbody.appendChild(tr);
    });
  });
}

// ─── EXCEL EXPORT ───────────────────────────────────────
function exportExcel() {
  if (state.orders.length === 0) { alert('尚無訂單可匯出'); return; }
  const rows = [['日期','到達時間','卡號','餐點','數量','地點','合計金額']];
  state.orders.forEach(o => {
    o.items.forEach((item, idx) => {
      rows.push([
        idx === 0 ? o.date : '',
        idx === 0 ? o.time : '',
        idx === 0 ? o.card : '',
        item.name,
        item.qty,
        idx === 0 ? o.loc : '',
        idx === 0 ? o.total : '',
      ]);
    });
  });
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  // Column widths
  ws['!cols'] = [
    {wch:12},{wch:10},{wch:14},{wch:16},{wch:8},{wch:18},{wch:12}
  ];
  XLSX.utils.book_append_sheet(wb, ws, '訂單記錄');
  const now = new Date();
  const fname = `訂單_${now.getFullYear()}${String(now.getMonth()+1).padStart(2,'0')}${String(now.getDate()).padStart(2,'0')}.xlsx`;
  XLSX.writeFile(wb, fname);
}

// ─── HELPERS ────────────────────────────────────────────
function showAlert(el, type, msg) {
  el.className = `alert alert-${type}`;
  el.textContent = msg;
  el.classList.remove('hidden');
}

let modalCallback = null;
function showConfirm(title, body, cb) {
  document.getElementById('modalTitle').textContent = title;
  document.getElementById('modalBody').textContent = body;
  document.getElementById('confirmModal').classList.remove('hidden');
  modalCallback = cb;
  document.getElementById('modalConfirmBtn').onclick = () => { closeModal(); cb(); };
}
function closeModal() { document.getElementById('confirmModal').classList.add('hidden'); }

// ─── INIT ───────────────────────────────────────────────
loadState();
goStep(1);

// Enter key support
document.getElementById('cardNum').addEventListener('keydown', e => { if(e.key==='Enter') doLogin(); });
document.getElementById('pwInput').addEventListener('keydown', e => { if(e.key==='Enter') checkPw(); });
</script>
</body>
</html>
