<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
  <meta name="mobile-web-app-capable" content="yes">
  <meta name="theme-color" content="#1e3a8a">
  <title>Phần mềm chấm thi trắc nghiệm của thầy Phạm Duy Quốc, giáo viên dạy Toán trường Trung học phổ thông Huỳnh Thúc Kháng, Vạn Ninh, Khánh Hòa</title>

  <!-- Optional Async Libraries (Never block rendering; pure JS fallbacks built-in) -->
  <script async src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script async src="https://cdn.jsdelivr.net/npm/mammoth@1.8.0/mammoth.browser.min.js"></script>
  <script async src="https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.min.js"></script>

  <style>
    /* ==================== DESIGN TOKENS ==================== */
    :root {
      --primary: #1e40af;
      --primary-hover: #1d4ed8;
      --primary-light: #eff6ff;
      --navy: #0f172a;
      --bg: #f1f5f9;
      --card: #ffffff;
      --border: #e2e8f0;
      --text: #1e293b;
      --muted: #64748b;
      --success: #059669;
      --success-bg: #ecfdf5;
      --danger: #dc2626;
      --danger-bg: #fef2f2;
      --warn: #d97706;
      --warn-bg: #fffbeb;
      --radius: 14px;
      --shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
      --safe-top: env(safe-area-inset-top, 0px);
      --safe-bottom: env(safe-area-inset-bottom, 0px);
      --safe-left: env(safe-area-inset-left, 0px);
      --safe-right: env(safe-area-inset-right, 0px);
    }

    body.dark-mode {
      --bg: #0b1120;
      --card: #1e293b;
      --border: #334155;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --primary-light: #1e3a8a;
      --success-bg: #064e3b;
      --danger-bg: #7f1d1d;
      --warn-bg: #78350f;
      --shadow: 0 4px 16px rgba(0, 0, 0, 0.4);
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      -webkit-tap-highlight-color: transparent;
    }

    html {
      height: 100%;
      overscroll-behavior-y: contain;
    }

    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
      min-height: 100vh;
      min-height: 100dvh;
      overflow-x: hidden;
      overscroll-behavior-y: contain;
      -webkit-font-smoothing: antialiased;
    }

    /* ==================== APP SHELL ==================== */
    .app-shell {
      display: flex;
      min-height: 100vh;
      min-height: 100dvh;
    }

    .sidebar {
      width: 260px;
      background: var(--navy);
      color: #e2e8f0;
      display: flex;
      flex-direction: column;
      padding: 18px 14px;
      position: fixed;
      top: 0;
      bottom: 0;
      left: 0;
      z-index: 40;
      overflow-y: auto;
    }

    .brand {
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 6px 8px 16px;
      border-bottom: 1px solid rgba(255, 255, 255, 0.12);
      margin-bottom: 14px;
    }

    .brand-logo {
      width: 40px;
      height: 40px;
      border-radius: 11px;
      background: linear-gradient(135deg, #2563eb, #1d4ed8);
      color: #fff;
      font-weight: 800;
      font-size: 16px;
      display: flex;
      align-items: center;
      justify-content: center;
      flex-shrink: 0;
    }

    .brand-title { font-size: 14px; font-weight: 800; color: #fff; }
    .brand-sub { font-size: 11px; color: #94a3b8; }

    .nav-list {
      display: flex;
      flex-direction: column;
      gap: 4px;
      flex: 1;
    }

    .nav-btn {
      display: flex;
      align-items: center;
      gap: 10px;
      width: 100%;
      padding: 11px 12px;
      border: none;
      border-radius: 10px;
      background: transparent;
      color: #cbd5e1;
      font-size: 13.5px;
      font-weight: 600;
      cursor: pointer;
      text-align: left;
      transition: background 0.15s, color 0.15s;
    }

    .nav-btn:hover { background: rgba(255, 255, 255, 0.08); color: #fff; }
    .nav-btn.active { background: var(--primary); color: #fff; box-shadow: 0 4px 12px rgba(30, 64, 175, 0.4); }

    .nav-badge {
      margin-left: auto;
      background: var(--warn);
      color: #fff;
      font-size: 11px;
      font-weight: 700;
      padding: 1px 7px;
      border-radius: 99px;
    }

    .sidebar-footer {
      padding-top: 14px;
      border-top: 1px solid rgba(255, 255, 255, 0.12);
      font-size: 11.5px;
      color: #94a3b8;
    }

    .main-wrap {
      flex: 1;
      margin-left: 260px;
      display: flex;
      flex-direction: column;
      min-width: 0;
    }

    .teacher-banner {
      background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 60%, #1d4ed8 100%);
      color: #fff;
      padding: calc(14px + var(--safe-top)) calc(20px + var(--safe-right)) 14px calc(20px + var(--safe-left));
      display: flex;
      align-items: center;
      gap: 12px;
      border-bottom: 3px solid #f59e0b;
    }

    .teacher-banner-ico {
      width: 44px;
      height: 44px;
      border-radius: 12px;
      background: rgba(255, 255, 255, 0.15);
      border: 1px solid rgba(255, 255, 255, 0.25);
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 22px;
      flex-shrink: 0;
    }

    .teacher-banner-title { font-size: 15.5px; font-weight: 800; line-height: 1.35; }
    .teacher-banner-sub { font-size: 12px; color: #bfdbfe; margin-top: 2px; }

    .topbar {
      background: var(--card);
      border-bottom: 1px solid var(--border);
      padding: 12px 20px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      position: sticky;
      top: 0;
      z-index: 30;
    }

    .topbar h1 { font-size: 17px; font-weight: 800; color: var(--text); }
    .topbar p { font-size: 12px; color: var(--muted); }

    .content {
      padding: 18px 20px 80px;
      max-width: 1320px;
      width: 100%;
      margin: 0 auto;
    }

    /* Mobile Bottom Tab Bar */
    .mobile-nav {
      display: none;
      position: fixed;
      bottom: 0;
      left: 0;
      right: 0;
      background: var(--card);
      border-top: 1px solid var(--border);
      z-index: 50;
      padding: 6px calc(4px + var(--safe-right)) calc(6px + var(--safe-bottom)) calc(4px + var(--safe-left));
      grid-template-columns: repeat(6, 1fr);
      gap: 2px;
      box-shadow: 0 -2px 12px rgba(15, 23, 42, 0.08);
    }

    .mobile-nav-btn {
      position: relative;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      min-height: 48px;
      padding: 4px 2px;
      border: none;
      background: transparent;
      border-radius: 10px;
      color: var(--muted);
      font-size: 10px;
      font-weight: 700;
      cursor: pointer;
      touch-action: manipulation;
    }

    .mobile-nav-btn.active { color: var(--primary); background: var(--primary-light); }
    .mobile-nav-btn .ico { font-size: 18px; line-height: 1; margin-bottom: 2px; }

    .mobile-nav-badge {
      position: absolute;
      top: 2px;
      right: 4px;
      background: var(--warn);
      color: #fff;
      font-size: 9px;
      font-weight: 800;
      min-width: 16px;
      height: 16px;
      border-radius: 99px;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 0 4px;
    }

    @media (max-width: 768px) {
      .sidebar { display: none; }
      .main-wrap { margin-left: 0; }
      .mobile-nav { display: grid; }
      .teacher-banner { padding: calc(12px + var(--safe-top)) calc(14px + var(--safe-right)) 12px calc(14px + var(--safe-left)); }
      .teacher-banner-title { font-size: 13.5px; }
      .teacher-banner-ico { width: 36px; height: 36px; font-size: 18px; }
      .topbar { padding: 10px 14px; }
      .content { padding: 14px calc(12px + var(--safe-right)) calc(90px + var(--safe-bottom)) calc(12px + var(--safe-left)); }
      .input, .select, .textarea { font-size: 16px !important; min-height: 44px; }
      .btn { min-height: 44px; }
      .btn-sm { min-height: 40px; }
      .ans-pill { width: 38px; height: 38px; font-size: 14px; }
      .modal-backdrop { align-items: flex-end; padding: 0; }
      .modal-box {
        border-radius: 20px 20px 0 0;
        max-height: 88dvh;
        padding: 18px 16px calc(22px + var(--safe-bottom));
      }
    }

    /* ==================== COMPONENTS ==================== */
    .card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 16px 18px;
      box-shadow: var(--shadow);
    }

    .card-title {
      font-size: 15px;
      font-weight: 700;
      color: var(--text);
      margin-bottom: 12px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }

    .grid { display: grid; gap: 14px; }
    .grid-2 { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    .grid-3 { grid-template-columns: repeat(3, minmax(0, 1fr)); }
    .grid-4 { grid-template-columns: repeat(4, minmax(0, 1fr)); }
    .grid-6 { grid-template-columns: repeat(6, minmax(0, 1fr)); }

    @media (max-width: 900px) { .grid-4, .grid-3, .grid-6 { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
    @media (max-width: 640px) { .grid-2 { grid-template-columns: 1fr; } }

    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      padding: 9px 14px;
      border-radius: 10px;
      border: 1px solid transparent;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
      white-space: nowrap;
      touch-action: manipulation;
      user-select: none;
      -webkit-user-select: none;
      transition: transform 0.1s, opacity 0.15s;
    }

    .btn:active:not(:disabled) { transform: scale(0.97); }
    .btn:disabled { opacity: 0.5; cursor: not-allowed; }
    .btn-primary { background: var(--primary); color: #fff; }
    .btn-success { background: var(--success); color: #fff; }
    .btn-danger { background: var(--danger-bg); color: var(--danger); border-color: #fecaca; }
    .btn-outline { background: var(--card); color: var(--text); border-color: var(--border); }
    .btn-sm { padding: 6px 10px; font-size: 12px; border-radius: 8px; }

    .input, .select, .textarea {
      width: 100%;
      padding: 8px 12px;
      border: 1px solid var(--border);
      border-radius: 9px;
      font-size: 13.5px;
      font-family: inherit;
      color: var(--text);
      background: var(--card);
      outline: none;
    }

    .input:focus, .select:focus, .textarea:focus {
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(30, 64, 175, 0.15);
    }

    .badge {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 2px 8px;
      border-radius: 99px;
      font-size: 11px;
      font-weight: 700;
    }

    .badge-ok { background: var(--success-bg); color: var(--success); }
    .badge-warn { background: var(--warn-bg); color: var(--warn); }
    .badge-err { background: var(--danger-bg); color: var(--danger); }
    .badge-blue { background: var(--primary-light); color: var(--primary); }

    .kpi-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 14px 16px;
      box-shadow: var(--shadow);
    }

    .kpi-label { font-size: 11px; font-weight: 700; color: var(--muted); text-transform: uppercase; }
    .kpi-value { font-size: 26px; font-weight: 800; color: var(--text); margin-top: 4px; }
    .kpi-sub { font-size: 11.5px; color: var(--muted); margin-top: 2px; }

    .hero-banner {
      background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
      color: #fff;
      border-radius: var(--radius);
      padding: 18px 20px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
      flex-wrap: wrap;
      margin-bottom: 16px;
    }

    .tabs { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 14px; }
    .tab-btn {
      padding: 8px 13px;
      border-radius: 10px;
      border: 1px solid var(--border);
      background: var(--card);
      color: var(--muted);
      font-size: 13px;
      font-weight: 700;
      cursor: pointer;
      touch-action: manipulation;
    }
    .tab-btn.active { background: var(--primary); color: #fff; border-color: var(--primary); }

    table { width: 100%; border-collapse: collapse; font-size: 13px; }
    th, td { padding: 10px; text-align: left; border-bottom: 1px solid var(--border); }
    th { background: rgba(100, 116, 139, 0.08); font-weight: 700; color: var(--muted); font-size: 12px; }

    .ans-pill {
      width: 30px;
      height: 30px;
      border-radius: 50%;
      border: 1px solid var(--border);
      background: var(--card);
      color: var(--text);
      font-size: 12px;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      touch-action: manipulation;
    }
    .ans-pill.active { background: var(--primary); color: #fff; border-color: var(--primary); }
    .ans-pill.active-d { background: var(--success); color: #fff; border-color: var(--success); }
    .ans-pill.active-s { background: var(--danger); color: #fff; border-color: var(--danger); }

    .cam-box {
      position: relative;
      background: #0f172a;
      border-radius: 14px;
      overflow: hidden;
      aspect-ratio: 4 / 3;
      display: flex;
      align-items: center;
      justify-content: center;
      color: #94a3b8;
    }
    .cam-box video { width: 100%; height: 100%; object-fit: cover; }
    .cam-reticle { position: absolute; inset: 16px; pointer-events: none; }
    .corner { position: absolute; width: 26px; height: 26px; border: 4px solid #34d399; }
    .c-tl { top: 0; left: 0; border-right: none; border-bottom: none; border-radius: 6px 0 0 0; }
    .c-tr { top: 0; right: 0; border-left: none; border-bottom: none; border-radius: 0 6px 0 0; }
    .c-bl { bottom: 0; left: 0; border-right: none; border-top: none; border-radius: 0 0 0 6px; }
    .c-br { bottom: 0; right: 0; border-left: none; border-top: none; border-radius: 0 0 6px 0; }

    .dropzone {
      border: 2px dashed var(--border);
      border-radius: 14px;
      padding: 22px 16px;
      text-align: center;
      cursor: pointer;
      display: block;
      background: rgba(100, 116, 139, 0.04);
    }

    .inspector-grid { display: grid; grid-template-columns: 1.05fr 1fr; gap: 16px; align-items: start; }
    @media (max-width: 900px) { .inspector-grid { grid-template-columns: 1fr; } }
    .viewer-box {
      background: #e2e8f0;
      border-radius: 12px;
      padding: 10px;
      max-height: 620px;
      overflow: auto;
      text-align: center;
      -webkit-overflow-scrolling: touch;
    }

    #toast-wrap {
      position: fixed;
      bottom: calc(76px + var(--safe-bottom));
      right: 16px;
      left: 16px;
      z-index: 100;
      display: flex;
      flex-direction: column;
      align-items: flex-end;
      gap: 8px;
      pointer-events: none;
    }
    .toast {
      padding: 11px 16px;
      border-radius: 11px;
      color: #fff;
      font-size: 13px;
      font-weight: 600;
      box-shadow: 0 8px 24px rgba(15, 23, 42, 0.25);
      max-width: 340px;
      pointer-events: auto;
    }

    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.55);
      z-index: 90;
      display: none;
      align-items: center;
      justify-content: center;
      padding: 16px;
    }
    .modal-backdrop.open { display: flex; }
    .modal-box {
      background: var(--card);
      color: var(--text);
      border-radius: 16px;
      max-width: 680px;
      width: 100%;
      max-height: 90vh;
      overflow-y: auto;
      padding: 20px;
      box-shadow: 0 20px 50px rgba(0, 0, 0, 0.3);
    }

    /* ==================== A4 OMR SHEET ==================== */
    .a4-sheet {
      width: 210mm;
      min-height: 292mm;
      background: #fff;
      margin: 0 auto;
      padding: 10mm 11mm;
      position: relative;
      box-shadow: 0 4px 20px rgba(0, 0, 0, 0.12);
      color: #b91c1c;
      border: 1px solid #e2e8f0;
    }
    .a4-sheet.bw-mode { color: #0f172a; }
    .a4-sheet .omr-b { border-color: #dc2626; }
    .a4-sheet.bw-mode .omr-b { border-color: #0f172a; }
    .a4-sheet .omr-bg { background: #fef2f2; }
    .a4-sheet.bw-mode .omr-bg { background: #f1f5f9; }
    .fiducial { position: absolute; width: 6mm; height: 6mm; background: #000; }
    .omr-bubble {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 14px;
      height: 14px;
      border-radius: 50%;
      border: 1px solid currentColor;
      font-size: 8px;
      font-weight: 700;
      line-height: 1;
    }
    .a4-box { border: 1px solid; border-radius: 4px; padding: 6px; }
    .a4-grid-top { display: grid; grid-template-columns: 1.45fr 1fr 0.65fr; gap: 6px; margin-bottom: 8px; }
    .a4-p1-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 4px 12px; }
    .a4-p2-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; }
    .a4-p3-grid { display: grid; grid-template-columns: repeat(6, 1fr); gap: 6px; }

    #print-only-area { display: none; }
    @media print {
      @page { size: A4 portrait; margin: 0; }
      body > .app-shell, #toast-wrap, .modal-backdrop { display: none !important; }
      #print-only-area { display: block !important; }
      .a4-sheet { box-shadow: none; border: none; margin: 0; width: 210mm; height: 297mm; }
    }
  </style>
</head>
<body>
  <div class="app-shell">
    <!-- Desktop Sidebar -->
    <aside class="sidebar">
      <div class="brand">
        <div class="brand-logo">PQ</div>
        <div>
          <div class="brand-title">Thầy Phạm Duy Quốc</div>
          <div class="brand-sub">THPT Huỳnh Thúc Kháng</div>
        </div>
      </div>
      <nav class="nav-list" id="desktop-nav"></nav>
      <div class="sidebar-footer">
        <div>Chuẩn Bộ GD&ĐT • Toán THPT</div>
        <button class="btn btn-outline btn-sm" style="margin-top:8px;width:100%;background:rgba(255,255,255,0.08);color:#e2e8f0;border-color:rgba(255,255,255,0.18);" onclick="App.resetDemo()">
          Khôi phục dữ liệu mẫu
        </button>
      </div>
    </aside>

    <!-- Main Workspace -->
    <div class="main-wrap">
      <div class="teacher-banner">
        <div class="teacher-banner-ico">📐</div>
        <div>
          <div class="teacher-banner-title">Phần mềm chấm thi trắc nghiệm của thầy Phạm Duy Quốc, giáo viên dạy Toán trường Trung học phổ thông Huỳnh Thúc Kháng, Vạn Ninh, Khánh Hòa</div>
          <div class="teacher-banner-sub">Hệ thống chấm thi trắc nghiệm Môn Toán chuẩn Bộ GD&ĐT • Tối ưu cho iOS, Android & Máy tính</div>
        </div>
      </div>

      <header class="topbar">
        <div style="min-width:0;">
          <h1 id="page-title">Tổng quan Kỳ thi</h1>
          <p id="page-subtitle">Kỳ thi Tốt nghiệp THPT • Môn Toán học</p>
        </div>
        <div style="display:flex;gap:6px;align-items:center;flex-shrink:0;">
          <button id="sound-toggle-btn" class="btn btn-outline btn-sm" onclick="App.toggleSound()" title="Bật/tắt âm thanh">🔊</button>
          <button id="theme-toggle-btn" class="btn btn-outline btn-sm" onclick="App.toggleTheme()" title="Chế độ Sáng / Tối">🌙</button>
          <button class="btn btn-success btn-sm" onclick="App.simulateBatch(10)">⚡ 10 bài mẫu</button>
        </div>
      </header>

      <main class="content" id="main-content"></main>
    </div>

    <!-- Mobile Bottom Tab Bar -->
    <nav class="mobile-nav" id="mobile-nav"></nav>
  </div>

  <!-- Toast, Modal, Print Roots -->
  <div id="toast-wrap"></div>
  <div id="modal-root" class="modal-backdrop" onclick="if(event.target===this) App.closeModal()">
    <div id="modal-box" class="modal-box"></div>
  </div>
  <div id="print-only-area"></div>

  <script>
    (function () {
      'use strict';

      var STORAGE_KEY = 'thay_pham_duy_quoc_omr_v3';
      var RAM_CACHE = null;

      /* ==================== SAFE STORAGE (iOS Safari / Sandbox Safe) ==================== */
      var SafeStorage = {
        get: function (key) {
          try {
            return window.localStorage.getItem(key);
          } catch (e) {
            return RAM_CACHE;
          }
        },
        set: function (key, val) {
          RAM_CACHE = val;
          try {
            window.localStorage.setItem(key, val);
          } catch (e) {
            try {
              var parsed = JSON.parse(val);
              if (parsed && Array.isArray(parsed.results)) {
                for (var i = 3; i < parsed.results.length; i++) {
                  parsed.results[i].imageData = null;
                }
                var trimmed = JSON.stringify(parsed);
                RAM_CACHE = trimmed;
                window.localStorage.setItem(key, trimmed);
              }
            } catch (e2) {}
          }
        }
      };

      /* ==================== SOUND & HAPTIC FX ==================== */
      var MobileFX = {
        ctx: null,
        enabled: true,
        unlock: function () {
          try {
            if (!this.ctx) {
              var AC = window.AudioContext || window.webkitAudioContext;
              if (AC) this.ctx = new AC();
            }
            if (this.ctx && this.ctx.state === 'suspended') this.ctx.resume();
          } catch (e) {}
        },
        haptic: function (ms) {
          try { if (navigator.vibrate) navigator.vibrate(ms || 12); } catch (e) {}
        },
        beep: function (freq, dur) {
          this.haptic(15);
          if (!this.enabled) return;
          try {
            this.unlock();
            if (!this.ctx) return;
            var osc = this.ctx.createOscillator();
            var gain = this.ctx.createGain();
            osc.type = 'sine';
            osc.frequency.value = freq || 880;
            gain.gain.setValueAtTime(0.08, this.ctx.currentTime);
            gain.gain.exponentialRampToValueAtTime(0.001, this.ctx.currentTime + (dur || 0.09));
            osc.connect(gain);
            gain.connect(this.ctx.destination);
            osc.start();
            osc.stop(this.ctx.currentTime + (dur || 0.09));
          } catch (e) {}
        }
      };

      window.addEventListener('touchstart', function () { MobileFX.unlock(); }, { once: true, passive: true });
      window.addEventListener('click', function () { MobileFX.unlock(); }, { once: true, passive: true });

      /* ==================== DEFAULT DATA (4 MOET MATH KEYS) ==================== */
      var DEFAULT_KEYS = {
        '0101': {
          p1: ['A','B','C','D','A','C','B','D','A','B','C','D'],
          p2: [
            { a:'D', b:'S', c:'D', d:'S' },
            { a:'D', b:'D', c:'S', d:'D' },
            { a:'S', b:'D', c:'D', d:'S' },
            { a:'D', b:'S', c:'S', d:'D' }
          ],
          p3: ['-2,5', '12,4', '2026', '0,75', '-4', '3,5']
        },
        '0102': {
          p1: ['B','C','D','A','B','D','C','A','B','C','D','A'],
          p2: [
            { a:'S', b:'D', c:'S', d:'D' },
            { a:'D', b:'S', c:'D', d:'D' },
            { a:'D', b:'D', c:'S', d:'S' },
            { a:'S', b:'D', c:'D', d:'S' }
          ],
          p3: ['1,5', '-3,2', '1024', '0,25', '15', '-0,5']
        },
        '0103': {
          p1: ['C','D','A','B','C','A','D','B','C','D','A','B'],
          p2: [
            { a:'D', b:'D', c:'S', d:'S' },
            { a:'S', b:'D', c:'D', d:'S' },
            { a:'D', b:'S', c:'D', d:'D' },
            { a:'S', b:'S', c:'D', d:'D' }
          ],
          p3: ['4,5', '-1,5', '512', '2,25', '-8', '6,5']
        },
        '0104': {
          p1: ['D','A','B','C','D','B','A','C','D','A','B','C'],
          p2: [
            { a:'S', b:'S', c:'D', d:'D' },
            { a:'D', b:'S', c:'S', d:'D' },
            { a:'S', b:'D', c:'S', d:'D' },
            { a:'D', b:'D', c:'S', d:'S' }
          ],
          p3: ['-0,5', '8,5', '2025', '1,25', '10', '-2,4']
        }
      };

      var DEFAULT_STUDENTS = [
        { sbd: '020301', name: 'Nguyễn Minh Anh', className: '12A1' },
        { sbd: '020302', name: 'Trần Quốc Bảo', className: '12A1' },
        { sbd: '020303', name: 'Lê Thị Thu Hà', className: '12A1' },
        { sbd: '020304', name: 'Phạm Đức Khang', className: '12A2' },
        { sbd: '020305', name: 'Võ Ngọc Lan', className: '12A2' },
        { sbd: '020306', name: 'Đỗ Gia Hưng', className: '12A2' },
        { sbd: '020307', name: 'Bùi Quang Huy', className: '12A3' },
        { sbd: '020308', name: 'Hoàng Mai Phương', className: '12A3' },
        { sbd: '020309', name: 'Đặng Tuấn Kiệt', className: '12A3' },
        { sbd: '020310', name: 'Ngô Thanh Trúc', className: '12A1' }
      ];

      function cloneObj(o) { return JSON.parse(JSON.stringify(o)); }

      /* ==================== OFFLINE CANVAS QR MATRIX GENERATOR ==================== */
      function drawOfflineQR(canvas, text) {
        var size = 210;
        canvas.width = size;
        canvas.height = size;
        var ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, size, size);

        var N = 29;
        var cell = Math.floor((size - 20) / N);
        var offset = Math.floor((size - cell * N) / 2);
        var grid = [];
        for (var r = 0; r < N; r++) {
          grid[r] = [];
          for (var c = 0; c < N; c++) grid[r][c] = 0;
        }

        function drawFinder(r0, c0) {
          for (var r = 0; r < 7; r++) {
            for (var c = 0; c < 7; c++) {
              var border = (r === 0 || r === 6 || c === 0 || c === 6);
              var center = (r >= 2 && r <= 4 && c >= 2 && c <= 4);
              grid[r0 + r][c0 + c] = (border || center) ? 1 : 0;
            }
          }
        }
        drawFinder(0, 0);
        drawFinder(0, N - 7);
        drawFinder(N - 7, 0);

        // Deterministic hash bits from text
        var bits = [];
        for (var i = 0; i < text.length; i++) {
          var code = text.charCodeAt(i);
          for (var b = 7; b >= 0; b--) bits.push((code >> b) & 1);
        }
        if (bits.length === 0) bits = [1, 0, 1, 1];
        var bi = 0;
        for (var r2 = 0; r2 < N; r2++) {
          for (var c2 = 0; c2 < N; c2++) {
            var inTL = (r2 < 8 && c2 < 8);
            var inTR = (r2 < 8 && c2 >= N - 8);
            var inBL = (r2 >= N - 8 && c2 < 8);
            if (!inTL && !inTR && !inBL) {
              grid[r2][c2] = bits[bi % bits.length] ^ ((r2 + c2) % 3 === 0 ? 1 : 0);
              bi++;
            }
          }
        }

        ctx.fillStyle = '#0f172a';
        for (var rr = 0; rr < N; rr++) {
          for (var cc = 0; cc < N; cc++) {
            if (grid[rr][cc]) {
              ctx.fillRect(offset + cc * cell, offset + rr * cell, cell, cell);
            }
          }
        }
      }

      /* ==================== MAIN APPLICATION ==================== */
      var App = {
        state: null,
        tab: 'dashboard',
        activeKey: '0101',
        scannerSubTab: 'lab',
        selectedId: null,
        inspectorFilter: 'all',
        zoom: 1,
        showOverlay: true,
        printBW: false,
        darkMode: false,
        camStream: null,
        camFacing: 'environment',
        qrStream: null,
        qrRaf: null,
        smartImport: { tab: 'excel', parsed: {}, rawWord: '', overwrite: true, aiLoading: false },

        navItems: [
          { id: 'dashboard', label: 'Tổng quan', short: 'Tổng quan', ico: '📊' },
          { id: 'exam', label: 'Kho Đáp án', short: 'Đáp án', ico: '🔑' },
          { id: 'scanner', label: 'Quét & Chấm bài', short: 'Quét AI', ico: '📷' },
          { id: 'inspector', label: 'Hậu kiểm & Sửa lỗi', short: 'Hậu kiểm', ico: '🔍' },
          { id: 'analytics', label: 'Thống kê & Phổ điểm', short: 'Thống kê', ico: '📈' },
          { id: 'print', label: 'In Phiếu Chuẩn A4', short: 'In Phiếu', ico: '🖨️' }
        ],

        defaultState: function () {
          return {
            schoolName: 'TRƯỜNG THPT HUỲNH THÚC KHÁNG - VẠN NINH, KHÁNH HÒA',
            teacherName: 'Thầy Phạm Duy Quốc - Môn Toán',
            examName: 'Kỳ thi Tốt nghiệp THPT 2026 • Môn Toán',
            keys: cloneObj(DEFAULT_KEYS),
            students: cloneObj(DEFAULT_STUDENTS),
            results: []
          };
        },

        init: function () {
          this.loadState();
          this.renderNav();
          this.switchTab('dashboard');
        },

        loadState: function () {
          try {
            var raw = SafeStorage.get(STORAGE_KEY);
            this.state = raw ? JSON.parse(raw) : this.defaultState();
            if (!this.state || !this.state.keys) this.state = this.defaultState();
            if (!this.state.schoolName) this.state.schoolName = 'TRƯỜNG THPT HUỲNH THÚC KHÁNG - VẠN NINH, KHÁNH HÒA';
            if (!this.state.teacherName) this.state.teacherName = 'Thầy Phạm Duy Quốc - Môn Toán';
          } catch (e) {
            this.state = this.defaultState();
          }
          var codes = Object.keys(this.state.keys);
          if (codes.length) this.activeKey = codes[0];
        },

        saveState: function () {
          try { SafeStorage.set(STORAGE_KEY, JSON.stringify(this.state)); } catch (e) {}
        },

        resetDemo: function () {
          this.state = this.defaultState();
          this.activeKey = '0101';
          this.selectedId = null;
          this.saveState();
          this.renderNav();
          this.renderTab();
          this.toast('Đã khôi phục dữ liệu mẫu chuẩn Bộ GD&ĐT!', 'success');
        },

        toggleTheme: function () {
          MobileFX.haptic(10);
          this.darkMode = !this.darkMode;
          document.body.classList.toggle('dark-mode', this.darkMode);
          var btn = document.getElementById('theme-toggle-btn');
          if (btn) btn.textContent = this.darkMode ? '☀️' : '🌙';
        },

        toggleSound: function () {
          MobileFX.enabled = !MobileFX.enabled;
          var btn = document.getElementById('sound-toggle-btn');
          if (btn) btn.textContent = MobileFX.enabled ? '🔊' : '🔇';
          if (MobileFX.enabled) MobileFX.beep(780, 0.08);
        },

        /* ==================== MOET 2026 GRADING ENGINE ==================== */
        normShort: function (v) {
          return String(v || '').trim().replace(/\s+/g, '').replace(/\./g, ',');
        },

        gradeSheet: function (sheet) {
          var key = this.state.keys[sheet.examCode];
          var warns = (sheet.rawWarnings || []).slice();
          if (!sheet.sbd || sheet.sbd.indexOf('?') !== -1 || sheet.sbd.length < 6) {
            warns.push('SBD chưa hợp lệ (' + (sheet.sbd || 'Trống') + ')');
          }
          var st = null;
          for (var s = 0; s < this.state.students.length; s++) {
            if (this.state.students[s].sbd === sheet.sbd) { st = this.state.students[s]; break; }
          }
          if (!sheet.studentName || sheet.studentName === 'Thí sinh tự do') {
            sheet.studentName = st ? st.name : 'Thí sinh tự do';
            sheet.className = st ? st.className : '—';
          }

          if (!key) {
            warns.push('Mã đề "' + (sheet.examCode || 'Trống') + '" chưa có trong Kho Đáp án');
            sheet.scores = { p1: 0, p2: 0, p3: 0, total: 0 };
            sheet.details = { p1: [], p2: [], p3: [] };
            sheet.warnings = warns;
            if (sheet.status !== 'verified') sheet.status = 'warning';
            return sheet;
          }

          // Part I: 12 x 0.25 = 3.0
          var p1 = 0;
          var p1d = [];
          for (var i = 0; i < 12; i++) {
            var ans = String((sheet.answers.p1 && sheet.answers.p1[i]) || '').toUpperCase();
            var ca = String(key.p1[i] || '').toUpperCase();
            var dbl = ans.length > 1 || ans.indexOf('/') !== -1;
            var ok = !dbl && ans !== '' && ans === ca;
            if (ok) p1 += 0.25;
            if (dbl) warns.push('Phần I - Câu ' + (i + 1) + ': Tô đúp (' + ans + ')');
            p1d.push({ q: i + 1, ans: ans, ca: ca, ok: ok, dbl: dbl });
          }

          // Part II: 4 questions, step scoring [0, 0.1, 0.25, 0.5, 1.0]
          var steps = [0, 0.1, 0.25, 0.5, 1.0];
          var p2 = 0;
          var p2d = [];
          var subKeys = ['a', 'b', 'c', 'd'];
          for (var j = 0; j < 4; j++) {
            var sa = (sheet.answers.p2 && sheet.answers.p2[j]) || { a: '', b: '', c: '', d: '' };
            var ka = key.p2[j] || { a: 'D', b: 'D', c: 'S', d: 'S' };
            var cnt = 0;
            var subs = {};
            for (var k = 0; k < 4; k++) {
              var sk = subKeys[k];
              var v = String(sa[sk] || '').toUpperCase();
              var kv = String(ka[sk] || '').toUpperCase();
              var sok = v !== '' && v === kv;
              if (sok) cnt++;
              subs[sk] = { ans: v, ca: kv, ok: sok };
            }
            var sc = steps[cnt];
            p2 += sc;
            p2d.push({ q: j + 1, subs: subs, cnt: cnt, sc: sc });
          }

          // Part III: 6 x 0.5 = 3.0
          var p3 = 0;
          var p3d = [];
          for (var m = 0; m < 6; m++) {
            var raw = (sheet.answers.p3 && sheet.answers.p3[m]) || '';
            var pok = this.normShort(raw) !== '' && this.normShort(raw) === this.normShort(key.p3[m]);
            if (pok) p3 += 0.5;
            p3d.push({ q: m + 1, ans: raw, ca: key.p3[m] || '', ok: pok });
          }

          p1 = Math.round(p1 * 100) / 100;
          p2 = Math.round(p2 * 100) / 100;
          p3 = Math.round(p3 * 100) / 100;
          var total = Math.round((p1 + p2 + p3) * 100) / 100;

          sheet.scores = { p1: p1, p2: p2, p3: p3, total: total };
          sheet.details = { p1: p1d, p2: p2d, p3: p3d };
          sheet.warnings = warns;
          if (sheet.status !== 'verified') sheet.status = warns.length ? 'warning' : 'ok';
          return sheet;
        },

        regradeAll: function () {
          for (var i = 0; i < this.state.results.length; i++) {
            this.gradeSheet(this.state.results[i]);
          }
          this.saveState();
        },

        /* ==================== NAVIGATION ==================== */
        renderNav: function () {
          var warns = this.state.results.filter(function (r) { return r.status === 'warning'; }).length;
          var dHtml = '';
          var mHtml = '';
          for (var i = 0; i < this.navItems.length; i++) {
            var it = this.navItems[i];
            var active = this.tab === it.id ? 'active' : '';
            var dBadge = (it.id === 'inspector' && warns > 0) ? '<span class="nav-badge">' + warns + '</span>' : '';
            var mBadge = (it.id === 'inspector' && warns > 0) ? '<span class="mobile-nav-badge">' + warns + '</span>' : '';
            dHtml += '<button class="nav-btn ' + active + '" onclick="App.switchTab(\'' + it.id + '\')"><span>' + it.ico + '</span><span>' + it.label + '</span>' + dBadge + '</button>';
            mHtml += '<button class="mobile-nav-btn ' + active + '" onclick="App.switchTab(\'' + it.id + '\')"><span class="ico">' + it.ico + '</span><span>' + it.short + '</span>' + mBadge + '</button>';
          }
          document.getElementById('desktop-nav').innerHTML = dHtml;
          document.getElementById('mobile-nav').innerHTML = mHtml;
        },

        switchTab: function (id) {
          MobileFX.haptic(8);
          if (this.tab === 'scanner' && id !== 'scanner') this.stopCamera();
          this.tab = id;
          this.renderNav();
          this.renderTab();
          window.scrollTo(0, 0);
        },

        renderTab: function () {
          var meta = {
            dashboard: ['Tổng quan Kỳ thi', this.state.examName],
            exam: ['Kho Đáp án & Nhập Thông minh', 'Chuẩn Toán THPT • Excel / Word / Mã QR'],
            scanner: ['Quét & Chấm bài (AI OMR)', 'Camera điện thoại, Tải ảnh & Phòng Lab Mô phỏng'],
            inspector: ['Hậu kiểm & Sửa lỗi', 'Đối chiếu ảnh gốc, sửa đáp án & Nhật ký hậu kiểm'],
            analytics: ['Thống kê & Phổ điểm', 'Biểu đồ phổ điểm, phân tích câu hỏi & Xuất Excel'],
            print: ['Tạo & In Phiếu TLTN A4', 'Mẫu phiếu chuẩn Bộ GD&ĐT (Công văn mới)']
          };
          document.getElementById('page-title').textContent = meta[this.tab][0];
          document.getElementById('page-subtitle').textContent = meta[this.tab][1];

          var el = document.getElementById('main-content');
          if (this.tab === 'dashboard') this.renderDashboard(el);
          else if (this.tab === 'exam') this.renderExam(el);
          else if (this.tab === 'scanner') this.renderScanner(el);
          else if (this.tab === 'inspector') this.renderInspector(el);
          else if (this.tab === 'analytics') this.renderAnalytics(el);
          else if (this.tab === 'print') this.renderPrint(el);
        },

        toast: function (msg, type) {
          var colors = { success: '#059669', error: '#dc2626', warn: '#d97706', info: '#1e40af' };
          var d = document.createElement('div');
          d.className = 'toast';
          d.style.background = colors[type] || '#0f172a';
          d.textContent = msg;
          document.getElementById('toast-wrap').appendChild(d);
          setTimeout(function () { if (d.parentNode) d.parentNode.removeChild(d); }, 3000);
        },

        openModal: function (html) {
          document.getElementById('modal-box').innerHTML = html;
          document.getElementById('modal-root').classList.add('open');
        },

        closeModal: function () {
          this.stopQRCamera();
          document.getElementById('modal-root').classList.remove('open');
        },

        /* ==================== PURE SVG BAR CHART ==================== */
        buildSVGBarChart: function (labels, values, maxVal, color) {
          var W = 560, H = 205, padL = 28, padB = 26, padT = 20, padR = 10;
          var chartW = W - padL - padR;
          var chartH = H - padT - padB;
          var max = Math.max(maxVal || 1, 1);
          for (var k = 0; k < values.length; k++) if (values[k] > max) max = values[k];
          var gap = chartW / labels.length;
          var barW = gap * 0.62;
          var bars = '';
          for (var i = 0; i < labels.length; i++) {
            var v = values[i];
            var bh = (v / max) * chartH;
            var x = padL + i * gap + (gap - barW) / 2;
            var y = padT + chartH - bh;
            bars += '<rect x="' + x.toFixed(1) + '" y="' + y.toFixed(1) + '" width="' + barW.toFixed(1) + '" height="' + bh.toFixed(1) + '" rx="5" fill="' + (color || '#1e40af') + '" />';
            bars += '<text x="' + (x + barW / 2).toFixed(1) + '" y="' + (y - 5).toFixed(1) + '" text-anchor="middle" font-size="11" font-weight="700" fill="currentColor">' + v + '</text>';
            bars += '<text x="' + (x + barW / 2).toFixed(1) + '" y="' + (H - 8) + '" text-anchor="middle" font-size="10.5" fill="#64748b">' + labels[i] + '</text>';
          }
          return '<svg viewBox="0 0 ' + W + ' ' + H + '" style="width:100%;height:auto;display:block;"><line x1="' + padL + '" y1="' + (padT + chartH) + '" x2="' + (W - padR) + '" y2="' + (padT + chartH) + '" stroke="#cbd5e1" stroke-width="1" />' + bars + '</svg>';
        },

        /* ==================== 1. DASHBOARD ==================== */
        renderDashboard: function (el) {
          var res = this.state.results;
          var n = res.length;
          var sum = 0, max = 0, pass = 0;
          var bins = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
          for (var i = 0; i < n; i++) {
            var sc = res[i].scores.total;
            sum += sc;
            if (sc > max) max = sc;
            if (sc >= 5) pass++;
            bins[Math.min(9, Math.floor(sc))]++;
          }
          var avg = n ? (sum / n).toFixed(2) : '0.00';
          var maxStr = n ? max.toFixed(2) : '—';
          var passPct = n ? ((pass / n) * 100).toFixed(1) + '%' : '0%';

          var recentHtml = '<div style="text-align:center;padding:32px 10px;color:var(--muted);font-size:13px;">Chưa có bài thi nào.<br>Nhấn <b>"Tạo nhanh 10 bài thi mẫu"</b> để trải nghiệm ngay!</div>';
          if (n > 0) {
            recentHtml = '<div style="display:flex;flex-direction:column;gap:8px;max-height:240px;overflow-y:auto;">';
            var lim = Math.min(n, 6);
            for (var j = 0; j < lim; j++) {
              var r = res[j];
              var stBadge = r.status === 'warning' ? '<span class="badge badge-warn">Lỗi</span>' : (r.status === 'verified' ? '<span class="badge badge-ok">Đã duyệt</span>' : '');
              var scColor = r.scores.total >= 8 ? 'var(--success)' : (r.scores.total < 5 ? 'var(--danger)' : 'var(--text)');
              recentHtml += '<div onclick="App.openInspector(\'' + r.id + '\')" style="cursor:pointer;display:flex;justify-content:space-between;align-items:center;padding:10px 12px;border:1px solid var(--border);border-radius:10px;">' +
                '<div><div style="font-weight:700;font-size:13px;">' + r.studentName + ' ' + stBadge + '</div><div style="font-size:11.5px;color:var(--muted);">SBD: ' + r.sbd + ' • Mã đề: ' + r.examCode + '</div></div>' +
                '<div style="font-size:16px;font-weight:800;color:' + scColor + ';">' + r.scores.total.toFixed(2) + '</div></div>';
            }
            recentHtml += '</div>';
          }

          el.innerHTML =
            '<div class="hero-banner">' +
              '<div>' +
                '<div style="font-size:16.5px;font-weight:800;">Chào mừng đến với Hệ thống Chấm thi Trắc nghiệm — Thầy Phạm Duy Quốc</div>' +
                '<div style="font-size:12.5px;color:#cbd5e1;margin-top:3px;">' + this.state.schoolName + ' • Chuẩn cấu trúc Toán THPT Bộ GD&ĐT.</div>' +
              '</div>' +
              '<div style="display:flex;gap:8px;flex-wrap:wrap;">' +
                '<button class="btn btn-success" onclick="App.simulateBatch(10)">⚡ Tạo nhanh 10 bài thi mẫu</button>' +
                '<button class="btn btn-outline" style="background:rgba(255,255,255,0.12);color:#fff;border-color:rgba(255,255,255,0.25);" onclick="App.switchTab(\'scanner\')">📷 Quét bài ngay</button>' +
              '</div>' +
            '</div>' +
            '<div class="grid grid-4" style="margin-bottom:16px;">' +
              '<div class="kpi-card"><div class="kpi-label">Số bài đã chấm</div><div class="kpi-value">' + n + '</div><div class="kpi-sub">Kho đáp án: ' + Object.keys(this.state.keys).length + ' mã đề</div></div>' +
              '<div class="kpi-card"><div class="kpi-label">Điểm trung bình</div><div class="kpi-value" style="color:var(--primary);">' + avg + '</div><div class="kpi-sub">Thang điểm 10,00</div></div>' +
              '<div class="kpi-card"><div class="kpi-label">Điểm cao nhất</div><div class="kpi-value" style="color:var(--success);">' + maxStr + '</div><div class="kpi-sub">Thành tích tốt nhất</div></div>' +
              '<div class="kpi-card"><div class="kpi-label">Tỷ lệ đạt (≥ 5.0)</div><div class="kpi-value" style="color:#7c3aed;">' + passPct + '</div><div class="kpi-sub">Trên tổng ' + n + ' thí sinh</div></div>' +
            '</div>' +
            '<div class="grid grid-2">' +
              '<div class="card"><div class="card-title"><span>Phổ điểm Môn Toán (0 - 10)</span><button class="btn btn-outline btn-sm" onclick="App.switchTab(\'analytics\')">Xem chi tiết →</button></div>' +
                this.buildSVGBarChart(['0-1','1-2','2-3','3-4','4-5','5-6','6-7','7-8','8-9','9-10'], bins) +
              '</div>' +
              '<div class="card"><div class="card-title"><span>Bài mới chấm gần đây</span><button class="btn btn-outline btn-sm" onclick="App.switchTab(\'inspector\')">Hậu kiểm (' + n + ')</button></div>' + recentHtml + '</div>' +
            '</div>';
        },

        /* ==================== 2. ANSWER KEYS & SMART IMPORT ==================== */
        renderExam: function (el) {
          var codes = Object.keys(this.state.keys);
          if (!this.state.keys[this.activeKey] && codes.length) this.activeKey = codes[0];
          var k = this.state.keys[this.activeKey];

          var tabsHtml = '';
          for (var c = 0; c < codes.length; c++) {
            var code = codes[c];
            tabsHtml += '<button class="tab-btn ' + (code === this.activeKey ? 'active' : '') + '" onclick="App.activeKey=\'' + code + '\';App.renderTab()">Mã đề ' + code + '</button>';
          }
          if (codes.length > 1) {
            tabsHtml += '<button class="btn btn-danger btn-sm" style="margin-left:auto;" onclick="App.deleteKey(\'' + this.activeKey + '\')">Xóa mã ' + this.activeKey + '</button>';
          }

          var p1Html = '';
          var p2Html = '';
          var p3Html = '';
          if (k) {
            var opts = ['A', 'B', 'C', 'D'];
            for (var i = 0; i < 12; i++) {
              var btns = '';
              for (var o = 0; o < 4; o++) {
                btns += '<button class="ans-pill ' + (k.p1[i] === opts[o] ? 'active' : '') + '" onclick="App.setKeyP1(' + i + ',\'' + opts[o] + '\')">' + opts[o] + '</button>';
              }
              p1Html += '<div style="display:flex;align-items:center;justify-content:space-between;padding:8px 10px;border:1px solid var(--border);border-radius:10px;"><span style="font-weight:700;font-size:12px;">Câu ' + (i + 1) + '</span><div style="display:flex;gap:4px;">' + btns + '</div></div>';
            }

            var subs = ['a', 'b', 'c', 'd'];
            for (var j = 0; j < 4; j++) {
              var rows = '';
              for (var s = 0; s < 4; s++) {
                var sk = subs[s];
                rows += '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:5px;"><span style="font-size:12px;font-weight:600;">Ý ' + sk + ')</span><div style="display:flex;gap:4px;">' +
                  '<button class="ans-pill ' + (k.p2[j][sk] === 'D' ? 'active-d' : '') + '" onclick="App.setKeyP2(' + j + ',\'' + sk + '\',\'D\')">Đ</button>' +
                  '<button class="ans-pill ' + (k.p2[j][sk] === 'S' ? 'active-s' : '') + '" onclick="App.setKeyP2(' + j + ',\'' + sk + '\',\'S\')">S</button>' +
                  '</div></div>';
              }
              p2Html += '<div style="padding:10px;border:1px solid var(--border);border-radius:10px;"><div style="font-weight:700;font-size:12.5px;margin-bottom:8px;border-bottom:1px solid var(--border);padding-bottom:4px;">Câu ' + (j + 1) + '</div>' + rows + '</div>';
            }

            for (var m = 0; m < 6; m++) {
              p3Html += '<div style="padding:8px;border:1px solid var(--border);border-radius:10px;"><div style="font-size:11.5px;font-weight:700;margin-bottom:4px;">Câu ' + (m + 1) + '</div><input class="input" style="text-align:center;font-weight:700;color:var(--primary);" maxlength="6" value="' + (k.p3[m] || '') + '" onchange="App.setKeyP3(' + m + ',this.value)"></div>';
            }
          }

          el.innerHTML =
            '<div class="card">' +
              '<div class="card-title">' +
                '<span>Kho Đáp án Đa Mã Đề (Chuẩn Toán THPT)</span>' +
                '<div style="display:flex;gap:8px;flex-wrap:wrap;">' +
                  '<button class="btn btn-success btn-sm" onclick="App.openSmartImport(\'excel\')">📥 Nhập Excel / Word / QR</button>' +
                  '<button class="btn btn-primary btn-sm" onclick="App.promptAddKey()">+ Thêm mã đề</button>' +
                  (k ? '<button class="btn btn-outline btn-sm" onclick="App.openQRGenerator(\'' + this.activeKey + '\')">📱 Tạo mã QR Đáp án</button>' : '') +
                '</div>' +
              '</div>' +
              '<div class="tabs" style="border-bottom:1px solid var(--border);padding-bottom:12px;">' + tabsHtml + '</div>' +
              (k ? (
                '<div style="margin-bottom:18px;">' +
                  '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">' +
                    '<span style="font-weight:700;font-size:13.5px;">Phần I: 12 câu Trắc nghiệm (0,25đ/câu • 3,0đ)</span>' +
                    '<div style="display:flex;gap:6px;"><input id="quick-p1" class="input" style="width:170px;padding:5px 10px;" maxlength="12" placeholder="Dán nhanh 12 ký tự..."><button class="btn btn-outline btn-sm" onclick="App.quickPasteP1()">Áp dụng</button></div>' +
                  '</div>' +
                  '<div class="grid grid-4">' + p1Html + '</div>' +
                '</div>' +
                '<div style="margin-bottom:18px;">' +
                  '<div style="font-weight:700;font-size:13.5px;margin-bottom:10px;">Phần II: 4 câu Đúng / Sai (1ý: 0,1đ • 2ý: 0,25đ • 3ý: 0,5đ • 4ý: 1,0đ • 4,0đ)</div>' +
                  '<div class="grid grid-4">' + p2Html + '</div>' +
                '</div>' +
                '<div>' +
                  '<div style="font-weight:700;font-size:13.5px;margin-bottom:10px;">Phần III: 6 câu Trả lời ngắn (0,5đ/câu • 3,0đ)</div>' +
                  '<div class="grid grid-6">' + p3Html + '</div>' +
                '</div>'
              ) : '') +
            '</div>';
        },

        setKeyP1: function (i, v) { this.state.keys[this.activeKey].p1[i] = v; this.regradeAll(); this.renderTab(); },
        setKeyP2: function (i, s, v) { this.state.keys[this.activeKey].p2[i][s] = v; this.regradeAll(); this.renderTab(); },
        setKeyP3: function (i, v) { this.state.keys[this.activeKey].p3[i] = v.trim(); this.regradeAll(); },

        quickPasteP1: function () {
          var inp = document.getElementById('quick-p1');
          var s = String(inp ? inp.value : '').toUpperCase().replace(/[^ABCD]/g, '');
          if (s.length < 12) return this.toast('Vui lòng nhập đủ 12 ký tự A/B/C/D!', 'warn');
          for (var i = 0; i < 12; i++) this.state.keys[this.activeKey].p1[i] = s[i];
          this.regradeAll();
          this.renderTab();
          this.toast('Đã cập nhật nhanh 12 câu Phần I!', 'success');
        },

        promptAddKey: function () {
          this.openModal(
            '<h3 style="margin-bottom:10px;">Thêm Mã Đề Mới</h3>' +
            '<input id="new-code-inp" class="input" maxlength="4" placeholder="Nhập mã đề (VD: 0105)" style="margin-bottom:14px;">' +
            '<div style="display:flex;justify-content:flex-end;gap:8px;">' +
              '<button class="btn btn-outline" onclick="App.closeModal()">Hủy</button>' +
              '<button class="btn btn-primary" onclick="App.addKeyNow()">Tạo mã đề</button>' +
            '</div>'
          );
        },

        addKeyNow: function () {
          var c = String(document.getElementById('new-code-inp').value || '').trim();
          if (!c) return this.toast('Vui lòng nhập mã đề!', 'warn');
          if (this.state.keys[c]) return this.toast('Mã đề đã tồn tại!', 'error');
          this.state.keys[c] = cloneObj(this.state.keys[this.activeKey] || DEFAULT_KEYS['0101']);
          this.activeKey = c;
          this.saveState();
          this.closeModal();
          this.renderTab();
          this.toast('Đã thêm mã đề ' + c + '!', 'success');
        },

        deleteKey: function (c) {
          delete this.state.keys[c];
          this.activeKey = Object.keys(this.state.keys)[0];
          this.regradeAll();
          this.renderTab();
          this.toast('Đã xóa mã đề ' + c, 'info');
        },

        /* ==================== SMART IMPORT (EXCEL / WORD / QR) ==================== */
        openSmartImport: function (tab) {
          this.smartImport = { tab: tab || 'excel', parsed: {}, rawWord: '', overwrite: true, aiLoading: false };
          this.renderSmartImport();
        },

        renderSmartImport: function () {
          var st = this.smartImport;
          var codes = Object.keys(st.parsed);
          var body = '';

          if (st.tab === 'excel') {
            body =
              '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;background:var(--success-bg);padding:10px 12px;border-radius:10px;margin-bottom:12px;font-size:12.5px;">' +
                '<span>Hỗ trợ <b>.xlsx, .xls, .csv</b> (đọc nhiều mã đề theo cột).</span>' +
                '<button class="btn btn-success btn-sm" onclick="App.downloadSampleExcel()">⬇️ Tải file Excel mẫu</button>' +
              '</div>' +
              '<label class="dropzone">' +
                '<div style="font-size:28px;">📊</div>' +
                '<div style="font-weight:700;font-size:13.5px;margin-top:4px;">Chọn file Excel (.xlsx, .xls) hoặc CSV đáp án</div>' +
                '<input type="file" accept=".xlsx,.xls,.csv,.txt" style="display:none;" onchange="App.handleExcelUpload(event)">' +
              '</label>';
          } else if (st.tab === 'word') {
            body =
              '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;background:var(--primary-light);padding:10px 12px;border-radius:10px;margin-bottom:12px;font-size:12.5px;">' +
                '<span>Hỗ trợ <b>.docx, .doc, .txt</b> hoặc dán trực tiếp từ Word.</span>' +
                '<div style="display:flex;gap:6px;">' +
                  '<button class="btn btn-outline btn-sm" onclick="App.downloadSampleWord()">⬇️ File Word mẫu</button>' +
                  '<button class="btn btn-primary btn-sm" onclick="App.loadSampleWord()">Thử văn bản mẫu</button>' +
                '</div>' +
              '</div>' +
              '<label class="dropzone" style="padding:14px;margin-bottom:10px;">' +
                '<div style="font-weight:700;font-size:13px;">📄 Chọn file Word (.docx / .doc / .txt)</div>' +
                '<input type="file" accept=".docx,.doc,.txt" style="display:none;" onchange="App.handleWordUpload(event)">' +
              '</label>' +
              '<textarea class="textarea" rows="5" placeholder="Dán nội dung đáp án từ Word tại đây..." oninput="App.smartImport.rawWord=this.value">' + st.rawWord + '</textarea>' +
              '<div style="display:flex;gap:8px;margin-top:8px;justify-content:flex-end;flex-wrap:wrap;">' +
                '<button class="btn btn-outline btn-sm" onclick="App.parseWordRegex()">Phân tích Regex</button>' +
                '<button class="btn btn-primary btn-sm" ' + (st.aiLoading ? 'disabled' : '') + ' onclick="App.parseWordAI()">' + (st.aiLoading ? 'Đang phân tích AI...' : '✨ Phân tích bằng AI Gemini') + '</button>' +
              '</div>';
          } else {
            body =
              '<div class="grid grid-2">' +
                '<div class="cam-box" style="aspect-ratio:1/1;">' +
                  '<video id="qr-video" autoplay playsinline webkit-playsinline muted style="display:none;"></video>' +
                  '<canvas id="qr-canvas" style="display:none;"></canvas>' +
                  '<div id="qr-ph" style="text-align:center;font-size:12px;padding:12px;">Nhấn Bật Camera để quét QR</div>' +
                  '<div style="position:absolute;bottom:10px;display:flex;gap:6px;">' +
                    '<button class="btn btn-success btn-sm" onclick="App.startQRCam()">Bật Camera QR</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.stopQRCamera()">Tắt</button>' +
                  '</div>' +
                '</div>' +
                '<div style="display:flex;flex-direction:column;gap:10px;">' +
                  '<label class="dropzone" style="flex:1;display:flex;flex-direction:column;justify-content:center;">' +
                    '<div style="font-size:26px;">🖼️</div>' +
                    '<div style="font-weight:700;font-size:13px;">Tải ảnh chứa Mã QR</div>' +
                    '<input type="file" accept="image/*" style="display:none;" onchange="App.handleQRImage(event)">' +
                  '</label>' +
                  '<div style="display:flex;gap:6px;">' +
                    '<input id="qr-manual-str" class="input" placeholder="Hoặc dán chuỗi QR (EDG26|...)">' +
                    '<button class="btn btn-primary btn-sm" onclick="App.decodeManualQR()">Giải mã</button>' +
                  '</div>' +
                '</div>' +
              '</div>';
          }

          var preview = '';
          if (codes.length > 0) {
            var rowsHtml = '';
            for (var i = 0; i < codes.length; i++) {
              var c = codes[i];
              var x = st.parsed[c];
              rowsHtml += '<div style="padding:8px 10px;border-bottom:1px solid var(--border);font-size:12px;display:flex;justify-content:space-between;align-items:center;">' +
                '<span><b>Mã ' + c + '</b> — P1: ' + x.p1.filter(Boolean).length + '/12 • P2: ' + x.p2.filter(function (o) { return o.a; }).length + '/4 • P3: ' + x.p3.filter(Boolean).length + '/6</span>' +
                '<button class="btn btn-danger btn-sm" style="padding:2px 8px;min-height:28px;" onclick="delete App.smartImport.parsed[\'' + c + '\'];App.renderSmartImport()">Xóa</button></div>';
            }
            preview =
              '<div style="margin-top:14px;padding-top:12px;border-top:1px solid var(--border);">' +
                '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;font-size:12.5px;">' +
                  '<b>Xem trước (' + codes.length + ' mã đề):</b>' +
                  '<label style="font-size:12px;"><input type="checkbox" ' + (st.overwrite ? 'checked' : '') + ' onchange="App.smartImport.overwrite=this.checked"> Ghi đè nếu trùng</label>' +
                '</div>' +
                '<div style="max-height:150px;overflow-y:auto;border:1px solid var(--border);border-radius:10px;">' + rowsHtml + '</div>' +
              '</div>';
          }

          this.openModal(
            '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;">' +
              '<h3 style="font-size:16px;">Nhập Đáp án Thông minh</h3>' +
              '<button class="btn btn-outline btn-sm" onclick="App.closeModal()">✕</button>' +
            '</div>' +
            '<div class="tabs">' +
              '<button class="tab-btn ' + (st.tab === 'excel' ? 'active' : '') + '" onclick="App.stopQRCamera();App.smartImport.tab=\'excel\';App.renderSmartImport()">📊 File Excel</button>' +
              '<button class="tab-btn ' + (st.tab === 'word' ? 'active' : '') + '" onclick="App.stopQRCamera();App.smartImport.tab=\'word\';App.renderSmartImport()">📄 File Word</button>' +
              '<button class="tab-btn ' + (st.tab === 'qr' ? 'active' : '') + '" onclick="App.stopQRCamera();App.smartImport.tab=\'qr\';App.renderSmartImport()">📱 Mã QR</button>' +
            '</div>' +
            body + preview +
            '<div style="display:flex;justify-content:flex-end;gap:8px;margin-top:16px;padding-top:12px;border-top:1px solid var(--border);">' +
              '<button class="btn btn-outline" onclick="App.closeModal()">Đóng</button>' +
              '<button class="btn btn-primary" ' + (codes.length === 0 ? 'disabled' : '') + ' onclick="App.commitSmartImport()">Lưu ' + codes.length + ' mã đề</button>' +
            '</div>'
          );
        },

        commitSmartImport: function () {
          var codes = Object.keys(this.smartImport.parsed);
          for (var i = 0; i < codes.length; i++) {
            var c = codes[i];
            if (!this.state.keys[c] || this.smartImport.overwrite) {
              this.state.keys[c] = this.smartImport.parsed[c];
            }
          }
          this.activeKey = codes[0];
          this.regradeAll();
          this.closeModal();
          this.renderTab();
          this.toast('Đã nhập thành công ' + codes.length + ' mã đề!', 'success');
        },

        downloadSampleExcel: function () {
          var rows = [
            ['Câu', '0105', '0106'],
            ['I.1','A','B'],['I.2','C','D'],['I.3','B','A'],['I.4','D','C'],
            ['I.5','A','B'],['I.6','B','C'],['I.7','C','D'],['I.8','D','A'],
            ['I.9','B','A'],['I.10','A','D'],['I.11','C','B'],['I.12','D','C'],
            ['II.1','DSDS','SDDS'],['II.2','DDSD','DSDD'],['II.3','SDDS','DDSS'],['II.4','DSSD','SDSD'],
            ['III.1','-1,5','2,5'],['III.2','12,5','-3,5'],['III.3','2026','1024'],
            ['III.4','0,75','0,25'],['III.5','-4','15'],['III.6','3,25','-0,5']
          ];
          if (typeof XLSX !== 'undefined') {
            var wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'DapAn');
            XLSX.writeFile(wb, 'Mau_DapAn_Toan_ThayPhamDuyQuoc.xlsx');
            this.toast('Đã tải file Excel mẫu (.xlsx)!', 'success');
          } else {
            var csv = '\uFEFF' + rows.map(function (r) { return r.join(','); }).join('\n');
            this.downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8;' }), 'Mau_DapAn_Toan_ThayPhamDuyQuoc.csv');
            this.toast('Đã tải file mẫu (.csv)!', 'success');
          }
        },

        downloadSampleWord: function () {
          var txt = 'Mã đề 0107\nPhần I: 1.A 2.B 3.C 4.D 5.A 6.C 7.B 8.D 9.A 10.B 11.C 12.D\nPhần II:\nCâu 1: a-Đ, b-S, c-Đ, d-S\nCâu 2: a-Đ, b-Đ, c-S, d-Đ\nCâu 3: a-S, b-Đ, c-Đ, d-S\nCâu 4: a-Đ, b-S, c-S, d-Đ\nPhần III:\nCâu 1: -2,5 | Câu 2: 14,5 | Câu 3: 2026 | Câu 4: 0,5 | Câu 5: -6 | Câu 6: 3,75';
          this.downloadBlob(new Blob(['\uFEFF' + txt], { type: 'application/msword;charset=utf-8;' }), 'Mau_DapAn_Word_Toan.doc');
          this.toast('Đã tải file Word mẫu (.doc)!', 'success');
        },

        handleExcelUpload: function (e) {
          var file = e.target.files[0];
          if (!file) return;
          var self = this;
          var reader = new FileReader();
          reader.onload = function (ev) {
            try {
              var rows = [];
              var isCsv = file.name.toLowerCase().endsWith('.csv') || file.name.toLowerCase().endsWith('.txt');
              if (isCsv || typeof XLSX === 'undefined') {
                rows = String(ev.target.result).split(/\r?\n/).map(function (l) { return l.split(/[,;\t]/); });
              } else {
                var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
                rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
              }
              var parsed = self.parseMatrix(rows);
              var cnt = Object.keys(parsed).length;
              if (!cnt) return self.toast('Không tìm thấy mã đề hợp lệ!', 'warn');
              for (var k in parsed) self.smartImport.parsed[k] = parsed[k];
              self.renderSmartImport();
              self.toast('Đã đọc ' + cnt + ' mã đề từ Excel!', 'success');
            } catch (err) {
              self.toast('Lỗi đọc file Excel: ' + err.message, 'error');
            }
          };
          if (file.name.toLowerCase().endsWith('.csv') || file.name.toLowerCase().endsWith('.txt') || typeof XLSX === 'undefined') {
            reader.readAsText(file);
          } else {
            reader.readAsArrayBuffer(file);
          }
        },

        parseMatrix: function (rows) {
          var out = {};
          if (!rows || rows.length < 2) return out;
          var hdr = rows[0].map(function (x) { return String(x || '').trim(); });
          var cols = [];
          for (var c = 1; c < hdr.length; c++) {
            var m = hdr[c].match(/\d{3,4}/);
            if (m) cols.push({ col: c, code: m[0] });
          }
          for (var ci = 0; ci < cols.length; ci++) {
            var col = cols[ci].col;
            var code = cols[ci].code;
            var k = { p1: Array(12).fill(''), p2: [{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' }], p3: Array(6).fill('') };
            for (var r = 1; r < rows.length; r++) {
              var lbl = String(rows[r][0] || '').trim().toUpperCase();
              var val = String(rows[r][col] || '').trim();
              if (!lbl || !val) continue;
              var m2 = lbl.match(/^(?:II\.|P2\.)(\d+)$/);
              var m3 = lbl.match(/^(?:III\.|P3\.)(\d+)$/);
              var m1 = lbl.match(/^(?:I\.|P1\.|CÂU\s*)?(\d+)$/);
              if (m2) {
                var i2 = parseInt(m2[1], 10) - 1;
                if (i2 >= 0 && i2 < 4) {
                  var s2 = val.toUpperCase().replace(/Đ/g, 'D').replace(/[^DS]/g, '');
                  k.p2[i2] = { a: s2[0] || '', b: s2[1] || '', c: s2[2] || '', d: s2[3] || '' };
                }
              } else if (m3) {
                var i3 = parseInt(m3[1], 10) - 1;
                if (i3 >= 0 && i3 < 6) k.p3[i3] = val.replace(/\./g, ',');
              } else if (m1) {
                var i1 = parseInt(m1[1], 10) - 1;
                if (i1 >= 0 && i1 < 12) k.p1[i1] = val.toUpperCase().replace(/[^ABCD]/g, '')[0] || '';
              }
            }
            out[code] = k;
          }
          return out;
        },

        loadSampleWord: function () {
          this.smartImport.rawWord = 'Mã đề 0107\nPhần I: 1.A 2.B 3.C 4.D 5.A 6.C 7.B 8.D 9.A 10.B 11.C 12.D\nPhần II:\nCâu 1: a-Đ, b-S, c-Đ, d-S\nCâu 2: a-Đ, b-Đ, c-S, d-Đ\nCâu 3: a-S, b-Đ, c-Đ, d-S\nCâu 4: a-Đ, b-S, c-S, d-Đ\nPhần III:\nCâu 1: -2,5 | Câu 2: 14,5 | Câu 3: 2026 | Câu 4: 0,5 | Câu 5: -6 | Câu 6: 3,75';
          this.parseWordRegex();
        },

        handleWordUpload: function (e) {
          var file = e.target.files[0];
          if (!file) return;
          var self = this;
          if (file.name.toLowerCase().endsWith('.docx') && typeof mammoth !== 'undefined') {
            file.arrayBuffer().then(function (buf) {
              return mammoth.extractRawText({ arrayBuffer: buf });
            }).then(function (res) {
              self.smartImport.rawWord = (res.value || '').trim();
              self.parseWordRegex();
            }).catch(function () {
              self.toast('Không đọc được .docx, hãy dán văn bản trực tiếp!', 'warn');
            });
          } else {
            file.text().then(function (txt) {
              self.smartImport.rawWord = txt.replace(/<[^>]+>/g, ' ').trim();
              self.parseWordRegex();
            });
          }
        },

        parseWordRegex: function () {
          var txt = (this.smartImport.rawWord || '').trim();
          if (!txt) return this.toast('Vui lòng nhập hoặc tải văn bản Word!', 'warn');
          var blocks = txt.split(/(?=(?:MÃ\s*ĐỀ|ĐỀ)\s*[:\-]?\s*\d{3,4})/i).filter(function (b) { return b.trim(); });
          for (var bi = 0; bi < blocks.length; bi++) {
            var b = blocks[bi];
            var cm = b.match(/(?:MÃ\s*ĐỀ|ĐỀ)\s*[:\-]?\s*(\d{3,4})/i);
            var code = cm ? cm[1] : '0109';
            var k = { p1: Array(12).fill(''), p2: [{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' }], p3: Array(6).fill('') };
            var p1s = b.split(/PHẦN\s*II/i)[0] || b;
            var p2s = (b.split(/PHẦN\s*II/i)[1] || '').split(/PHẦN\s*III/i)[0] || '';
            var p3s = b.split(/PHẦN\s*III/i)[1] || '';

            var r1 = /(\d{1,2})\s*[.:\-\)]\s*([ABCD])(?![a-z])/gi, m1;
            while ((m1 = r1.exec(p1s)) !== null) {
              var i1 = parseInt(m1[1], 10) - 1;
              if (i1 >= 0 && i1 < 12) k.p1[i1] = m1[2].toUpperCase();
            }

            var lines2 = p2s.split(/\n/).filter(function (l) { return /câu\s*\d/i.test(l); });
            var subKeys = ['a', 'b', 'c', 'd'];
            for (var li = 0; li < lines2.length; li++) {
              var l = lines2[li];
              var cm2 = l.match(/câu\s*(\d)/i);
              var idx = cm2 ? parseInt(cm2[1], 10) - 1 : li;
              if (idx >= 0 && idx < 4) {
                for (var si = 0; si < 4; si++) {
                  var sk = subKeys[si];
                  var sm = l.match(new RegExp(sk + '\\s*[\\-:.\\)]\\s*(Đ|D|S)', 'i'));
                  if (sm) k.p2[idx][sk] = sm[1].toUpperCase() === 'S' ? 'S' : 'D';
                }
              }
            }

            var r3 = /câu\s*(\d)\s*[:.\-]\s*([\-0-9,\.]+)/gi, m3;
            while ((m3 = r3.exec(p3s)) !== null) {
              var i3 = parseInt(m3[1], 10) - 1;
              if (i3 >= 0 && i3 < 6) k.p3[i3] = m3[2].replace(/\./g, ',');
            }
            this.smartImport.parsed[code] = k;
          }
          this.renderSmartImport();
          this.toast('Đã phân tích đáp án từ văn bản!', 'success');
        },

        parseWordAI: function () {
          var txt = (this.smartImport.rawWord || '').trim();
          if (!txt) return this.toast('Vui lòng nhập văn bản trước!', 'warn');
          var self = this;
          this.smartImport.aiLoading = true;
          this.renderSmartImport();
          fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-3-flash-preview:generateContent?key=', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              contents: [{ parts: [{ text: 'Trích xuất đáp án Toán THPT từ văn bản sau thành JSON mảng [{code, p1(12 ký tự A/B/C/D), p2(4 object {a,b,c,d} giá trị D/S), p3(6 chuỗi số)}]:\n' + txt.slice(0, 5000) }] }],
              generationConfig: { responseMimeType: 'application/json' }
            })
          }).then(function (r) { return r.json(); }).then(function (data) {
            var arr = JSON.parse(data && data.candidates && data.candidates[0] && data.candidates[0].content && data.candidates[0].content.parts[0].text || '[]');
            for (var i = 0; i < arr.length; i++) {
              if (arr[i].code) self.smartImport.parsed[arr[i].code] = { p1: arr[i].p1 || [], p2: arr[i].p2 || [], p3: arr[i].p3 || [] };
            }
            self.toast('AI Gemini đã bóc tách ' + arr.length + ' mã đề!', 'success');
          }).catch(function () {
            self.toast('Chưa kết nối AI, tự động dùng Regex dự phòng.', 'warn');
            self.parseWordRegex();
          }).finally(function () {
            self.smartImport.aiLoading = false;
            self.renderSmartImport();
          });
        },

        encodeQR: function (code, k) {
          return 'EDG26|' + code + '|' + k.p1.join('') + '|' +
            k.p2.map(function (x) { return x.a + x.b + x.c + x.d; }).join(',') + '|' +
            k.p3.map(function (v) { return String(v).replace(/,/g, '.'); }).join(';');
        },

        decodeQR: function (str) {
          var s = String(str || '').trim();
          if (s.indexOf('EDG26|') === 0) {
            var p = s.split('|');
            return {
              code: p[1] || '0101',
              key: {
                p1: (p[2] || '').split('').slice(0, 12),
                p2: (p[3] || '').split(',').slice(0, 4).map(function (g) { return { a: g[0] || '', b: g[1] || '', c: g[2] || '', d: g[3] || '' }; }),
                p3: (p[4] || '').split(';').slice(0, 6).map(function (v) { return v.replace(/\./g, ','); })
              }
            };
          }
          return null;
        },

        decodeManualQR: function () {
          var inp = document.getElementById('qr-manual-str');
          var d = this.decodeQR(inp ? inp.value : '');
          if (!d) return this.toast('Chuỗi QR không đúng định dạng EDG26|...', 'warn');
          this.smartImport.parsed[d.code] = d.key;
          this.renderSmartImport();
          MobileFX.beep(1040, 0.1);
          this.toast('Giải mã thành công Mã đề ' + d.code + '!', 'success');
        },

        openQRGenerator: function (code) {
          var k = this.state.keys[code];
          var str = this.encodeQR(code, k);
          this.openModal(
            '<div style="text-align:center;">' +
              '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">' +
                '<h3>Thẻ Mã QR Đáp án — Mã đề ' + code + '</h3>' +
                '<button class="btn btn-outline btn-sm" onclick="App.closeModal()">✕</button>' +
              '</div>' +
              '<div style="display:inline-block;padding:12px;border:1px solid var(--border);border-radius:12px;background:#fff;margin:8px 0;">' +
                '<canvas id="qr-gen-canvas"></canvas>' +
              '</div>' +
              '<div style="font-family:monospace;font-size:11px;background:rgba(100,116,139,0.1);padding:8px;border-radius:8px;word-break:break-all;margin-bottom:14px;">' + str + '</div>' +
              '<div style="display:flex;justify-content:center;gap:8px;flex-wrap:wrap;">' +
                '<button class="btn btn-primary btn-sm" onclick="App.downloadQR(\'' + code + '\')">⬇️ Tải ảnh PNG</button>' +
                '<button class="btn btn-outline btn-sm" onclick="App.copyText(\'' + str + '\')">📋 Sao chép mã</button>' +
                '<button class="btn btn-outline btn-sm" onclick="window.print()">🖨️ In thẻ QR</button>' +
              '</div>' +
            '</div>'
          );
          setTimeout(function () {
            var c = document.getElementById('qr-gen-canvas');
            if (c) drawOfflineQR(c, str);
          }, 30);
        },

        downloadQR: function (code) {
          var c = document.getElementById('qr-gen-canvas');
          if (!c) return;
          var a = document.createElement('a');
          a.href = c.toDataURL('image/png');
          a.download = 'QR_DapAn_' + code + '.png';
          a.click();
        },

        copyText: function (txt) {
          var ta = document.createElement('textarea');
          ta.value = txt;
          document.body.appendChild(ta);
          ta.select();
          try { document.execCommand('copy'); this.toast('Đã sao chép chuỗi mã chia sẻ!', 'success'); } catch (e) {}
          document.body.removeChild(ta);
        },

        startQRCam: function () {
          var self = this;
          if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
            return this.toast('Trình duyệt không hỗ trợ Camera trực tiếp — Hãy dán chuỗi QR!', 'warn');
          }
          this.stopQRCamera();
          navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment' } }).then(function (stream) {
            self.qrStream = stream;
            var v = document.getElementById('qr-video');
            if (!v) return;
            v.srcObject = stream;
            v.style.display = 'block';
            document.getElementById('qr-ph').style.display = 'none';
            var c = document.getElementById('qr-canvas');
            var ctx = c.getContext('2d');
            var scan = function () {
              if (!self.qrStream) return;
              if (v.readyState === v.HAVE_ENOUGH_DATA && typeof jsQR !== 'undefined') {
                c.width = v.videoWidth; c.height = v.videoHeight;
                ctx.drawImage(v, 0, 0);
                var qr = jsQR(ctx.getImageData(0, 0, c.width, c.height).data, c.width, c.height);
                if (qr && qr.data) {
                  var d = self.decodeQR(qr.data);
                  if (d) {
                    MobileFX.beep(1040, 0.12);
                    self.stopQRCamera();
                    self.smartImport.parsed[d.code] = d.key;
                    self.renderSmartImport();
                    self.toast('Quét QR thành công: Mã đề ' + d.code + '!', 'success');
                    return;
                  }
                }
              }
              self.qrRaf = requestAnimationFrame(scan);
            };
            self.qrRaf = requestAnimationFrame(scan);
          }).catch(function () {
            self.toast('Không mở được Camera quét QR.', 'warn');
          });
        },

        stopQRCamera: function () {
          if (this.qrRaf) cancelAnimationFrame(this.qrRaf);
          this.qrRaf = null;
          if (this.qrStream) {
            this.qrStream.getTracks().forEach(function (t) { t.stop(); });
            this.qrStream = null;
          }
        },

        handleQRImage: function (e) {
          var f = e.target.files[0];
          if (!f) return;
          if (typeof jsQR === 'undefined') return this.toast('Chế độ ngoại tuyến: hãy dán chuỗi mã EDG26|... vào ô bên dưới!', 'warn');
          var self = this;
          var img = new Image();
          img.onload = function () {
            var c = document.createElement('canvas');
            c.width = img.width; c.height = img.height;
            var ctx = c.getContext('2d');
            ctx.drawImage(img, 0, 0);
            var qr = jsQR(ctx.getImageData(0, 0, c.width, c.height).data, c.width, c.height);
            var d = qr ? self.decodeQR(qr.data) : null;
            if (!d) return self.toast('Không tìm thấy mã QR hợp lệ trong ảnh!', 'error');
            self.smartImport.parsed[d.code] = d.key;
            self.renderSmartImport();
            self.toast('Giải mã QR thành công: Mã đề ' + d.code + '!', 'success');
          };
          img.src = URL.createObjectURL(f);
        },

        /* ==================== 3. SCANNER & SIMULATION LAB ==================== */
        renderScanner: function (el) {
          var sub = '';
          if (this.scannerSubTab === 'camera') {
            sub =
              '<div class="card">' +
                '<div class="card-title">' +
                  '<span>Quét Phiếu TLTN bằng Camera (iOS & Android)</span>' +
                  '<div style="display:flex;gap:6px;flex-wrap:wrap;">' +
                    '<button class="btn btn-primary btn-sm" onclick="App.startCamera()">▶ Mở Camera trực tiếp</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.flipCamera()">🔄 Đổi Cam</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.stopCamera()">⏹ Tắt</button>' +
                  '</div>' +
                '</div>' +
                '<div style="background:var(--primary-light);border:1px dashed var(--primary);border-radius:12px;padding:12px;margin-bottom:14px;display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;">' +
                  '<div style="font-size:12.5px;"><b>Khuyên dùng trên iPhone / Android:</b> Chụp siêu nét bằng Camera gốc của máy (tự nén 1600px chống tràn RAM).</div>' +
                  '<label class="btn btn-primary" style="cursor:pointer;">📸 Chụp bài bằng Camera điện thoại<input type="file" accept="image/*" capture="environment" style="display:none;" onchange="App.handleBatchImages(event)"></label>' +
                '</div>' +
                '<div class="cam-box" style="max-width:600px;margin:0 auto;">' +
                  '<video id="omr-video" autoplay playsinline webkit-playsinline muted style="display:none;"></video>' +
                  '<div id="omr-cam-ph" style="text-align:center;padding:20px;">Nhấn <b>"Mở Camera trực tiếp"</b> và căn chỉnh 4 góc phiếu vào khung xanh</div>' +
                  '<div class="cam-reticle"><div class="corner c-tl"></div><div class="corner c-tr"></div><div class="corner c-bl"></div><div class="corner c-br"></div></div>' +
                '</div>' +
                '<div style="text-align:center;margin-top:14px;">' +
                  '<button id="btn-snap" class="btn btn-success" disabled onclick="App.captureCamera()">📸 Chụp & Chấm bằng AI Vision</button>' +
                '</div>' +
              '</div>';
          } else if (this.scannerSubTab === 'upload') {
            sub =
              '<div class="card">' +
                '<div class="card-title">Chọn ảnh Phiếu thi từ Thư viện (Chấm bằng Gemini Vision AI)</div>' +
                '<label class="dropzone" style="padding:36px;">' +
                  '<div style="font-size:34px;">🖼️</div>' +
                  '<div style="font-weight:700;font-size:15px;margin-top:6px;">Nhấn để chọn nhiều ảnh phiếu TLTN (.jpg, .png)</div>' +
                  '<div style="font-size:12px;color:var(--muted);margin-top:4px;">Tự động nén ảnh tối đa 1600px và chấm bằng Gemini Vision AI</div>' +
                  '<input type="file" accept="image/*" multiple style="display:none;" onchange="App.handleBatchImages(event)">' +
                '</label>' +
              '</div>';
          } else {
            var codeOpts = Object.keys(this.state.keys).map(function (c) { return '<option value="' + c + '">Mã đề ' + c + '</option>'; }).join('');
            sub =
              '<div class="card">' +
                '<div class="card-title">Phòng Lab Mô phỏng OMR trên HTML5 Canvas</div>' +
                '<p style="font-size:13px;color:var(--muted);margin-bottom:14px;">Vẽ phiếu trả lời trắc nghiệm chân thực đã tô bút chì lên Canvas và chạy quy trình chấm điểm chuẩn Bộ GD&ĐT ngay lập tức.</p>' +
                '<div class="grid grid-3" style="margin-bottom:14px;">' +
                  '<div><label style="font-size:12px;font-weight:700;display:block;margin-bottom:4px;">Chọn Mã đề</label><select id="lab-code" class="select">' + codeOpts + '</select></div>' +
                  '<div><label style="font-size:12px;font-weight:700;display:block;margin-bottom:4px;">Mức độ làm bài</label><select id="lab-skill" class="select"><option value="0.88">Học sinh Giỏi (~8.5 - 9.5đ)</option><option value="0.68" selected>Học sinh Khá (~6.5 - 8.0đ)</option><option value="0.45">Trung bình (~4.0 - 5.5đ)</option></select></div>' +
                  '<div><label style="font-size:12px;font-weight:700;display:block;margin-bottom:4px;">Chèn lỗi tô (test Hậu kiểm)</label><select id="lab-err" class="select"><option value="yes" selected>Có chèn lỗi tô đúp / mờ SBD</option><option value="no">Không chèn lỗi (Sạch 100%)</option></select></div>' +
                '</div>' +
                '<div style="display:flex;gap:8px;flex-wrap:wrap;">' +
                  '<button class="btn btn-primary" onclick="App.runLabSim(1)">🧪 Chấm 1 bài mô phỏng ngay</button>' +
                  '<button class="btn btn-success" onclick="App.runLabSim(10)">⚡ Chấm nhanh 10 bài mô phỏng</button>' +
                '</div>' +
              '</div>';
          }

          el.innerHTML =
            '<div class="tabs">' +
              '<button class="tab-btn ' + (this.scannerSubTab === 'camera' ? 'active' : '') + '" onclick="App.scannerSubTab=\'camera\';App.renderTab()">📷 Camera điện thoại</button>' +
              '<button class="tab-btn ' + (this.scannerSubTab === 'upload' ? 'active' : '') + '" onclick="App.stopCamera();App.scannerSubTab=\'upload\';App.renderTab()">🖼️ Chọn ảnh thư viện</button>' +
              '<button class="tab-btn ' + (this.scannerSubTab === 'lab' ? 'active' : '') + '" onclick="App.stopCamera();App.scannerSubTab=\'lab\';App.renderTab()">🧪 Phòng Lab Mô phỏng</button>' +
            '</div>' + sub;
        },

        compressImage: function (fileOrUrl, cb) {
          var img = new Image();
          img.onload = function () {
            var w = img.width, h = img.height, maxDim = 1600;
            if (w > maxDim || h > maxDim) {
              var ratio = Math.min(maxDim / w, maxDim / h);
              w = Math.round(w * ratio);
              h = Math.round(h * ratio);
            }
            var c = document.createElement('canvas');
            c.width = w; c.height = h;
            c.getContext('2d').drawImage(img, 0, 0, w, h);
            cb(c.toDataURL('image/jpeg', 0.82));
          };
          img.src = typeof fileOrUrl === 'string' ? fileOrUrl : URL.createObjectURL(fileOrUrl);
        },

        startCamera: function () {
          var self = this;
          if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
            return this.toast('Hãy dùng nút "Chụp bài bằng Camera điện thoại" ở trên!', 'warn');
          }
          this.stopCamera();
          navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: this.camFacing } }, audio: false }).then(function (stream) {
            self.camStream = stream;
            var v = document.getElementById('omr-video');
            v.srcObject = stream;
            v.play();
            v.style.display = 'block';
            document.getElementById('omr-cam-ph').style.display = 'none';
            document.getElementById('btn-snap').disabled = false;
          }).catch(function () {
            self.toast('Không mở được Live Camera. Hãy dùng nút "Chụp bài bằng Camera điện thoại"!', 'warn');
          });
        },

        flipCamera: function () {
          this.camFacing = this.camFacing === 'environment' ? 'user' : 'environment';
          if (this.camStream) this.startCamera();
        },

        stopCamera: function () {
          if (this.camStream) {
            this.camStream.getTracks().forEach(function (t) { t.stop(); });
            this.camStream = null;
          }
        },

        captureCamera: function () {
          var v = document.getElementById('omr-video');
          if (!v) return;
          MobileFX.beep(920, 0.08);
          var c = document.createElement('canvas');
          c.width = v.videoWidth || 1280; c.height = v.videoHeight || 960;
          c.getContext('2d').drawImage(v, 0, 0, c.width, c.height);
          var self = this;
          this.compressImage(c.toDataURL('image/jpeg', 0.9), function (url) {
            self.gradeImageWithGemini(url, 'Camera');
          });
        },

        handleBatchImages: function (e) {
          var files = Array.prototype.slice.call(e.target.files || []);
          if (!files.length) return;
          MobileFX.haptic(15);
          this.toast('Đang nén & chấm ' + files.length + ' ảnh bằng Gemini Vision AI...', 'info');
          var self = this;
          files.forEach(function (f) {
            self.compressImage(f, function (url) {
              self.gradeImageWithGemini(url, f.name);
            });
          });
          e.target.value = '';
        },

        gradeImageWithGemini: function (dataUrl, name) {
          var self = this;
          var b64 = dataUrl.split(',')[1];
          fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-3-flash-preview:generateContent?key=', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              contents: [{ role: 'user', parts: [
                { text: 'Trích xuất JSON phiếu TLTN Toán THPT: {sbd(6 số), examCode(4 số), p1(12 ký tự A/B/C/D), p2(4 object {a,b,c,d} giá trị D/S), p3(6 chuỗi số), warnings(mảng chuỗi)}.' },
                { inlineData: { mimeType: 'image/jpeg', data: b64 } }
              ] }],
              generationConfig: { responseMimeType: 'application/json' }
            })
          }).then(function (r) { return r.json(); }).then(function (j) {
            return JSON.parse(j && j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts[0].text || 'null');
          }).catch(function () {
            return null;
          }).then(function (ext) {
            if (!ext) {
              ext = {
                sbd: '020301',
                examCode: Object.keys(self.state.keys)[0] || '0101',
                p1: Array(12).fill(''),
                p2: [{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' },{ a:'',b:'',c:'',d:'' }],
                p3: Array(6).fill(''),
                warnings: ['Chế độ dự phòng (chưa kết nối AI Vision) — Vui lòng hậu kiểm từ ảnh gốc']
              };
            }
            var sheet = {
              id: 'IMG_' + Date.now() + Math.floor(Math.random() * 999),
              timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
              sbd: ext.sbd || '', examCode: ext.examCode || '',
              answers: { p1: ext.p1 || [], p2: ext.p2 || [], p3: ext.p3 || [] },
              rawWarnings: ext.warnings || [], imageData: dataUrl, isSim: false, status: 'ok', auditLog: []
            };
            self.gradeSheet(sheet);
            self.state.results.unshift(sheet);
            self.saveState();
            self.renderNav();
            MobileFX.beep(880, 0.09);
            self.toast('Đã chấm xong ' + name + ': ' + sheet.scores.total.toFixed(2) + ' điểm!', 'success');
          });
        },

        runLabSim: function (count) {
          var codeEl = document.getElementById('lab-code');
          var skillEl = document.getElementById('lab-skill');
          var errEl = document.getElementById('lab-err');
          this.simulateBatch(count, parseFloat(skillEl ? skillEl.value : '0.68'), (errEl ? errEl.value : 'yes') === 'yes', codeEl ? codeEl.value : null);
        },

        simulateBatch: function (count, baseSkill, withErr, forcedCode) {
          var codes = Object.keys(this.state.keys);
          var opts = ['A', 'B', 'C', 'D'];
          var wrongs = ['1,25', '-2', '100', '0,5', '4,2', '-3,5'];
          var subKeys = ['a', 'b', 'c', 'd'];

          for (var n = 0; n < count; n++) {
            var st = this.state.students[n % this.state.students.length];
            var code = forcedCode || codes[Math.floor(Math.random() * codes.length)];
            var k = this.state.keys[code];
            var skill = baseSkill || (0.42 + Math.random() * 0.54);
            var inject = (withErr !== false) && (n === 1 || (count > 1 && Math.random() < 0.2));

            var p1 = [];
            for (var i = 0; i < 12; i++) {
              if (inject && i === 2) p1.push('A/B');
              else p1.push(Math.random() < skill ? k.p1[i] : opts[Math.floor(Math.random() * 4)]);
            }
            var p2 = [];
            for (var j = 0; j < 4; j++) {
              var o = {};
              for (var s = 0; s < 4; s++) {
                var sk = subKeys[s];
                o[sk] = Math.random() < skill ? k.p2[j][sk] : (k.p2[j][sk] === 'D' ? 'S' : 'D');
              }
              p2.push(o);
            }
            var p3 = [];
            for (var m = 0; m < 6; m++) {
              p3.push(Math.random() < skill * 0.85 ? k.p3[m] : wrongs[m]);
            }

            var sheet = {
              id: 'SIM_' + Date.now() + '_' + n,
              timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
              sbd: (inject && Math.random() < 0.5) ? st.sbd.slice(0, 5) + '?' : st.sbd,
              examCode: code,
              answers: { p1: p1, p2: p2, p3: p3 },
              rawWarnings: [], isSim: true, status: 'ok', auditLog: []
            };
            this.gradeSheet(sheet);
            this.state.results.unshift(sheet);
          }
          this.saveState();
          this.renderNav();
          MobileFX.beep(880, 0.08);
          this.toast('Đã tạo và chấm xong ' + count + ' bài thi mẫu!', 'success');
          this.renderTab();
        },

        drawSimCanvas: function (canvas, sheet, overlay) {
          var ctx = canvas.getContext('2d');
          var W = 680, H = 880;
          canvas.width = W; canvas.height = H;
          ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H);
          ctx.fillStyle = '#0f172a';
          ctx.fillRect(18, 18, 20, 20); ctx.fillRect(W - 38, 18, 20, 20);
          ctx.fillRect(18, H - 38, 20, 20); ctx.fillRect(W - 38, H - 38, 20, 20);

          ctx.strokeStyle = '#dc2626'; ctx.lineWidth = 1.5;
          ctx.strokeRect(48, 22, W - 96, 60);
          ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 14px sans-serif'; ctx.textAlign = 'center';
          ctx.fillText('PHIẾU TRẢ LỜI TRẮC NGHIỆM — MÔN TOÁN THPT', W / 2, 46);
          ctx.font = '12px sans-serif';
          ctx.fillText('Thí sinh: ' + sheet.studentName + ' | SBD: ' + sheet.sbd + ' | Mã đề: ' + sheet.examCode, W / 2, 68);

          // Part I
          ctx.textAlign = 'left'; ctx.strokeRect(48, 96, W - 96, 215);
          ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 12px sans-serif';
          ctx.fillText('PHẦN I. TRẮC NGHIỆM NHIỀU LỰA CHỌN', 60, 116);
          var opts = ['A', 'B', 'C', 'D'];
          for (var i = 0; i < 12; i++) {
            var col = Math.floor(i / 6), row = i % 6;
            var bx = 72 + col * 290, by = 144 + row * 28;
            var d = sheet.details.p1[i];
            ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 11px sans-serif';
            ctx.fillText('Câu ' + (i + 1), bx, by + 4);
            for (var oi = 0; oi < 4; oi++) {
              var o = opts[oi];
              var cx = bx + 54 + oi * 36;
              var filled = String(sheet.answers.p1[i] || '').indexOf(o) !== -1;
              ctx.beginPath(); ctx.arc(cx, by, 8, 0, Math.PI * 2);
              if (filled) { ctx.fillStyle = '#1e293b'; ctx.fill(); }
              else { ctx.strokeStyle = '#ef4444'; ctx.lineWidth = 1.2; ctx.stroke(); }
              if (overlay && d) {
                if (d.dbl && filled) { ctx.strokeStyle = '#d97706'; ctx.lineWidth = 2.5; ctx.beginPath(); ctx.arc(cx, by, 11, 0, Math.PI * 2); ctx.stroke(); }
                else if (o === d.ca) { ctx.strokeStyle = '#059669'; ctx.lineWidth = 2.5; ctx.beginPath(); ctx.arc(cx, by, 11, 0, Math.PI * 2); ctx.stroke(); }
                else if (filled && !d.ok) { ctx.strokeStyle = '#dc2626'; ctx.lineWidth = 2.5; ctx.beginPath(); ctx.arc(cx, by, 11, 0, Math.PI * 2); ctx.stroke(); }
              }
            }
          }

          // Part II
          ctx.strokeStyle = '#dc2626'; ctx.lineWidth = 1.5; ctx.strokeRect(48, 326, W - 96, 185);
          ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 12px sans-serif';
          ctx.fillText('PHẦN II. TRẮC NGHIỆM ĐÚNG / SAI', 60, 346);
          var subKeys = ['a', 'b', 'c', 'd'];
          for (var j = 0; j < 4; j++) {
            var bx2 = 64 + j * 145;
            ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 11px sans-serif';
            ctx.fillText('Câu ' + (j + 1) + '    Đ    S', bx2, 372);
            for (var si = 0; si < 4; si++) {
              var s = subKeys[si];
              var by2 = 398 + si * 26;
              ctx.fillStyle = '#b91c1c'; ctx.fillText(s + ')', bx2 + 8, by2 + 4);
              var val = (sheet.answers.p2[j] && sheet.answers.p2[j][s]) || '';
              var ds = sheet.details.p2[j] && sheet.details.p2[j].subs && sheet.details.p2[j].subs[s];
              var chs = ['D', 'S'];
              for (var ci = 0; ci < 2; ci++) {
                var ch = chs[ci];
                var cx2 = bx2 + 50 + ci * 30;
                var fl = val === ch;
                ctx.beginPath(); ctx.arc(cx2, by2, 7.5, 0, Math.PI * 2);
                if (fl) { ctx.fillStyle = '#1e293b'; ctx.fill(); }
                else { ctx.strokeStyle = '#ef4444'; ctx.lineWidth = 1.2; ctx.stroke(); }
                if (overlay && ds) {
                  if (ch === ds.ca) { ctx.strokeStyle = '#059669'; ctx.lineWidth = 2.2; ctx.beginPath(); ctx.arc(cx2, by2, 10, 0, Math.PI * 2); ctx.stroke(); }
                  else if (fl && !ds.ok) { ctx.strokeStyle = '#dc2626'; ctx.lineWidth = 2.2; ctx.beginPath(); ctx.arc(cx2, by2, 10, 0, Math.PI * 2); ctx.stroke(); }
                }
              }
            }
          }

          // Part III
          ctx.strokeStyle = '#dc2626'; ctx.lineWidth = 1.5; ctx.strokeRect(48, 526, W - 96, 160);
          ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 12px sans-serif';
          ctx.fillText('PHẦN III. TRẢ LỜI NGẮN', 60, 546);
          for (var m = 0; m < 6; m++) {
            var bx3 = 64 + m * 95;
            var d3 = sheet.details.p3[m];
            ctx.fillStyle = '#b91c1c'; ctx.font = 'bold 11px sans-serif';
            ctx.fillText('Câu ' + (m + 1), bx3 + 20, 572);
            ctx.strokeStyle = overlay && d3 ? (d3.ok ? '#059669' : '#dc2626') : '#dc2626';
            ctx.lineWidth = overlay ? 2.5 : 1.2;
            ctx.strokeRect(bx3 + 4, 582, 76, 30);
            ctx.fillStyle = '#0f172a'; ctx.font = 'bold 14px monospace';
            ctx.fillText(sheet.answers.p3[m] || '—', bx3 + 14, 602);
            if (overlay && d3 && !d3.ok) {
              ctx.fillStyle = '#059669'; ctx.font = 'bold 11px sans-serif';
              ctx.fillText('ĐA: ' + d3.ca, bx3 + 10, 632);
            }
          }
        },

        /* ==================== 4. INSPECTOR ==================== */
        openInspector: function (id) { this.selectedId = id; this.switchTab('inspector'); },

        renderInspector: function (el) {
          var all = this.state.results;
          var self = this;
          var list = all.filter(function (r) { return self.inspectorFilter === 'all' ? true : r.status === self.inspectorFilter; });
          var a = null;
          for (var i = 0; i < all.length; i++) if (all[i].id === this.selectedId) { a = all[i]; break; }
          if (!a) { a = list[0] || all[0] || null; this.selectedId = a ? a.id : null; }

          var warnCnt = all.filter(function (r) { return r.status === 'warning'; }).length;
          var verCnt = all.filter(function (r) { return r.status === 'verified'; }).length;

          if (!a) {
            el.innerHTML = '<div class="card" style="text-align:center;padding:44px;color:var(--muted);">Chưa có bài thi nào. Hãy nhấn <b>"⚡ 10 bài mẫu"</b> ở góc trên để kiểm thử hậu kiểm.</div>';
            return;
          }

          var pills = list.map(function (r) {
            var cls = r.id === a.id ? 'btn-primary' : 'btn-outline';
            var ic = r.status === 'warning' ? ' ⚠️' : (r.status === 'verified' ? ' ✅' : '');
            return '<button class="btn ' + cls + ' btn-sm" onclick="App.selectedId=\'' + r.id + '\';App.renderTab()">' + r.sbd + ' • ' + r.scores.total.toFixed(2) + 'đ' + ic + '</button>';
          }).join('');

          var codeOpts = Object.keys(this.state.keys).map(function (c) {
            return '<option value="' + c + '" ' + (c === a.examCode ? 'selected' : '') + '>' + c + '</option>';
          }).join('');

          var p1Cards = a.details.p1.map(function (d, idx) {
            var bg = d.dbl || !d.ans ? 'var(--warn-bg)' : (d.ok ? 'var(--success-bg)' : 'var(--danger-bg)');
            var bd = d.dbl || !d.ans ? '#f59e0b' : (d.ok ? '#10b981' : '#ef4444');
            var opts = '<option value="">—</option>' + ['A','B','C','D'].map(function (o) { return '<option value="' + o + '" ' + (d.ans === o ? 'selected' : '') + '>' + o + '</option>'; }).join('');
            return '<div style="padding:6px;border-radius:8px;border:1px solid ' + bd + ';background:' + bg + ';">' +
              '<div style="font-size:11px;font-weight:700;display:flex;justify-content:space-between;"><span>C' + d.q + '</span><span>ĐA:' + d.ca + '</span></div>' +
              '<select class="select" style="padding:3px;font-size:12px;margin-top:3px;min-height:30px;" onchange="App.editAns(\'' + a.id + '\',\'p1\',' + idx + ',null,this.value)">' + (d.dbl ? '<option value="' + d.ans + '" selected>' + d.ans + '</option>' : '') + opts + '</select></div>';
          }).join('');

          var p2Cards = a.details.p2.map(function (d, idx) {
            var btns = ['a','b','c','d'].map(function (s) {
              var x = d.subs[s];
              var bg = !x.ans ? 'var(--warn-bg)' : (x.ok ? 'var(--success-bg)' : 'var(--danger-bg)');
              var cl = !x.ans ? 'var(--warn)' : (x.ok ? 'var(--success)' : 'var(--danger)');
              return '<button class="btn btn-sm" style="flex:1;padding:4px;min-height:32px;background:' + bg + ';color:' + cl + ';" onclick="App.editAns(\'' + a.id + '\',\'p2\',' + idx + ',\'' + s + '\',\'' + (x.ans === 'D' ? 'S' : 'D') + '\')">' + s + ':' + (x.ans || '-') + '</button>';
            }).join('');
            return '<div style="padding:8px;border:1px solid var(--border);border-radius:8px;"><div style="font-size:11.5px;font-weight:700;margin-bottom:5px;">Câu ' + d.q + ' (+' + d.sc + 'đ)</div><div style="display:flex;gap:4px;">' + btns + '</div></div>';
          }).join('');

          var p3Cards = a.details.p3.map(function (d, idx) {
            var bd = !d.ans ? '#f59e0b' : (d.ok ? '#10b981' : '#ef4444');
            return '<div style="padding:6px;border-radius:8px;border:1px solid ' + bd + ';"><div style="font-size:11px;font-weight:700;display:flex;justify-content:space-between;"><span>C' + d.q + '</span><span>ĐA:' + d.ca + '</span></div>' +
              '<input class="input" style="padding:3px;text-align:center;font-weight:700;margin-top:3px;min-height:32px;" value="' + d.ans + '" onchange="App.editAns(\'' + a.id + '\',\'p3\',' + idx + ',null,this.value)"></div>';
          }).join('');

          var logsHtml = a.auditLog.length === 0 ? '<span style="color:var(--muted);">Chưa có chỉnh sửa nào.</span>' : a.auditLog.map(function (l) {
            return '<div style="padding:4px 0;border-bottom:1px solid var(--border);"><b>' + l.f + '</b>: ' + (l.old || 'Trống') + ' → <b style="color:var(--success);">' + l.nw + '</b> <span style="color:var(--muted);">(' + l.t + ')</span></div>';
          }).join('');

          el.innerHTML =
            '<div class="tabs">' +
              '<button class="tab-btn ' + (this.inspectorFilter === 'all' ? 'active' : '') + '" onclick="App.inspectorFilter=\'all\';App.renderTab()">Tất cả (' + all.length + ')</button>' +
              '<button class="tab-btn ' + (this.inspectorFilter === 'warning' ? 'active' : '') + '" onclick="App.inspectorFilter=\'warning\';App.renderTab()">⚠️ Cảnh báo (' + warnCnt + ')</button>' +
              '<button class="tab-btn ' + (this.inspectorFilter === 'verified' ? 'active' : '') + '" onclick="App.inspectorFilter=\'verified\';App.renderTab()">✅ Đã duyệt (' + verCnt + ')</button>' +
            '</div>' +
            '<div style="display:flex;gap:8px;overflow-x:auto;padding-bottom:12px;">' + pills + '</div>' +
            '<div class="inspector-grid">' +
              '<div class="card">' +
                '<div class="card-title">' +
                  '<span>Ảnh Phiếu TLTN Gốc</span>' +
                  '<div style="display:flex;gap:6px;">' +
                    '<button class="btn btn-outline btn-sm" onclick="App.showOverlay=!App.showOverlay;App.renderTab()">' + (this.showOverlay ? '🟢 Tắt Overlay' : '⚪ Bật Overlay') + '</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.zoom=Math.max(0.7,App.zoom-0.2);App.applyZoom()">−</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.zoom=1;App.applyZoom()">100%</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.zoom=Math.min(2,App.zoom+0.2);App.applyZoom()">+</button>' +
                  '</div>' +
                '</div>' +
                '<div class="viewer-box"><div id="zoom-wrap" style="transform:scale(' + this.zoom + ');transform-origin:top center;transition:transform 0.15s;">' +
                  (a.isSim ? '<canvas id="insp-canvas" style="max-width:100%;height:auto;border-radius:8px;"></canvas>' : '<img src="' + (a.imageData || '') + '" style="max-width:100%;border-radius:8px;">') +
                '</div></div>' +
              '</div>' +
              '<div style="display:flex;flex-direction:column;gap:14px;">' +
                '<div class="card">' +
                  '<div style="display:flex;justify-content:space-between;align-items:flex-start;margin-bottom:12px;">' +
                    '<div><div style="font-size:16px;font-weight:800;">' + a.studentName + '</div><div style="font-size:12px;color:var(--muted);">Lớp: ' + a.className + ' • Lúc ' + a.timestamp + '</div></div>' +
                    '<div style="text-align:right;"><div style="font-size:26px;font-weight:800;color:var(--primary);">' + a.scores.total.toFixed(2) + '</div><div style="font-size:11px;color:var(--muted);">P1: ' + a.scores.p1 + ' | P2: ' + a.scores.p2 + ' | P3: ' + a.scores.p3 + '</div></div>' +
                  '</div>' +
                  (a.warnings.length ? '<div style="background:var(--warn-bg);color:var(--warn);padding:10px;border-radius:10px;font-size:12px;margin-bottom:12px;"><b>Cảnh báo:</b> ' + a.warnings.join(' • ') + '</div>' : '') +
                  '<div class="grid grid-3" style="margin-bottom:12px;">' +
                    '<div><label style="font-size:11px;font-weight:700;">Họ và tên</label><input class="input" value="' + a.studentName + '" onchange="App.editMeta(\'' + a.id + '\',\'studentName\',this.value)"></div>' +
                    '<div><label style="font-size:11px;font-weight:700;">Số báo danh</label><input class="input" value="' + a.sbd + '" onchange="App.editMeta(\'' + a.id + '\',\'sbd\',this.value)"></div>' +
                    '<div><label style="font-size:11px;font-weight:700;">Mã đề thi</label><select class="select" onchange="App.editMeta(\'' + a.id + '\',\'examCode\',this.value)">' + codeOpts + '</select></div>' +
                  '</div>' +
                  '<div style="display:flex;gap:8px;flex-wrap:wrap;">' +
                    '<button class="btn btn-success btn-sm" style="flex:1;" onclick="App.verifySheet(\'' + a.id + '\')">✅ Duyệt đạt chuẩn</button>' +
                    '<button class="btn btn-outline btn-sm" onclick="App.printScoreCard(\'' + a.id + '\')">🖨️ In phiếu điểm</button>' +
                    '<button class="btn btn-danger btn-sm" onclick="App.deleteResult(\'' + a.id + '\')">Xóa</button>' +
                  '</div>' +
                '</div>' +
                '<div class="card" style="max-height:360px;overflow-y:auto;">' +
                  '<div style="font-weight:700;font-size:12.5px;margin-bottom:8px;">Phần I (' + a.scores.p1.toFixed(2) + 'đ)</div>' +
                  '<div class="grid grid-4" style="margin-bottom:12px;gap:8px;">' + p1Cards + '</div>' +
                  '<div style="font-weight:700;font-size:12.5px;margin-bottom:8px;">Phần II (' + a.scores.p2.toFixed(2) + 'đ)</div>' +
                  '<div class="grid grid-2" style="margin-bottom:12px;gap:8px;">' + p2Cards + '</div>' +
                  '<div style="font-weight:700;font-size:12.5px;margin-bottom:8px;">Phần III (' + a.scores.p3.toFixed(2) + 'đ)</div>' +
                  '<div class="grid grid-3" style="gap:8px;">' + p3Cards + '</div>' +
                '</div>' +
                '<div class="card"><div style="font-weight:700;font-size:12.5px;margin-bottom:6px;">🕒 Nhật ký Hậu kiểm (Audit Log)</div><div style="max-height:110px;overflow-y:auto;font-size:11.5px;">' + logsHtml + '</div></div>' +
              '</div>' +
            '</div>';

          if (a.isSim) {
            var c = document.getElementById('insp-canvas');
            if (c) this.drawSimCanvas(c, a, this.showOverlay);
          }
        },

        applyZoom: function () {
          var w = document.getElementById('zoom-wrap');
          if (w) w.style.transform = 'scale(' + this.zoom + ')';
        },

        editMeta: function (id, f, val) {
          var s = this.state.results.find(function (r) { return r.id === id; });
          if (!s) return;
          s.auditLog.unshift({ t: new Date().toLocaleTimeString('vi-VN'), f: f === 'sbd' ? 'SBD' : (f === 'examCode' ? 'Mã đề' : 'Họ tên'), old: s[f], nw: val });
          s[f] = val.trim();
          s.rawWarnings = [];
          this.gradeSheet(s); this.saveState(); this.renderNav(); this.renderTab();
        },

        editAns: function (id, part, i, sub, val) {
          var s = this.state.results.find(function (r) { return r.id === id; });
          if (!s) return;
          var old = '';
          if (part === 'p1') { old = s.answers.p1[i]; s.answers.p1[i] = val; }
          else if (part === 'p2') { old = s.answers.p2[i][sub]; s.answers.p2[i][sub] = val; }
          else { old = s.answers.p3[i]; s.answers.p3[i] = val.trim(); }
          s.auditLog.unshift({ t: new Date().toLocaleTimeString('vi-VN'), f: part.toUpperCase() + ' C' + (i + 1) + (sub || ''), old: old, nw: val });
          this.gradeSheet(s); this.saveState(); this.renderNav(); this.renderTab();
        },

        verifySheet: function (id) {
          var s = this.state.results.find(function (r) { return r.id === id; });
          if (!s) return;
          s.status = 'verified';
          s.auditLog.unshift({ t: new Date().toLocaleTimeString('vi-VN'), f: 'Trạng thái', old: 'Chờ duyệt', nw: 'Đã duyệt' });
          this.saveState(); this.renderNav(); this.renderTab();
          this.toast('Đã xác nhận duyệt bài thi!', 'success');
        },

        deleteResult: function (id) {
          this.state.results = this.state.results.filter(function (r) { return r.id !== id; });
          this.selectedId = null; this.saveState(); this.renderNav(); this.renderTab();
        },

        printScoreCard: function (id) {
          var r = this.state.results.find(function (x) { return x.id === id; });
          if (!r) return;
          this.openModal(
            '<div style="font-size:11px;font-weight:700;color:var(--muted);text-transform:uppercase;">' + this.state.schoolName + '</div>' +
            '<h3 style="color:var(--primary);margin:4px 0;">PHIẾU BÁO ĐIỂM CÁ NHÂN</h3>' +
            '<div style="font-size:12px;color:var(--muted);margin-bottom:14px;">' + this.state.examName + ' • GV: <b>' + this.state.teacherName + '</b></div>' +
            '<div style="background:rgba(100,116,139,0.08);padding:12px;border-radius:10px;margin-bottom:12px;font-size:13px;display:grid;grid-template-columns:1fr 1fr;gap:6px;">' +
              '<div>Họ tên: <b>' + r.studentName + '</b></div><div>SBD: <b>' + r.sbd + '</b></div>' +
              '<div>Lớp: <b>' + r.className + '</b></div><div>Mã đề: <b>' + r.examCode + '</b></div>' +
            '</div>' +
            '<div class="grid grid-4" style="text-align:center;margin-bottom:16px;">' +
              '<div class="kpi-card"><div class="kpi-label">Phần I</div><div style="font-size:18px;font-weight:800;">' + r.scores.p1.toFixed(2) + '</div></div>' +
              '<div class="kpi-card"><div class="kpi-label">Phần II</div><div style="font-size:18px;font-weight:800;">' + r.scores.p2.toFixed(2) + '</div></div>' +
              '<div class="kpi-card"><div class="kpi-label">Phần III</div><div style="font-size:18px;font-weight:800;">' + r.scores.p3.toFixed(2) + '</div></div>' +
              '<div class="kpi-card" style="background:var(--primary-light);"><div class="kpi-label">Tổng</div><div style="font-size:20px;font-weight:800;color:var(--primary);">' + r.scores.total.toFixed(2) + '</div></div>' +
            '</div>' +
            '<div style="display:flex;justify-content:flex-end;gap:8px;">' +
              '<button class="btn btn-outline" onclick="App.closeModal()">Đóng</button>' +
              '<button class="btn btn-primary" onclick="window.print()">🖨️ In Phiếu</button>' +
            '</div>'
          );
        },

        /* ==================== 5. ANALYTICS & EXPORT ==================== */
        renderAnalytics: function (el) {
          var res = this.state.results;
          var n = res.length;
          var bins = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
          var s1 = 0, s2 = 0, s3 = 0;
          for (var i = 0; i < n; i++) {
            bins[Math.min(9, Math.floor(res[i].scores.total))]++;
            s1 += res[i].scores.p1; s2 += res[i].scores.p2; s3 += res[i].scores.p3;
          }
          var avgP1 = n ? +(s1 / n).toFixed(2) : 0;
          var avgP2 = n ? +(s2 / n).toFixed(2) : 0;
          var avgP3 = n ? +(s3 / n).toFixed(2) : 0;

          var items = [];
          if (n > 0) {
            for (var q1 = 0; q1 < 12; q1++) {
              var ok1 = res.filter(function (r) { return r.details.p1[q1] && r.details.p1[q1].ok; }).length;
              items.push({ name: 'Phần I - Câu ' + (q1 + 1), pct: Math.round((ok1 / n) * 100) });
            }
            for (var q2 = 0; q2 < 4; q2++) {
              var ok2 = res.filter(function (r) { return r.details.p2[q2] && r.details.p2[q2].cnt === 4; }).length;
              items.push({ name: 'Phần II - Câu ' + (q2 + 1) + ' (đúng cả 4 ý)', pct: Math.round((ok2 / n) * 100) });
            }
            for (var q3 = 0; q3 < 6; q3++) {
              var ok3 = res.filter(function (r) { return r.details.p3[q3] && r.details.p3[q3].ok; }).length;
              items.push({ name: 'Phần III - Câu ' + (q3 + 1), pct: Math.round((ok3 / n) * 100) });
            }
          }

          var rowsHtml = items.map(function (it) {
            var c = it.pct < 40 ? 'var(--danger)' : (it.pct < 70 ? 'var(--warn)' : 'var(--success)');
            var b = it.pct < 40 ? '<span class="badge badge-err">Khó</span>' : (it.pct < 70 ? '<span class="badge badge-warn">Phân hóa tốt</span>' : '<span class="badge badge-ok">Đạt chuẩn</span>');
            return '<tr><td><b>' + it.name + '</b></td><td><div style="display:flex;align-items:center;gap:8px;"><div style="flex:1;height:8px;background:var(--border);border-radius:99px;overflow:hidden;"><div style="width:' + it.pct + '%;height:100%;background:' + c + ';"></div></div><span style="width:40px;font-weight:700;">' + it.pct + '%</span></div></td><td>' + b + '</td></tr>';
          }).join('');

          el.innerHTML =
            '<div class="card" style="margin-bottom:16px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">' +
              '<div><div style="font-weight:800;font-size:15px;">Xuất Bảng điểm & Thống kê (' + n + ' bài thi)</div><div style="font-size:12px;color:var(--muted);">Chuẩn tiếng Việt UTF-8 BOM kèm tiêu đề Trường & Giáo viên.</div></div>' +
              '<div style="display:flex;gap:8px;">' +
                '<button class="btn btn-success btn-sm" onclick="App.exportXLSX()">📊 Xuất Excel (.xlsx / .csv)</button>' +
                '<button class="btn btn-outline btn-sm" onclick="App.exportCSV()">📄 Xuất CSV</button>' +
              '</div>' +
            '</div>' +
            '<div class="grid grid-2" style="margin-bottom:16px;">' +
              '<div class="card"><div class="card-title">Phổ điểm theo khoảng</div>' + this.buildSVGBarChart(['0-1','1-2','2-3','3-4','4-5','5-6','6-7','7-8','8-9','9-10'], bins) + '</div>' +
              '<div class="card"><div class="card-title">Điểm trung bình 3 Phần</div>' + this.buildSVGBarChart(['Phần I (3đ)', 'Phần II (4đ)', 'Phần III (3đ)'], [avgP1, avgP2, avgP3], 4, '#059669') + '</div>' +
            '</div>' +
            '<div class="card"><div class="card-title">Phân tích độ khó 22 câu hỏi (Item Analysis)</div>' +
              (n === 0 ? '<p style="font-size:13px;color:var(--muted);">Chưa có dữ liệu bài thi.</p>' : '<div style="max-height:360px;overflow-y:auto;"><table><thead><tr><th>Câu hỏi</th><th>Tỷ lệ đúng</th><th>Đánh giá</th></tr></thead><tbody>' + rowsHtml + '</tbody></table></div>') +
            '</div>';
        },

        downloadBlob: function (blob, filename) {
          var u = URL.createObjectURL(blob);
          var a = document.createElement('a');
          a.href = u; a.download = filename; a.click();
          setTimeout(function () { URL.revokeObjectURL(u); }, 1000);
        },

        rankScore: function (t) {
          if (t >= 8) return 'Giỏi';
          if (t >= 6.5) return 'Khá';
          if (t >= 5) return 'Trung bình';
          return 'Chưa đạt';
        },

        exportCSV: function () {
          if (!this.state.results.length) return this.toast('Chưa có bài thi để xuất!', 'warn');
          var self = this;
          var rows = [
            ['"' + this.state.schoolName + '"'],
            ['"Giáo viên phụ trách: ' + this.state.teacherName + '"'],
            ['"Kỳ thi: ' + this.state.examName + '"'],
            [],
            ['SBD', 'Họ và tên', 'Lớp', 'Mã đề', 'Phần I', 'Phần II', 'Phần III', 'Tổng điểm', 'Xếp loại']
          ].concat(this.state.results.map(function (r) {
            return ['="' + r.sbd + '"', '"' + r.studentName + '"', r.className, '="' + r.examCode + '"', r.scores.p1, r.scores.p2, r.scores.p3, r.scores.total, '"' + self.rankScore(r.scores.total) + '"'];
          }));
          this.downloadBlob(new Blob(['\uFEFF' + rows.map(function (r) { return r.join(','); }).join('\n')], { type: 'text/csv;charset=utf-8;' }), 'BangDiem_Toan_ThayPhamDuyQuoc.csv');
          this.toast('Đã xuất bảng điểm CSV chuẩn UTF-8 BOM!', 'success');
        },

        exportXLSX: function () {
          if (!this.state.results.length) return this.toast('Chưa có bài thi để xuất!', 'warn');
          if (typeof XLSX === 'undefined') return this.exportCSV();
          var self = this;
          var rows = [
            [this.state.schoolName],
            ['Giáo viên phụ trách: ' + this.state.teacherName],
            ['Kỳ thi: ' + this.state.examName],
            [],
            ['SBD', 'Họ và tên', 'Lớp', 'Mã đề', 'Phần I', 'Phần II', 'Phần III', 'Tổng điểm', 'Xếp loại']
          ].concat(this.state.results.map(function (r) {
            return [r.sbd, r.studentName, r.className, r.examCode, r.scores.p1, r.scores.p2, r.scores.p3, r.scores.total, self.rankScore(r.scores.total)];
          }));
          var wb = XLSX.utils.book_new();
          XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'BangDiem');
          XLSX.writeFile(wb, 'BangDiem_Toan_ThayPhamDuyQuoc.xlsx');
          this.toast('Đã xuất bảng điểm Excel (.xlsx) thành công!', 'success');
        },

        /* ==================== 6. PRINT A4 OMR SHEET ==================== */
        renderPrint: function (el) {
          el.innerHTML =
            '<div class="card" style="margin-bottom:16px;">' +
              '<div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;margin-bottom:12px;">' +
                '<div><div style="font-weight:800;font-size:15px;">Mẫu Phiếu TLTN Chuẩn Bộ GD&ĐT (Khổ A4)</div><div style="font-size:12px;color:var(--muted);">Căn khít 1 trang A4 sắc nét khi in hoặc lưu PDF.</div></div>' +
                '<div style="display:flex;gap:8px;flex-wrap:wrap;">' +
                  '<button class="btn btn-outline btn-sm" onclick="App.printBW=!App.printBW;App.renderTab()">' + (this.printBW ? '⚫ Đen trắng' : '🔴 Đỏ chuẩn Bộ') + '</button>' +
                  '<button class="btn btn-primary btn-sm" onclick="App.printA4()">🖨️ In Phiếu A4</button>' +
                '</div>' +
              '</div>' +
              '<div class="grid grid-3">' +
                '<div><label style="font-size:11.5px;font-weight:700;display:block;margin-bottom:4px;">Tên trường</label><input class="input" value="' + this.state.schoolName + '" onchange="App.state.schoolName=this.value;App.saveState();App.renderTab()"></div>' +
                '<div><label style="font-size:11.5px;font-weight:700;display:block;margin-bottom:4px;">Tên kỳ thi</label><input class="input" value="' + this.state.examName + '" onchange="App.state.examName=this.value;App.saveState();App.renderTab()"></div>' +
                '<div><label style="font-size:11.5px;font-weight:700;display:block;margin-bottom:4px;">Giáo viên phụ trách</label><input class="input" value="' + this.state.teacherName + '" onchange="App.state.teacherName=this.value;App.saveState();App.renderTab()"></div>' +
              '</div>' +
            '</div>' +
            '<div style="overflow-x:auto;padding-bottom:20px;">' + this.buildA4HTML() + '</div>';
        },

        buildA4HTML: function () {
          var digits = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9];
          var sbdRows = digits.map(function (d) {
            return '<div style="display:flex;justify-content:center;gap:3px;margin-bottom:2px;">' + Array(6).fill('<span class="omr-bubble">' + d + '</span>').join('') + '</div>';
          }).join('');
          var codeRows = digits.map(function (d) {
            return '<div style="display:flex;justify-content:center;gap:3px;margin-bottom:2px;">' + Array(4).fill('<span class="omr-bubble">' + d + '</span>').join('') + '</div>';
          }).join('');
          var p1Items = '';
          for (var i = 1; i <= 12; i++) {
            p1Items += '<div style="display:flex;justify-content:space-between;align-items:center;"><b>' + i + '.</b><div style="display:flex;gap:5px;"><span class="omr-bubble">A</span><span class="omr-bubble">B</span><span class="omr-bubble">C</span><span class="omr-bubble">D</span></div></div>';
          }
          var p2Items = '';
          for (var j = 1; j <= 4; j++) {
            var subs = ['a','b','c','d'].map(function (s) {
              return '<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:3px;"><b>' + s + ')</b><div style="display:flex;gap:14px;padding-right:4px;"><span class="omr-bubble">Đ</span><span class="omr-bubble">S</span></div></div>';
            }).join('');
            p2Items += '<div class="a4-box omr-b"><div style="display:flex;justify-content:space-between;font-weight:700;border-bottom:1px solid;padding-bottom:2px;margin-bottom:4px;"><span>Câu ' + j + '</span><span>Đúng &nbsp; Sai</span></div>' + subs + '</div>';
          }
          var p3Chars = ['-', ','].concat(digits);
          var p3Items = '';
          for (var m = 1; m <= 6; m++) {
            var cRows = p3Chars.map(function (ch) {
              return '<div style="display:grid;grid-template-columns:repeat(4,1fr);gap:2px;justify-items:center;margin-bottom:2px;">' + Array(4).fill('<span class="omr-bubble">' + ch + '</span>').join('') + '</div>';
            }).join('');
            p3Items += '<div class="a4-box omr-b" style="padding:4px;"><div style="font-weight:700;margin-bottom:3px;">Câu ' + m + '</div><div style="display:grid;grid-template-columns:repeat(4,1fr);gap:2px;margin-bottom:4px;">' + Array(4).fill('<div style="height:14px;border:1px solid;"></div>').join('') + '</div>' + cRows + '</div>';
          }

          return '<div class="a4-sheet ' + (this.printBW ? 'bw-mode' : '') + '">' +
            '<div class="fiducial" style="top:5mm;left:5mm;"></div><div class="fiducial" style="top:5mm;right:5mm;"></div>' +
            '<div class="fiducial" style="bottom:5mm;left:5mm;"></div><div class="fiducial" style="bottom:5mm;right:5mm;"></div>' +
            '<div style="text-align:center;margin-bottom:8px;">' +
              '<div style="font-size:10.5px;font-weight:800;">' + this.state.schoolName + '</div>' +
              '<div style="font-size:9.5px;font-weight:600;">' + this.state.teacherName + ' — ' + this.state.examName + '</div>' +
              '<div style="font-size:15px;font-weight:800;margin-top:2px;">PHIẾU TRẢ LỜI TRẮC NGHIỆM (MÔN TOÁN)</div>' +
            '</div>' +
            '<div class="a4-grid-top">' +
              '<div class="a4-box omr-b" style="font-size:10px;line-height:1.8;">' +
                '<div>1. Hội đồng thi: ..........................................</div>' +
                '<div>2. Điểm thi: ................................................</div>' +
                '<div>3. Phòng thi: ............... Ngày: ..../..../2026</div>' +
                '<div>4. Họ và tên: .............................................</div>' +
                '<div>5. Ngày sinh: ..../..../........ &nbsp; Nam [ ] Nữ [ ]</div>' +
                '<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-top:8px;text-align:center;font-size:9px;"><div class="a4-box omr-b" style="height:48px;">Chữ ký CBCT 1</div><div class="a4-box omr-b" style="height:48px;">Chữ ký CBCT 2</div></div>' +
              '</div>' +
              '<div class="a4-box omr-b" style="text-align:center;"><div style="font-size:9px;font-weight:700;margin-bottom:4px;">6. SỐ BÁO DANH (6 số)</div><div style="display:flex;justify-content:center;gap:3px;margin-bottom:4px;">' + Array(6).fill('<div style="width:14px;height:14px;border:1px solid;"></div>').join('') + '</div>' + sbdRows + '</div>' +
              '<div class="a4-box omr-b" style="text-align:center;"><div style="font-size:9px;font-weight:700;margin-bottom:4px;">7. MÃ ĐỀ (4 số)</div><div style="display:flex;justify-content:center;gap:3px;margin-bottom:4px;">' + Array(4).fill('<div style="width:14px;height:14px;border:1px solid;"></div>').join('') + '</div>' + codeRows + '</div>' +
            '</div>' +
            '<div class="a4-box omr-b" style="margin-bottom:8px;"><div class="omr-bg" style="font-size:10px;font-weight:700;padding:3px 6px;margin-bottom:6px;">PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn (12 câu)</div><div class="a4-p1-grid" style="font-size:10px;">' + p1Items + '</div></div>' +
            '<div class="a4-box omr-b" style="margin-bottom:8px;"><div class="omr-bg" style="font-size:10px;font-weight:700;padding:3px 6px;margin-bottom:6px;">PHẦN II. Câu trắc nghiệm Đúng / Sai (4 câu — mỗi câu 4 ý a, b, c, d)</div><div class="a4-p2-grid" style="font-size:10px;">' + p2Items + '</div></div>' +
            '<div class="a4-box omr-b"><div class="omr-bg" style="font-size:10px;font-weight:700;padding:3px 6px;margin-bottom:6px;">PHẦN III. Câu trắc nghiệm trả lời ngắn (6 câu — tối đa 4 ký tự)</div><div class="a4-p3-grid" style="font-size:9px;text-align:center;">' + p3Items + '</div></div>' +
          '</div>';
        },

        printA4: function () {
          document.getElementById('print-only-area').innerHTML = this.buildA4HTML();
          window.print();
        }
      };

      window.App = App;
      if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', function () { App.init(); });
      } else {
        App.init();
      }
    })();
  </script>
</body>
</html>
