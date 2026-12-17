<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
  <meta name="theme-color" content="#1e4e79" />
  <title>Sistema de Inventario Corporativo</title>

  <!-- Logo SVG corporativo embebido (Favicon + Apple Touch Icon + Manifest dinámico) -->
  <link id="dynamicFavicon" rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='14' fill='%231e4e79'/%3E%3Cpath d='M32 13L50 23V41L32 51L14 41V23L32 13Z' fill='none' stroke='%23ffffff' stroke-width='3.5' stroke-linejoin='round'/%3E%3Cpath d='M14 23L32 33L50 23M32 33V51' stroke='%23cfe3f5' stroke-width='3' stroke-linejoin='round'/%3E%3Ccircle cx='46' cy='46' r='11' fill='%23166534' stroke='%23ffffff' stroke-width='2.5'/%3E%3Cpath d='M41.5 46.2L44.6 49.3L50.8 43' fill='none' stroke='%23ffffff' stroke-width='2.6' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E" />
  <link id="dynamicAppleIcon" rel="apple-touch-icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='14' fill='%231e4e79'/%3E%3Cpath d='M32 13L50 23V41L32 51L14 41V23L32 13Z' fill='none' stroke='%23ffffff' stroke-width='3.5' stroke-linejoin='round'/%3E%3Cpath d='M14 23L32 33L50 23M32 33V51' stroke='%23cfe3f5' stroke-width='3' stroke-linejoin='round'/%3E%3Ccircle cx='46' cy='46' r='11' fill='%23166534' stroke='%23ffffff' stroke-width='2.5'/%3E%3Cpath d='M41.5 46.2L44.6 49.3L50.8 43' fill='none' stroke='%23ffffff' stroke-width='2.6' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E" />
  <link id="dynamicManifest" rel="manifest" href="" />

  <!-- SheetJS para exportación real a .xlsx (con respaldo automático a CSV UTF-8 si no hay red) -->
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>

  <style>
    /* TEMA MODERNO (POR DEFECTO) */
    :root,
    [data-theme="moderno"] {
      --bg-grad-start: #e9f1f8;
      --bg-grad-end: #f2f6fa;
      --surface: #ffffff;
      --surface-tint: #e3eff9;
      --surface-alt: #f5f9fc;
      --surface-readonly: #dce9f5;
      --surface-code: #d7e8f7;
      --border-soft: #bfd5e8;
      --border-input: #9ec0de;
      --corp-header: #1e4e79;
      --corp-deep: #163c5e;
      --corp-dark: #0f2942;
      --corp-pill: #cfe3f5;
      --text-main: #0f172a;
      --text-label: #000000;
      --text-muted: #475569;
      --text-subdate: #64748b;
      --ok-bg: #ecfdf5;
      --ok-text: #15803d;
      --warn-bg: #fffbeb;
      --warn-text: #b45309;
      --err-bg: #fef2f2;
      --err-text: #b91c1c;
      --radius-card: 16px;
      --radius-ctrl: 11px;
      --shadow-soft: 0 4px 14px rgba(15, 41, 66, 0.08);
    }

    /* TEMA CLARO */
    [data-theme="claro"] {
      --bg-grad-start: #f8fafc;
      --bg-grad-end: #ffffff;
      --surface: #ffffff;
      --surface-tint: #f1f5f9;
      --surface-alt: #f8fafc;
      --surface-readonly: #e2e8f0;
      --surface-code: #e2e8f0;
      --border-soft: #cbd5e1;
      --border-input: #94a3b8;
      --corp-header: #1d4ed8;
      --corp-deep: #1e40af;
      --corp-dark: #172554;
      --corp-pill: #dbeafe;
      --text-main: #0f172a;
      --text-label: #000000;
      --text-muted: #334155;
      --text-subdate: #64748b;
      --ok-bg: #f0fdf4;
      --ok-text: #15803d;
      --warn-bg: #fefce8;
      --warn-text: #a16207;
      --err-bg: #fef2f2;
      --err-text: #b91c1c;
      --shadow-soft: 0 2px 8px rgba(15, 23, 42, 0.06);
    }

    /* TEMA OSCURO */
    [data-theme="oscuro"] {
      --bg-grad-start: #0b1320;
      --bg-grad-end: #111c2e;
      --surface: #152238;
      --surface-tint: #1b2c47;
      --surface-alt: #101b2d;
      --surface-readonly: #233756;
      --surface-code: #1d3252;
      --border-soft: #2b4366;
      --border-input: #3b5985;
      --corp-header: #16385c;
      --corp-deep: #122d4b;
      --corp-dark: #93c5fd;
      --corp-pill: #233c5e;
      --text-main: #e2e8f0;
      --text-label: #f8fafc;
      --text-muted: #94a3b8;
      --text-subdate: #94a3b8;
      --ok-bg: #052e16;
      --ok-text: #86efac;
      --warn-bg: #451a03;
      --warn-text: #fcd34d;
      --err-bg: #450a0a;
      --err-text: #fca5a5;
      --shadow-soft: 0 6px 18px rgba(0, 0, 0, 0.35);
    }

    * {
      box-sizing: border-box;
      -webkit-tap-highlight-color: transparent;
    }

    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
      background: linear-gradient(180deg, var(--bg-grad-start) 0%, var(--bg-grad-end) 100%);
      color: var(--text-main);
      font-size: 14px;
      line-height: 1.4;
      min-height: 100vh;
    }

    /* ENCABEZADO SUPERIOR */
    .topbar {
      background: var(--corp-header);
      color: #ffffff;
      padding: 11px 14px;
      position: sticky;
      top: 0;
      z-index: 40;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      box-shadow: 0 3px 10px rgba(15, 41, 66, 0.2);
    }

    .topbar-left {
      display: flex;
      align-items: center;
      gap: 9px;
      min-width: 0;
    }

    .topbar-logo {
      width: 26px;
      height: 26px;
      border-radius: 7px;
      flex-shrink: 0;
    }

    .topbar-title {
      font-size: 15.5px;
      font-weight: 700;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }

    .topbar-company {
      font-size: 11.5px;
      font-weight: 700;
      color: #ffffff;
      background: rgba(255, 255, 255, 0.16);
      border: 1px solid rgba(255, 255, 255, 0.35);
      padding: 4px 10px;
      border-radius: 999px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      max-width: 170px;
    }

    .btn-back {
      background: rgba(255, 255, 255, 0.18);
      color: #ffffff;
      border: 1px solid rgba(255, 255, 255, 0.45);
      border-radius: 10px;
      padding: 6px 11px;
      font-size: 12.5px;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 4px;
      flex-shrink: 0;
    }

    .btn-back:active {
      transform: scale(0.97);
    }

    /* CONTENEDOR GENERAL */
    .container {
      max-width: 780px;
      margin: 0 auto;
      padding: 13px;
    }

    .view {
      display: none;
    }

    .view.active {
      display: block;
    }

    /* MENÚ PRINCIPAL */
    .menu-grid {
      display: grid;
      grid-template-columns: repeat(2, 1fr);
      gap: 11px;
    }

    @media (min-width: 600px) {
      .menu-grid {
        grid-template-columns: repeat(3, 1fr);
      }
    }

    .menu-tile {
      background: var(--surface-tint);
      border: 1.5px solid var(--border-soft);
      border-radius: var(--radius-card);
      padding: 14px 12px;
      text-align: center;
      cursor: pointer;
      box-shadow: var(--shadow-soft);
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      gap: 6px;
      min-height: 112px;
      transition: transform 0.12s ease, border-color 0.15s ease;
    }

    .menu-tile:hover {
      border-color: var(--corp-header);
    }

    .menu-tile:active {
      transform: scale(0.98);
    }

    .menu-tile-icon {
      width: 38px;
      height: 38px;
      border-radius: 12px;
      background: var(--corp-pill);
      color: var(--corp-dark);
      display: inline-flex;
      align-items: center;
      justify-content: center;
      font-size: 20px;
      font-weight: 700;
    }

    .menu-tile-title {
      font-size: 13.5px;
      font-weight: 700;
      color: var(--text-label);
    }

    .menu-tile-sub {
      font-size: 11.5px;
      color: var(--text-muted);
      line-height: 1.25;
    }

    /* CUADROS / TARJETAS */
    .card {
      background: var(--surface);
      border: 1px solid var(--border-soft);
      border-radius: var(--radius-card);
      padding: 12px 13px;
      margin-bottom: 11px;
      box-shadow: var(--shadow-soft);
    }

    .card-tint {
      background: var(--surface-tint);
      border: 1px solid var(--border-soft);
      border-radius: var(--radius-card);
      padding: 12px 13px;
      margin-bottom: 11px;
      box-shadow: var(--shadow-soft);
    }

    .auto-date-top {
      font-size: 12px;
      color: var(--text-subdate);
      font-weight: 700;
      text-align: left;
      padding: 0 4px 6px 4px;
    }

    .section-title {
      font-size: 14.5px;
      font-weight: 700;
      color: var(--corp-dark);
      margin: 0 0 9px 0;
      padding-bottom: 6px;
      border-bottom: 1px solid var(--border-soft);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }

    /* HISTORIALES DESPLEGABLES AL HACER CLICK */
    .history-toggle-btn {
      width: 100%;
      background: var(--surface-alt);
      border: 1px solid var(--border-soft);
      border-radius: 11px;
      padding: 9px 11px;
      margin-top: 12px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      cursor: pointer;
      font-family: inherit;
      font-size: 13.5px;
      font-weight: 700;
      color: var(--corp-dark);
    }

    .history-toggle-btn:active {
      transform: scale(0.99);
    }

    .history-collapse-body {
      display: none;
      margin-top: 8px;
      padding: 10px;
      border: 1px solid var(--border-soft);
      border-radius: 12px;
      background: var(--surface-alt);
    }

    .history-collapse-body.open {
      display: block;
    }

    .form-group {
      margin-bottom: 9px;
      min-width: 0;
    }

    .form-group:last-child {
      margin-bottom: 0;
    }

    label, .field-label {
      display: block;
      font-weight: 700 !important;
      color: var(--text-label) !important;
      margin-bottom: 4px;
      font-size: 12.5px;
    }

    input[type="text"],
    input[type="number"],
    input[type="url"],
    input[type="password"],
    input[type="file"],
    select,
    textarea {
      width: 100%;
      min-width: 0;
      padding: 8px 10px;
      border: 1px solid var(--border-input);
      border-radius: var(--radius-ctrl);
      font-size: 13.5px;
      color: var(--text-main);
      background: var(--surface);
      font-family: inherit;
    }

    input::placeholder,
    textarea::placeholder {
      color: var(--text-muted);
      opacity: 0.78;
      font-size: 12.5px;
    }

    input:focus, select:focus, textarea:focus {
      outline: none;
      border-color: var(--corp-header);
      box-shadow: 0 0 0 3px rgba(30, 78, 121, 0.2);
    }

    input[readonly], input:disabled {
      background: var(--surface-readonly);
      color: var(--text-main);
      font-weight: 600;
    }

    .row-2 {
      display: grid;
      grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
      gap: 8px;
    }

    .row-3 {
      display: grid;
      grid-template-columns: minmax(0, 1fr) minmax(0, 1.35fr) minmax(0, 1fr);
      gap: 7px;
    }

    .check-inline {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      cursor: pointer;
      user-select: none;
      font-size: 13px;
      font-weight: 700;
      color: var(--text-label);
      margin-top: 6px;
    }

    .check-inline input[type="checkbox"] {
      width: 17px;
      height: 17px;
      accent-color: var(--corp-header);
      cursor: pointer;
      margin: 0;
    }

    /* BARRA DE PESTAÑAS TIPO NAVEGADOR */
    .browser-tabs {
      display: flex;
      align-items: flex-end;
      gap: 4px;
      padding: 8px 8px 0 8px;
      background: var(--surface-alt);
      border-bottom: 1.5px solid var(--border-soft);
      border-radius: var(--radius-card) var(--radius-card) 0 0;
      margin: -12px -13px 11px -13px;
      overflow-x: auto;
    }

    .browser-tab {
      background: var(--surface-tint);
      color: var(--text-muted);
      border: 1px solid var(--border-soft);
      border-bottom: none;
      border-radius: 10px 10px 0 0;
      padding: 8px 11px;
      font-size: 12.5px;
      font-weight: 700;
      cursor: pointer;
      white-space: nowrap;
      flex: 1 1 auto;
      text-align: center;
      transition: background 0.14s ease, color 0.14s ease;
    }

    .browser-tab.active {
      background: var(--surface);
      color: var(--corp-dark);
      border-color: var(--border-input);
      border-bottom: 2px solid var(--surface);
      margin-bottom: -1.5px;
    }

    .tab-panel {
      display: none;
    }

    .tab-panel.active {
      display: block;
    }

    /* BOTONES EMPRESARIALES */
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 5px;
      padding: 8px 12px;
      border-radius: var(--radius-ctrl);
      border: 1px solid transparent;
      font-size: 12.5px;
      font-weight: 700;
      cursor: pointer;
      font-family: inherit;
    }

    .btn:active {
      transform: scale(0.98);
    }

    .btn-primary {
      background: var(--corp-header);
      color: #ffffff;
    }

    .btn-primary:hover {
      background: var(--corp-deep);
    }

    .btn-soft {
      background: var(--corp-pill);
      color: var(--corp-dark);
      border-color: var(--border-input);
    }

    .btn-success {
      background: #166534;
      color: #ffffff;
    }

    .btn-danger-soft {
      background: var(--err-bg);
      color: var(--err-text);
      border-color: var(--border-soft);
    }

    .btn-sm {
      padding: 6px 9px;
      font-size: 12px;
      border-radius: 9px;
    }

    .btn-xs {
      padding: 4px 8px;
      font-size: 11.5px;
      border-radius: 7px;
    }

    .btn-icon-only {
      width: 32px;
      height: 32px;
      padding: 0;
      border-radius: 9px;
      font-size: 14px;
      flex-shrink: 0;
    }

    .btn-help-q {
      width: 24px;
      height: 24px;
      padding: 0;
      border-radius: 999px;
      background: var(--corp-pill);
      color: var(--corp-dark);
      border: 1px solid var(--border-input);
      font-size: 12px;
      font-weight: 800;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      flex-shrink: 0;
    }

    /* CAJA DE CÓDIGO ÚNICO */
    .code-box {
      background: var(--surface-code);
      border: 1.5px dashed var(--corp-header);
      border-radius: var(--radius-ctrl);
      padding: 8px 11px;
      font-family: monospace;
      font-size: 14.5px;
      font-weight: 700;
      color: var(--corp-dark);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }

    .code-box.pending {
      background: var(--surface-alt);
      border-color: var(--border-input);
      color: var(--text-muted);
      font-family: inherit;
      font-size: 12.5px;
      font-weight: 600;
    }

    /* LISTA VERTICAL COMPACTA */
    .compact-list {
      display: flex;
      flex-direction: column;
      gap: 5px;
      margin-top: 8px;
    }

    .compact-item {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 8px 10px;
      background: var(--surface);
      border: 1px solid var(--border-soft);
      border-radius: 10px;
      font-size: 12.5px;
    }

    .badge-kind {
      display: inline-block;
      padding: 2px 7px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 700;
      margin-left: 4px;
    }

    .badge-retorno {
      background: var(--warn-bg);
      color: var(--warn-text);
      border: 1px solid var(--border-soft);
    }

    .badge-consumible {
      background: var(--corp-pill);
      color: var(--corp-dark);
      border: 1px solid var(--border-soft);
    }

    .role-badge {
      display: inline-block;
      padding: 3px 9px;
      border-radius: 999px;
      font-size: 11.5px;
      font-weight: 700;
      background: var(--corp-pill);
      color: var(--corp-dark);
      border: 1px solid var(--border-input);
    }

    .prefix-tag {
      display: inline-block;
      background: var(--corp-pill);
      color: var(--corp-dark);
      font-family: monospace;
      font-weight: 700;
      font-size: 11px;
      padding: 1px 6px;
      border-radius: 6px;
      margin-right: 6px;
    }

    /* CÁMARA Y PLAN B */
    .camera-box {
      border: 1px solid var(--border-soft);
      border-radius: 12px;
      padding: 9px;
      background: var(--surface-alt);
    }

    .camera-video, .photo-preview {
      width: 100%;
      max-height: 210px;
      object-fit: cover;
      border-radius: 10px;
      background: #0f172a;
      display: none;
      margin-top: 7px;
    }

    .camera-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-top: 6px;
    }

    /* MENSAJES DE ESTADO */
    .msg-box {
      margin-top: 7px;
      padding: 7px 10px;
      border-radius: 10px;
      font-size: 12px;
      display: none;
    }

    .msg-box.info { display: block; background: var(--surface-tint); color: var(--corp-dark); border: 1px solid var(--border-soft); }
    .msg-box.ok { display: block; background: var(--ok-bg); color: var(--ok-text); border: 1px solid var(--border-soft); }
    .msg-box.warn { display: block; background: var(--warn-bg); color: var(--warn-text); border: 1px solid var(--border-soft); }
    .msg-box.err { display: block; background: var(--err-bg); color: var(--err-text); border: 1px solid var(--border-soft); }

    /* CHECKLIST COMPACTO */
    .chk-row {
      border: 1px solid var(--border-soft);
      border-radius: 12px;
      background: var(--surface);
      margin-bottom: 6px;
      overflow: hidden;
    }

    .chk-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 8px 10px;
      gap: 8px;
      cursor: pointer;
    }

    .chk-head-left {
      display: flex;
      align-items: center;
      gap: 8px;
      min-width: 0;
      flex: 1;
    }

    .chk-check {
      width: 18px;
      height: 18px;
      accent-color: #166534;
      cursor: pointer;
      flex-shrink: 0;
    }

    .chk-title {
      font-size: 13px;
      font-weight: 700;
      color: var(--text-label);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }

    .chk-meta {
      font-size: 11.5px;
      color: var(--corp-dark);
      font-weight: 600;
    }

    .chk-detail {
      display: none;
      padding: 8px 11px;
      background: var(--surface-alt);
      border-top: 1px solid var(--border-soft);
      font-size: 12px;
    }

    .chk-row.open .chk-detail {
      display: block;
    }

    /* CONSULTA Y TABLA */
    .action-bar {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 6px;
      margin-bottom: 9px;
    }

    .collapsible-panel {
      display: none;
      border: 1px solid var(--border-soft);
      background: var(--surface-alt);
      border-radius: 12px;
      padding: 10px;
      margin-bottom: 9px;
    }

    .collapsible-panel.open {
      display: block;
    }

    .table-wrap {
      overflow-x: auto;
      border: 1px solid var(--border-soft);
      border-radius: 12px;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 12px;
      background: var(--surface);
    }

    th, td {
      padding: 7px 8px;
      border-bottom: 1px solid var(--border-soft);
      text-align: left;
      white-space: nowrap;
    }

    th {
      background: var(--surface-readonly);
      color: var(--text-label);
      font-weight: 700;
    }

    .lock-row {
      display: flex;
      gap: 6px;
      align-items: center;
    }

    .lock-row input {
      flex: 1;
    }

    .action-with-q {
      display: inline-flex;
      align-items: center;
      gap: 4px;
    }

    /* MODALES */
    .modal-bg {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.58);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 16px;
      z-index: 100;
    }

    .modal-bg.active {
      display: flex;
    }

    .modal-box {
      background: var(--surface);
      color: var(--text-main);
      border: 1px solid var(--border-soft);
      border-radius: 16px;
      max-width: 420px;
      width: 100%;
      padding: 15px;
      box-shadow: 0 14px 30px rgba(15, 23, 42, 0.28);
    }

    .modal-title {
      font-size: 15px;
      font-weight: 700;
      color: var(--text-label);
      margin: 0 0 7px 0;
    }

    .modal-btns {
      display: flex;
      flex-wrap: wrap;
      justify-content: flex-end;
      gap: 7px;
      margin-top: 13px;
    }

    .viewer-img {
      width: 100%;
      max-height: 62vh;
      object-fit: contain;
      border-radius: 11px;
      background: #0f172a;
      margin-top: 8px;
      display: block;
    }
  </style>
</head>
<body data-theme="moderno">

  <!-- ENCABEZADO SUPERIOR -->
  <header class="topbar">
    <div class="topbar-left">
      <button type="button" id="btnBack" class="btn-back" style="display:none;" onclick="goMenu()">← Atrás</button>
      <svg class="topbar-logo" viewBox="0 0 64 64" aria-hidden="true">
        <rect width="64" height="64" rx="14" fill="rgba(255,255,255,0.16)" />
        <path d="M32 13L50 23V41L32 51L14 41V23L32 13Z" fill="none" stroke="#ffffff" stroke-width="3.5" stroke-linejoin="round" />
        <path d="M14 23L32 33L50 23M32 33V51" stroke="#cfe3f5" stroke-width="3" stroke-linejoin="round" />
      </svg>
      <span class="topbar-title" id="topbarTitle">Menú Principal</span>
    </div>
    <span class="topbar-company" id="topbarCompany">Sin empresa</span>
  </header>

  <main class="container">

    <!-- ==================== MENÚ PRINCIPAL ==================== -->
    <section id="view-menu" class="view active">
      <div id="menuMsg" class="msg-box" style="margin-bottom:10px;"></div>

      <div class="menu-grid">
        <button type="button" class="menu-tile" onclick="openView('registro', 'Registro')">
          <span class="menu-tile-icon">📝</span>
          <span class="menu-tile-title">1. Registro</span>
          <span class="menu-tile-sub">Alta con código único y foto</span>
        </button>

        <button type="button" class="menu-tile" onclick="openView('catalogos', 'Categorías y Ubicaciones')">
          <span class="menu-tile-icon">🏷️</span>
          <span class="menu-tile-title">2. Categorías y Ubicaciones</span>
          <span class="menu-tile-sub">Listas base de prefijos</span>
        </button>

        <button type="button" class="menu-tile" onclick="openView('checklist', 'Checklist')">
          <span class="menu-tile-icon">☑️</span>
          <span class="menu-tile-title">3. Checklist</span>
          <span class="menu-tile-sub">Revisión y carga de meses</span>
        </button>

        <button type="button" class="menu-tile" onclick="openView('consulta', 'Consulta')">
          <span class="menu-tile-icon">🔍</span>
          <span class="menu-tile-title">4. Consulta</span>
          <span class="menu-tile-sub">Búsqueda, ver foto y exportar</span>
        </button>

        <button type="button" class="menu-tile" onclick="openView('edicion', 'Edición')">
          <span class="menu-tile-icon">✏️</span>
          <span class="menu-tile-title">5. Edición</span>
          <span class="menu-tile-sub">Supervisor y Administrador</span>
        </button>

        <button type="button" class="menu-tile" onclick="openView('config', 'Configuración')">
          <span class="menu-tile-icon">⚙️</span>
          <span class="menu-tile-title">6. Configuración</span>
          <span class="menu-tile-sub">Acceso, script, temas y respaldo</span>
        </button>

        <button type="button" class="menu-tile" onclick="openView('retiros', 'Retiro y Devolución')">
          <span class="menu-tile-icon">🔄</span>
          <span class="menu-tile-title">7. Retiro y Devolución</span>
          <span class="menu-tile-sub">Retiros, devoluciones y prestados</span>
        </button>

        <button type="button" class="menu-tile" onclick="openExtinguishersAppLink()">
          <span class="menu-tile-icon">🧯</span>
          <span class="menu-tile-title">Registro de extintores</span>
          <span class="menu-tile-sub">Enlace de aplicación</span>
        </button>

        <!-- NUEVO CUADRO: VISOR / IMPORTADOR (.JSON / .CSV) -->
        <button type="button" class="menu-tile" onclick="openView('visor-importador', 'Visor / Importador')">
          <span class="menu-tile-icon">📄</span>
          <span class="menu-tile-title">8. Visor / Importador</span>
          <span class="menu-tile-sub">Ver y cargar .JSON / .CSV</span>
        </button>
      </div>
    </section>

    <!-- ==================== 1. SUBMÓDULO REGISTRO ==================== -->
    <section id="view-registro" class="view">
      <div class="card-tint">
        <h2 class="section-title">Registro de Ítem. Datos de ubicación</h2>

        <div class="row-2">
          <div class="form-group">
            <label>Periodo Mensual</label>
            <div class="row-2" id="regMonthPicker"></div>
          </div>
          <div class="form-group">
            <label for="regOfficer">Funcionario que registra</label>
            <input type="text" id="regOfficer" placeholder="Ej. Nombre y apellido del responsable" />
          </div>
        </div>

        <div class="row-2">
          <div class="form-group">
            <label for="regCategory">Categoría</label>
            <select id="regCategory" onchange="updateCodePreview()">
              <option value="">Seleccionar</option>
            </select>
          </div>
          <div class="form-group">
            <label for="regLocation">Ubicación</label>
            <select id="regLocation" onchange="updateCodePreview()">
              <option value="">Seleccionar</option>
            </select>
          </div>
        </div>
      </div>

      <div class="auto-date-top" id="regAutoDateLabel">Fecha de registro: --/--/----</div>

      <div class="card">
        <h2 class="section-title">Datos del ítem</h2>

        <div class="form-group">
          <label for="regName">Nombre / Descripción del Ítem</label>
          <input type="text" id="regName" placeholder="Ej. Extintor PQS 20 lb o multímetro" oninput="updatePhotoNameTag()" />
        </div>

        <div class="row-2">
          <div class="form-group">
            <label for="regQty">Cantidad</label>
            <input type="number" id="regQty" min="1" value="1" />
          </div>
          <div class="form-group">
            <label for="regCondition">Estado / Condición</label>
            <select id="regCondition">
              <option value="Operativo">Operativo</option>
              <option value="Excelente">Excelente</option>
              <option value="Regular">Regular</option>
              <option value="Mal Estado">Mal Estado</option>
              <option value="Dañado">Dañado</option>
              <option value="Mantenimiento">Mantenimiento</option>
            </select>
          </div>
        </div>

        <div class="form-group">
          <label for="regObs">Observaciones</label>
          <textarea id="regObs" rows="2" placeholder="Ej. Serial, estado del precinto o detalle del equipo..."></textarea>
        </div>

        <!-- 1. APARTADO DE FOTOGRAFÍA / CÁMARA (ARRIBA) -->
        <div class="form-group">
          <label>Fotografía del Ítem</label>
          <div class="camera-box">
            <div style="font-size:11.5px; color:var(--text-muted);">
              Archivo: <strong id="photoNameTag">--</strong>
            </div>
            <div class="camera-actions">
              <div class="action-with-q">
                <button type="button" class="btn btn-primary btn-sm" onclick="startLiveCamera('reg')">📷 Cámara en Vivo</button>
                <button type="button" class="btn-help-q" onclick="showActionHelp('cameraMsg', 'Abre la cámara en vivo dentro de la pantalla; si no está disponible o el permiso es denegado, usa Captura Directa (Plan B).')">?</button>
              </div>
              <button type="button" class="btn btn-success btn-sm" id="btnCaptureFrame" style="display:none;" onclick="captureLiveFrame('reg')">📸 Capturar</button>
              <button type="button" class="btn btn-soft btn-sm" id="btnStopCamera" style="display:none;" onclick="stopLiveCamera()">✖ Cerrar</button>
              <div class="action-with-q">
                <button type="button" class="btn btn-soft btn-sm" onclick="triggerFallbackCamera('reg')">📲 Captura Directa (Plan B)</button>
                <button type="button" class="btn-help-q" onclick="showActionHelp('cameraMsg', 'Abre la cámara nativa del dispositivo o el selector de archivos como alternativa inmediata.')">?</button>
              </div>
              <input type="file" id="fallbackCameraInput" accept="image/*" capture="environment" style="display:none;" onchange="handleFallbackPhoto(event, 'reg')" />
            </div>

            <div id="cameraMsg" class="msg-box"></div>
            <video id="liveVideo" class="camera-video" autoplay playsinline muted></video>
            <canvas id="captureCanvas" style="display:none;"></canvas>
            <img id="photoPreview" class="photo-preview" alt="" />

            <div id="clearPhotoWrap" style="display:none; margin-top:6px;">
              <button type="button" class="btn btn-danger-soft btn-sm" onclick="clearCapturedPhoto('reg')">🗑 Quitar foto</button>
            </div>
          </div>
        </div>

        <!-- 2. BOTÓN GUARDAR ÍTEM (JUSTO ENCIMA DEL CÓDIGO ÚNICO) -->
        <div class="form-group">
          <div class="action-bar" style="margin-bottom:0;">
            <button type="button" class="btn btn-primary" style="flex:1;" onclick="saveNewItem()">💾 Guardar Ítem</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('regMsg', 'Guarda el ítem con su código único permanente de 6 dígitos, fecha automática, datos y fotografía asociada.')">?</button>
          </div>
          <div id="regMsg" class="msg-box"></div>
        </div>

        <!-- 3. CÓDIGO ÚNICO GENERADO (EN LA PARTE DE ABAJO) -->
        <div class="form-group">
          <label>Código Único</label>
          <div id="regCodeBox" class="code-box pending">
            <span>--</span>
          </div>
        </div>
      </div>
    </section>

    <!-- ==================== 2. SUBMÓDULO CATEGORÍAS Y UBICACIONES ==================== -->
    <section id="view-catalogos" class="view">
      <div class="card">
        <h2 class="section-title">Categorías</h2>
        <div class="form-group">
          <label for="newCatInput">Nueva Categoría</label>
          <div class="lock-row">
            <input type="text" id="newCatInput" placeholder="Ej. Herramientas, Equipos, Insumos" />
            <button type="button" class="btn btn-primary btn-sm" onclick="addCategory()">+ Agregar</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('catMsg', 'Agrega la categoría al catálogo y asigna sus dos primeras letras como prefijo de código.')">?</button>
          </div>
        </div>
        <div id="catMsg" class="msg-box"></div>
        <div id="categoryList" class="compact-list"></div>
      </div>

      <div class="card">
        <h2 class="section-title">Ubicaciones</h2>
        <div class="form-group">
          <label for="newLocInput">Nueva Ubicación</label>
          <div class="lock-row">
            <input type="text" id="newLocInput" placeholder="Ej. Taller Principal, Almacén Norte" />
            <button type="button" class="btn btn-primary btn-sm" onclick="addLocation()">+ Agregar</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('locMsg', 'Agrega la ubicación al catálogo y asigna sus dos primeras letras como prefijo de código.')">?</button>
          </div>
        </div>
        <div id="locMsg" class="msg-box"></div>
        <div id="locationList" class="compact-list"></div>
      </div>
    </section>

    <!-- ==================== 3. SUBMÓDULO CHECKLIST ==================== -->
    <section id="view-checklist" class="view">
      <div class="card">
        <h2 class="section-title">Checklist Mensual</h2>

        <div class="action-bar">
          <div class="action-with-q">
            <button type="button" class="btn btn-soft btn-sm" onclick="toggleChecklistFiltersPanel()">▾ Filtros</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('chkMsg', 'Despliega u oculta los filtros de Mes, Año, Categoría y Ubicación.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-soft btn-sm" onclick="requestLoadPreviousMonth()">📥 Cargar mes anterior</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('chkMsg', 'Copia los ítems del mes anterior al periodo seleccionado conservando su código único permanente y sin marcar.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-primary btn-sm" onclick="openCurrentOrFutureLoadModal()">📤 Cargar mes actual o adelante</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('chkMsg', 'Carga ítems hacia el mes actual o un mes futuro elegido (nunca hacia meses anteriores), manteniendo su código único permanente.')">?</button>
          </div>

          <span id="chkCounter" style="font-size:12px; font-weight:700; color:var(--text-label);">0 / 0 verificados</span>
        </div>

        <div id="chkCollapsibleFilters" class="collapsible-panel">
          <div class="form-group">
            <label>Mes y Año</label>
            <div class="row-2" id="chkMonthPicker"></div>
          </div>

          <div class="row-2">
            <div class="form-group">
              <label for="chkCategory">Categoría</label>
              <select id="chkCategory" onchange="renderChecklist()">
                <option value="">Seleccionar</option>
              </select>
            </div>
            <div class="form-group">
              <label for="chkLocation">Ubicación</label>
              <select id="chkLocation" onchange="renderChecklist()">
                <option value="">Seleccionar</option>
              </select>
            </div>
          </div>
        </div>

        <div id="chkMsg" class="msg-box"></div>
        <div id="checklistContainer"></div>
      </div>
    </section>

    <!-- ==================== 4. SUBMÓDULO CONSULTA ==================== -->
    <section id="view-consulta" class="view">
      <div class="card">
        <h2 class="section-title">Consulta y Exportación</h2>

        <div class="form-group">
          <label for="qrySearch">Buscar por Código Único o Nombre</label>
          <input type="text" id="qrySearch" placeholder="Ej. HEAL000001 o multímetro..." oninput="renderConsultaTable()" />
        </div>

        <div class="action-bar">
          <div class="action-with-q">
            <button type="button" class="btn btn-soft btn-sm" onclick="toggleConsultaFilters()">▾ Filtros</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('qryMsg', 'Despliega u oculta los filtros de Mes, Año, Categoría y Ubicación.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-success btn-sm" onclick="exportExcelGeneral()">📊 Descargar General</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('qryMsg', 'Descarga todo el inventario registrado en Excel (.xlsx) o CSV.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-primary btn-sm" onclick="exportExcelFiltered()">🎯 Descargar Filtro</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('qryMsg', 'Descarga únicamente los registros que coinciden con el mes/año seleccionado, búsqueda o filtros activos.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-soft btn-icon-only" aria-label="Copiar texto" onclick="copyAllInventoryText()">📋</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('qryMsg', 'Copia al portapapeles el texto con los registros del inventario.')">?</button>
          </div>

          <span id="qryCount" style="font-size:12px; font-weight:700; color:var(--text-label);">0 registros</span>
        </div>

        <div id="qryCollapsibleFilters" class="collapsible-panel">
          <div class="form-group">
            <label>Mes y Año</label>
            <div class="row-2" id="qryMonthPicker"></div>
          </div>

          <div class="row-2">
            <div class="form-group">
              <label for="qryCategory">Categoría</label>
              <select id="qryCategory" onchange="renderConsultaTable()">
                <option value="">Seleccionar</option>
              </select>
            </div>
            <div class="form-group">
              <label for="qryLocation">Ubicación</label>
              <select id="qryLocation" onchange="renderConsultaTable()">
                <option value="">Seleccionar</option>
              </select>
            </div>
          </div>
        </div>

        <div id="qryMsg" class="msg-box"></div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Código</th>
                <th>Imagen</th>
                <th>Periodo</th>
                <th>Funcionario</th>
                <th>Categoría</th>
                <th>Ubicación</th>
                <th>Nombre</th>
                <th>Cant.</th>
                <th>Estado</th>
                <th>Fecha</th>
                <th>OK</th>
              </tr>
            </thead>
            <tbody id="qryTableBody"></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- ==================== 5. SUBMÓDULO EDICIÓN ==================== -->
    <section id="view-edicion" class="view">
      <div class="card">
        <h2 class="section-title">
          <span>Edición y Eliminación</span>
          <span class="role-badge" id="editRoleBadge">Fase: Principal</span>
        </h2>

        <div id="editRoleWarning" class="msg-box warn">
          🔒 Acceso restringido: ingresa el código de Supervisor o Administrador en Configuración para editar o eliminar ítems.
        </div>

        <div id="editProtectedBody" style="display:none; margin-top:8px;">
          <div class="form-group">
            <label>Periodo (Mes actual y meses futuros editables)</label>
            <div class="row-2" id="editMonthPicker"></div>
          </div>

          <div class="form-group">
            <label for="editSearch">Buscar Código o Nombre</label>
            <div class="lock-row">
              <input type="text" id="editSearch" placeholder="Escribe código o nombre para buscar..." oninput="renderEditList()" />
              <button type="button" class="btn btn-primary btn-sm" onclick="renderEditList()">🔍 Buscar</button>
            </div>
          </div>

          <div id="editLockMsg" class="msg-box warn">
            🔒 Este periodo corresponde a un mes anterior. Solo se permite editar o eliminar ítems del mes actual o meses futuros.
          </div>

          <div id="editListContainer" class="compact-list"></div>
        </div>
      </div>

      <div class="card-tint" id="editFormCard" style="display:none;">
        <h3 class="section-title">Editando: <span id="editCodeTitle"></span></h3>
        <input type="hidden" id="editItemId" />

        <div class="row-2">
          <div class="form-group">
            <label for="editOfficer">Funcionario que registra</label>
            <input type="text" id="editOfficer" placeholder="Ej. Nombre y apellido" />
          </div>
          <div class="form-group">
            <label for="editQty">Cantidad</label>
            <input type="number" id="editQty" min="1" />
          </div>
        </div>

        <div class="form-group">
          <label for="editName">Nombre / Descripción</label>
          <input type="text" id="editName" placeholder="Ej. Nombre o descripción del ítem" />
        </div>

        <div class="row-2">
          <div class="form-group">
            <label for="editCondition">Estado / Condición</label>
            <select id="editCondition">
              <option value="Operativo">Operativo</option>
              <option value="Excelente">Excelente</option>
              <option value="Regular">Regular</option>
              <option value="Mal Estado">Mal Estado</option>
              <option value="Dañado">Dañado</option>
              <option value="Mantenimiento">Mantenimiento</option>
            </select>
          </div>
          <div class="form-group">
            <label>Fecha de Registro</label>
            <div class="row-3" id="editDatePicker"></div>
          </div>
        </div>

        <div class="form-group">
          <label for="editObs">Observaciones</label>
          <textarea id="editObs" rows="2" placeholder="Ej. Detalle adicional o novedad..."></textarea>
        </div>

        <div class="form-group">
          <label>Fotografía del Ítem (Sobrescribir o reemplazar)</label>
          <div class="camera-box">
            <div style="font-size:11.5px; color:var(--text-muted);">
              Archivo: <strong id="editPhotoNameTag">--</strong>
            </div>
            <div class="camera-actions">
              <button type="button" class="btn btn-primary btn-sm" onclick="startLiveCamera('edit')">📷 Nueva Foto (Cámara)</button>
              <button type="button" class="btn btn-success btn-sm" id="btnEditCaptureFrame" style="display:none;" onclick="captureLiveFrame('edit')">📸 Capturar</button>
              <button type="button" class="btn btn-soft btn-sm" id="btnEditStopCamera" style="display:none;" onclick="stopLiveCamera()">✖ Cerrar</button>
              <button type="button" class="btn btn-soft btn-sm" onclick="triggerFallbackCamera('edit')">📲 Reemplazar (Plan B)</button>
              <input type="file" id="editFallbackCameraInput" accept="image/*" capture="environment" style="display:none;" onchange="handleFallbackPhoto(event, 'edit')" />
            </div>

            <div id="editCameraMsg" class="msg-box"></div>
            <video id="editLiveVideo" class="camera-video" autoplay playsinline muted></video>
            <img id="editPhotoPreview" class="photo-preview" alt="" />

            <div id="editClearPhotoWrap" style="display:none; margin-top:6px;">
              <button type="button" class="btn btn-danger-soft btn-sm" onclick="clearCapturedPhoto('edit')">🗑 Quitar foto</button>
            </div>
          </div>
        </div>

        <div class="action-bar" style="margin-bottom:0;">
          <button type="button" class="btn btn-primary btn-sm" onclick="saveEditedItem()">💾 Guardar Cambios</button>
          <button type="button" class="btn btn-soft btn-sm" onclick="cancelEditForm()">Cancelar</button>
        </div>
      </div>
    </section>

    <!-- ==================== 6. SUBMÓDULO CONFIGURACIÓN ==================== -->
    <section id="view-config" class="view">
      <div class="card-tint">
        <h2 class="section-title">
          <span>Control de Acceso</span>
          <span class="role-badge" id="cfgRoleBadge">Fase: Principal</span>
        </h2>

        <div class="form-group">
          <label for="cfgAccessCodeInput">Código de acceso</label>
          <div class="lock-row">
            <input type="password" id="cfgAccessCodeInput" placeholder="Código de acceso" />
            <button type="button" class="btn btn-primary btn-sm" onclick="applyAccessCode()">🔑 Guardar / Aplicar</button>
            <button type="button" class="btn btn-soft btn-sm" onclick="resetAccessCode()">Salir</button>
          </div>
        </div>

        <label class="check-inline">
          <input type="checkbox" id="cfgKeepSession" onchange="onKeepSessionToggle()" />
          <span>Mantener sesión</span>
        </label>

        <div id="accessMsg" class="msg-box"></div>
      </div>

      <div class="card-tint">
        <h2 class="section-title">Empresa y Apariencia</h2>
        <div class="form-group">
          <label for="cfgCompanyInput">Nombre de la Empresa</label>
          <div class="lock-row">
            <input type="text" id="cfgCompanyInput" placeholder="Ej. Nombre de la empresa" readonly />
            <button type="button" class="btn btn-soft btn-sm" id="btnToggleLock" onclick="toggleCompanyLock()">🔒 Desbloquear</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('cfgMsg', 'Desbloquea el campo para editar el nombre de la empresa y vuelve a bloquearlo al guardar.')">?</button>
          </div>
        </div>

        <div class="form-group">
          <label for="cfgThemeSelect">Tema Visual</label>
          <select id="cfgThemeSelect" onchange="applyTheme(this.value, true)">
            <option value="moderno">Moderno</option>
            <option value="claro">Claro</option>
            <option value="oscuro">Oscuro</option>
          </select>
        </div>
      </div>

      <div class="card">
        <h2 class="section-title">Google Apps Script y Extintores</h2>

        <div class="form-group">
          <label for="cfgScriptUrl">Enlace de Google Apps Script (/exec)</label>
          <input type="url" id="cfgScriptUrl" placeholder="https://script.google.com/macros/s/.../exec" />
        </div>

        <div class="form-group">
          <label for="cfgExtintoresUrl">Enlace App Registro de Extintores</label>
          <input type="url" id="cfgExtintoresUrl" placeholder="https://..." />
        </div>

        <div class="action-bar" style="margin-bottom:0;">
          <div class="action-with-q">
            <button type="button" class="btn btn-primary btn-sm" onclick="saveConfigAll()">💾 Guardar Enlaces</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('cfgMsg', 'Guarda localmente el enlace de Google Apps Script (/exec) y el enlace de Registro de extintores.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-success btn-sm" onclick="syncCurrentMonth()">☁️ Enviar Mes a Script</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('cfgMsg', 'Envía los datos del mes actual al script para organizar las carpetas en Drive, guardar el Excel y las fotos, y enviar el correo corporativo.')">?</button>
          </div>
        </div>

        <div id="cfgMsg" class="msg-box"></div>
      </div>

      <!-- RESPALDO DENTRO DE CONFIGURACIÓN -->
      <div class="card">
        <h2 class="section-title">Respaldo y Restauración (.JSON)</h2>

        <div class="action-bar" style="margin-bottom:0;">
          <div class="action-with-q">
            <button type="button" class="btn btn-primary btn-sm" onclick="exportBackupJSON()">⬇️ Descargar Respaldo</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('backupMsg', 'Descarga un archivo .json con toda la información y fotos guardadas localmente.')">?</button>
          </div>

          <div class="action-with-q">
            <button type="button" class="btn btn-soft btn-sm" onclick="document.getElementById('importBackupInput').click()">⬆️ Cargar Respaldo</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('backupMsg', 'Carga un archivo .json de respaldo previo previa confirmación.')">?</button>
            <input type="file" id="importBackupInput" accept=".json,application/json" style="display:none;" onchange="handleImportBackup(event)" />
          </div>
        </div>

        <div id="backupMsg" class="msg-box"></div>
      </div>
    </section>

    <!-- ==================== 7. SUBMÓDULO RETIRO Y DEVOLUCIÓN ==================== -->
    <section id="view-retiros" class="view">
      <div class="card">
        <div class="browser-tabs" role="tablist">
          <button type="button" class="browser-tab active" id="tabBtn-retiro" onclick="switchMovTab('retiro')">Retiro</button>
          <button type="button" class="browser-tab" id="tabBtn-devolucion" onclick="switchMovTab('devolucion')">Devolución</button>
          <button type="button" class="browser-tab" id="tabBtn-prestados" onclick="switchMovTab('prestados')">Materiales prestados</button>
        </div>

        <!-- PESTAÑA 1: RETIRO -->
        <div id="tabPanel-retiro" class="tab-panel active">
          <div class="auto-date-top" id="retAutoDateLabel">Fecha de retiro: --/--/----</div>

          <div class="row-2">
            <div class="form-group">
              <label for="retFirstName">Nombre</label>
              <input type="text" id="retFirstName" placeholder="Ej. Carlos" />
            </div>
            <div class="form-group">
              <label for="retLastName">Apellido</label>
              <input type="text" id="retLastName" placeholder="Ej. Pérez" />
            </div>
          </div>

          <div class="row-2">
            <div class="form-group">
              <label for="retCedula">Cédula</label>
              <input type="text" id="retCedula" placeholder="Ej. V-12345678" />
            </div>
            <div class="form-group">
              <label for="retReturnMode">Tipo de salida</label>
              <select id="retReturnMode">
                <option value="sin_retorno">Sin retorno / Consumible</option>
                <option value="con_retorno">Con retorno</option>
              </select>
            </div>
          </div>

          <div class="row-2">
            <div class="form-group">
              <label for="retItemCode">Código del Ítem</label>
              <input type="text" id="retItemCode" placeholder="Ej. HEAL000001" oninput="previewRetItem()" />
            </div>
            <div class="form-group">
              <label for="retQty">Cantidad</label>
              <input type="number" id="retQty" min="1" value="1" />
            </div>
          </div>

          <div id="retItemPreview" class="msg-box info" style="display:block;">
            Ingresa el código del ítem para verificar su existencia y cantidad registrada.
          </div>

          <div class="form-group" style="margin-top:8px;">
            <label for="retObs">Observación</label>
            <textarea id="retObs" rows="2" placeholder="Ej. Entrega para turno, guardia o mantenimiento..."></textarea>
          </div>

          <div class="action-bar">
            <button type="button" class="btn btn-primary" style="flex:1;" onclick="saveWithdrawal()">📤 Registrar Retiro</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('retMsg', 'Registra el retiro con fecha actual visible. Si eliges Con retorno, el material pasa a Materiales prestados hasta su devolución.')">?</button>
          </div>

          <div id="retMsg" class="msg-box"></div>

          <!-- HISTORIAL DESPLEGABLE DE RETIROS -->
          <button type="button" class="history-toggle-btn" onclick="toggleHistoryPanel('retHistoryBody', 'retHistoryArrow')">
            <span>▾ Historial de Retiros</span>
            <span id="retHistoryArrow">▸</span>
          </button>
          <div id="retHistoryBody" class="history-collapse-body">
            <div class="form-group">
              <label>Filtrar por Mes y Año</label>
              <div class="row-2" id="retFilterMonthPicker"></div>
            </div>
            <div id="withdrawalsList" class="compact-list"></div>
          </div>
        </div>

        <!-- PESTAÑA 2: DEVOLUCIÓN -->
        <div id="tabPanel-devolucion" class="tab-panel">
          <div class="auto-date-top" id="devAutoDateLabel">Fecha de devolución: --/--/----</div>

          <div class="row-2">
            <div class="form-group">
              <label for="devLoanSelect">Préstamo activo</label>
              <select id="devLoanSelect" onchange="syncDevFromSelect()"></select>
            </div>
            <div class="form-group">
              <label for="devItemCode">Código del Ítem</label>
              <input type="text" id="devItemCode" placeholder="Ej. HEAL000001" oninput="previewDevItem()" />
            </div>
          </div>

          <div class="row-2">
            <div class="form-group">
              <label for="devFirstName">Nombre de quien devuelve</label>
              <input type="text" id="devFirstName" placeholder="Ej. Carlos" />
            </div>
            <div class="form-group">
              <label for="devLastName">Apellido</label>
              <input type="text" id="devLastName" placeholder="Ej. Pérez" />
            </div>
          </div>

          <div class="row-2">
            <div class="form-group">
              <label for="devCedula">Cédula</label>
              <input type="text" id="devCedula" placeholder="Ej. V-12345678" />
            </div>
            <div class="form-group">
              <label for="devQty">Cantidad devuelta</label>
              <input type="number" id="devQty" min="1" value="1" />
            </div>
          </div>

          <div id="devItemPreview" class="msg-box info" style="display:block;">
            Selecciona un préstamo o ingresa el código del ítem con retorno pendiente.
          </div>

          <div class="form-group" style="margin-top:8px;">
            <label for="devObs">Observación</label>
            <textarea id="devObs" rows="2" placeholder="Ej. Devuelto completo y en buen estado..."></textarea>
          </div>

          <div class="action-bar">
            <button type="button" class="btn btn-success" style="flex:1;" onclick="saveReturn()">📥 Registrar Devolución</button>
            <button type="button" class="btn-help-q" onclick="showActionHelp('devMsg', 'Registra la devolución con fecha actual visible. Al completarse, el ítem sale de Materiales prestados y queda asentado aquí.')">?</button>
          </div>

          <div id="devMsg" class="msg-box"></div>

          <!-- HISTORIAL DESPLEGABLE DE DEVOLUCIONES -->
          <button type="button" class="history-toggle-btn" onclick="toggleHistoryPanel('devHistoryBody', 'devHistoryArrow')">
            <span>▾ Historial de Devoluciones</span>
            <span id="devHistoryArrow">▸</span>
          </button>
          <div id="devHistoryBody" class="history-collapse-body">
            <div class="form-group">
              <label>Filtrar por Mes y Año</label>
              <div class="row-2" id="devFilterMonthPicker"></div>
            </div>
            <div id="returnsList" class="compact-list"></div>
          </div>
        </div>

        <!-- PESTAÑA 3: MATERIALES PRESTADOS -->
        <div id="tabPanel-prestados" class="tab-panel">
          <h3 class="section-title">Materiales Prestados Pendientes por Devolver</h3>
          <div class="form-group">
            <label>Filtrar por Mes y Año</label>
            <div class="row-2" id="loanFilterMonthPicker"></div>
          </div>
          <div id="loansList" class="compact-list"></div>
        </div>
      </div>
    </section>

    <!-- ==================== 8. VISOR / IMPORTADOR (.JSON / .CSV) ==================== -->
    <section id="view-visor-importador" class="view">
      <div class="card">
        <h2 class="section-title">Visor / Importador (.JSON / .CSV)</h2>

        <div class="form-group">
          <label for="impFileInput">Seleccionar archivo (.json o .csv)</label>
          <input type="file" id="impFileInput" accept=".json,.csv,application/json,text/csv" onchange="onImportFileChange(event)" />
        </div>

        <div class="form-group">
          <label for="impPasteText">O pegar contenido JSON / CSV</label>
          <textarea id="impPasteText" rows="3" placeholder="Pegue aquí el contenido si lo envió o copió como texto..."></textarea>
        </div>

        <div class="action-bar">
          <button type="button" class="btn btn-primary btn-sm" onclick="analyzeImportInput()">🔍 Analizar y Previsualizar</button>
          <button type="button" class="btn btn-soft btn-sm" onclick="clearImportInput()">Limpiar</button>
        </div>

        <div id="impFormatNotice" class="msg-box"></div>

        <div id="impPreviewSection" style="display:none; margin-top:10px;">
          <h3 class="section-title">Vista previa</h3>
          <div id="impPreviewSummary" style="font-size:12px; color:var(--text-muted); margin-bottom:7px;"></div>
          <div class="table-wrap">
            <table>
              <thead id="impPreviewHead"></thead>
              <tbody id="impPreviewBody"></tbody>
            </table>
          </div>

          <div class="form-group" style="margin-top:10px;">
            <label for="impLoadMode">Modo de carga en la app</label>
            <select id="impLoadMode">
              <option value="merge">Combinar / actualizar por código y periodo</option>
              <option value="replace">Reemplazar registros actuales</option>
            </select>
          </div>

          <div class="msg-box warn" style="display:block; margin-top:8px;">
            ¿Desea continuar? Puede generar primero un respaldo (.JSON) de lo que tiene actualmente antes de cargar.
          </div>

          <div class="action-bar" style="margin-top:8px; margin-bottom:0;">
            <button type="button" class="btn btn-success btn-sm" onclick="backupThenImportData()">⬇️ Generar Respaldo (.JSON) y Continuar</button>
            <button type="button" class="btn btn-primary btn-sm" onclick="importDataWithoutBackup()">📥 Continuar sin Respaldo</button>
          </div>
        </div>

        <div id="impStatusMsg" class="msg-box"></div>
      </div>
    </section>

  </main>

  <!-- MODAL DE CONFIRMACIÓN ESTÁNDAR -->
  <div id="confirmModal" class="modal-bg">
    <div class="modal-box">
      <h3 class="modal-title" id="modalTitle"></h3>
      <p id="modalText" style="font-size:13px; color:var(--text-muted); margin:0;"></p>
      <div class="modal-btns">
        <button type="button" class="btn btn-soft btn-sm" onclick="closeModal()">Cancelar</button>
        <button type="button" class="btn btn-primary btn-sm" id="modalConfirmBtn">Aceptar</button>
      </div>
    </div>
  </div>

  <!-- MODAL PARA CARGAR EN MES ACTUAL O MES FUTURO (NUNCA MESES ANTERIORES) -->
  <div id="futureLoadModal" class="modal-bg">
    <div class="modal-box">
      <h3 class="modal-title">Cargar en Mes Actual o Adelante</h3>
      <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 9px 0;">
        Selecciona el mes actual o un mes futuro (no se permiten meses anteriores). Se conservará el código único permanente de cada ítem.
      </p>
      <div class="row-2" id="futureTargetPicker"></div>
      <div id="futureLoadErr" class="msg-box err"></div>
      <div class="modal-btns">
        <button type="button" class="btn btn-soft btn-sm" onclick="closeFutureLoadModal()">Cancelar</button>
        <button type="button" class="btn btn-primary btn-sm" onclick="confirmCurrentOrFutureLoad()">Cargar</button>
      </div>
    </div>
  </div>

  <!-- MODAL DE ALERTA MENSUAL DE RESPALDO (ACEPTAR, NEGAR, OMITIR) -->
  <div id="backupAlertModal" class="modal-bg">
    <div class="modal-box">
      <h3 class="modal-title">Respaldo Mensual</h3>
      <p id="backupAlertText" style="font-size:13px; color:var(--text-muted); margin:0;"></p>
      <div class="modal-btns">
        <button type="button" class="btn btn-soft btn-sm" onclick="handleMonthlyBackupChoice('omitir')">Omitir</button>
        <button type="button" class="btn btn-danger-soft btn-sm" onclick="handleMonthlyBackupChoice('negar')">Negar</button>
        <button type="button" class="btn btn-primary btn-sm" onclick="handleMonthlyBackupChoice('aceptar')">Aceptar</button>
      </div>
    </div>
  </div>

  <!-- MODAL VISOR DE IMAGEN EN CONSULTA ("VER") -->
  <div id="imageViewerModal" class="modal-bg" onclick="if(event.target===this) closeImageViewer()">
    <div class="modal-box">
      <h3 class="modal-title" id="viewerTitle"></h3>
      <div id="viewerSub" style="font-size:12px; color:var(--text-muted);"></div>
      <img id="viewerImg" class="viewer-img" alt="" />
      <div class="modal-btns">
        <button type="button" class="btn btn-primary btn-sm" onclick="closeImageViewer()">Cerrar</button>
      </div>
    </div>
  </div>

  <script>
    /* ==========================================================================
       1. ESTADO GLOBAL, FASES DE ACCESO Y PERSISTENCIA
       ========================================================================== */
    const STORAGE_KEY = "inv_corp_v8_data";
    const SESSION_KEY = "inv_corp_v8_session";
    const SUPERVISOR_CODE = "Super123";
    const ADMIN_CODE = "admin321";

    const MONTHS_ES = [
      "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
      "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
    ];
    const LOGO_SVG_URI = "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='14' fill='%231e4e79'/%3E%3Cpath d='M32 13L50 23V41L32 51L14 41V23L32 13Z' fill='none' stroke='%23ffffff' stroke-width='3.5' stroke-linejoin='round'/%3E%3Cpath d='M14 23L32 33L50 23M32 33V51' stroke='%23cfe3f5' stroke-width='3' stroke-linejoin='round'/%3E%3Ccircle cx='46' cy='46' r='11' fill='%23166534' stroke='%23ffffff' stroke-width='2.5'/%3E%3Cpath d='M41.5 46.2L44.6 49.3L50.8 43' fill='none' stroke='%23ffffff' stroke-width='2.6' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E";

    const now = new Date();
    const CURRENT_YEAR = now.getFullYear();
    const CURRENT_MONTH = String(now.getMonth() + 1).padStart(2, "0");
    const CURRENT_DAY = String(now.getDate()).padStart(2, "0");
    const CURRENT_PERIOD = `${CURRENT_YEAR}-${CURRENT_MONTH}`;
    const CURRENT_AUTO_DATE_ISO = `${CURRENT_YEAR}-${CURRENT_MONTH}-${CURRENT_DAY}`;
    const MAX_SELECT_YEAR = Math.max(2060, CURRENT_YEAR + 35);

    let state = loadState();
    let activeCode = "";
    let keepSessionFlag = false;
    let companyUnlocked = false;
    let cameraStream = null;
    let cameraMode = "reg";
    let capturedPhotoUrl = "";
    let editPhotoUrl = "";
    let pendingConfirmFn = null;
    let analyzedImportPayload = null;

    function loadState() {
      try {
        const raw = localStorage.getItem(STORAGE_KEY) || localStorage.getItem("inv_corp_v7_data") || localStorage.getItem("inv_corp_v6_data");
        if (raw) {
          const d = JSON.parse(raw);
          return {
            companyName: d.companyName || "",
            theme: d.theme || "moderno",
            appsScriptUrl: d.appsScriptUrl || "",
            extintoresUrl: d.extintoresUrl || "",
            categories: Array.isArray(d.categories) ? d.categories : [],
            locations: Array.isArray(d.locations) ? d.locations : [],
            items: Array.isArray(d.items) ? d.items : [],
            withdrawals: Array.isArray(d.withdrawals) ? d.withdrawals : [],
            returns: Array.isArray(d.returns) ? d.returns : [],
            loans: Array.isArray(d.loans) ? d.loans : [],
            backupStatusByPeriod: d.backupStatusByPeriod || {}
          };
        }
      } catch (e) {
        console.error(e);
      }
      return {
        companyName: "",
        theme: "moderno",
        appsScriptUrl: "",
        extintoresUrl: "",
        categories: [],
        locations: [],
        items: [],
        withdrawals: [],
        returns: [],
        loans: [],
        backupStatusByPeriod: {}
      };
    }

    function saveState() {
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
      } catch (e) {
        alert("Almacenamiento local lleno. Descarga un respaldo JSON.");
      }
    }

    function detectRoleFromCode(codeStr) {
      const c = String(codeStr || "").trim();
      if (c === ADMIN_CODE) return "admin";
      if (c === SUPERVISOR_CODE) return "supervisor";
      return "principal";
    }

    function getRoleLabel(role) {
      if (role === "admin") return "Fase: Administrador";
      if (role === "supervisor") return "Fase: Supervisor";
      return "Fase: Principal";
    }

    function getCurrentRole() {
      return detectRoleFromCode(activeCode);
    }

    function canEditItems() {
      const r = getCurrentRole();
      return r === "supervisor" || r === "admin";
    }

    function canDeleteHistory() {
      return getCurrentRole() === "admin";
    }

    function restoreSessionOnStart() {
      try {
        const raw = localStorage.getItem(SESSION_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && parsed.keepSession && parsed.code) {
            keepSessionFlag = true;
            activeCode = String(parsed.code);
            return;
          }
        }
      } catch (e) {
        console.error(e);
      }
      keepSessionFlag = false;
      activeCode = "";
      localStorage.removeItem(SESSION_KEY);
    }

    function syncSessionStorage() {
      if (keepSessionFlag && activeCode) {
        localStorage.setItem(SESSION_KEY, JSON.stringify({
          keepSession: true,
          code: activeCode
        }));
      } else {
        localStorage.removeItem(SESSION_KEY);
      }
    }

    function refreshRoleUI() {
      const role = getCurrentRole();
      const label = getRoleLabel(role);

      const cfgBadge = document.getElementById("cfgRoleBadge");
      if (cfgBadge) cfgBadge.textContent = label;

      const editBadge = document.getElementById("editRoleBadge");
      if (editBadge) editBadge.textContent = label;

      const editWarn = document.getElementById("editRoleWarning");
      const editBody = document.getElementById("editProtectedBody");
      if (editWarn && editBody) {
        if (canEditItems()) {
          editWarn.style.display = "none";
          editBody.style.display = "block";
        } else {
          editWarn.style.display = "block";
          editBody.style.display = "none";
          cancelEditForm();
        }
      }

      const keepChk = document.getElementById("cfgKeepSession");
      if (keepChk) keepChk.checked = keepSessionFlag;

      const codeInp = document.getElementById("cfgAccessCodeInput");
      if (codeInp) codeInp.value = activeCode || "";
    }

    function applyAccessCode() {
      const codeInp = document.getElementById("cfgAccessCodeInput");
      const keepChk = document.getElementById("cfgKeepSession");
      const msg = document.getElementById("accessMsg");
      const entered = (codeInp.value || "").trim();

      keepSessionFlag = !!(keepChk && keepChk.checked);
      activeCode = entered;
      syncSessionStorage();
      refreshRoleUI();

      const role = getCurrentRole();
      if (role === "admin") {
        msg.className = "msg-box ok";
        msg.textContent = "Código leído: Fase Administrador activa (Edición y borrar historiales habilitados).";
      } else if (role === "supervisor") {
        msg.className = "msg-box ok";
        msg.textContent = "Código leído: Fase Supervisor activa (Edición habilitada; borrar historiales bloqueado).";
      } else {
        msg.className = entered ? "msg-box warn" : "msg-box info";
        msg.textContent = entered
          ? "Código no reconocido. Se mantiene en Fase Principal (operativa base)."
          : "Sin código activo: Fase Principal (operativa base).";
      }

      renderWithdrawalsList();
      renderReturnsList();
      if (document.getElementById("view-edicion").classList.contains("active") && canEditItems()) {
        renderEditList();
      }
    }

    function resetAccessCode() {
      activeCode = "";
      keepSessionFlag = false;
      syncSessionStorage();
      refreshRoleUI();
      const msg = document.getElementById("accessMsg");
      msg.className = "msg-box info";
      msg.textContent = "Sesión cerrada. Se volvió a la Fase Principal por defecto.";
      renderWithdrawalsList();
      renderReturnsList();
    }

    function onKeepSessionToggle() {
      const keepChk = document.getElementById("cfgKeepSession");
      keepSessionFlag = !!(keepChk && keepChk.checked);
      syncSessionStorage();
    }

    function setupDynamicManifest() {
      const manifestObj = {
        name: state.companyName ? `${state.companyName} - Inventario` : "Sistema de Inventario",
        short_name: state.companyName || "Inventario",
        start_url: "./",
        display: "standalone",
        background_color: "#e9f1f8",
        theme_color: "#1e4e79",
        icons: [
          { src: LOGO_SVG_URI, sizes: "192x192", type: "image/svg+xml", purpose: "any maskable" },
          { src: LOGO_SVG_URI, sizes: "512x512", type: "image/svg+xml", purpose: "any maskable" }
        ]
      };
      const blob = new Blob([JSON.stringify(manifestObj)], { type: "application/manifest+json" });
      const url = URL.createObjectURL(blob);
      document.getElementById("dynamicManifest").setAttribute("href", url);
      document.getElementById("dynamicFavicon").setAttribute("href", LOGO_SVG_URI);
      document.getElementById("dynamicAppleIcon").setAttribute("href", LOGO_SVG_URI);
    }

    function applyTheme(themeName, persist) {
      const valid = ["moderno", "claro", "oscuro"].includes(themeName) ? themeName : "moderno";
      document.body.setAttribute("data-theme", valid);
      const sel = document.getElementById("cfgThemeSelect");
      if (sel) sel.value = valid;
      if (persist) {
        state.theme = valid;
        saveState();
      }
    }

    function esc(str) {
      return String(str ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
    }

    function prefix2(text) {
      const clean = String(text || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[^a-zA-Z0-9]/g, "")
        .toUpperCase();
      return (clean + "XX").slice(0, 2);
    }

    function safeFileToken(text) {
      return (String(text || "ITEM")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[^a-zA-Z0-9_-]+/g, "_")
        .replace(/^_+|_+$/g, "")
        .toUpperCase()) || "ITEM";
    }

    function showActionHelp(boxId, text) {
      const el = document.getElementById(boxId);
      if (!el) return;
      el.className = "msg-box info";
      el.textContent = text;
    }

    /* ==========================================================================
       2. SELECTORES DE FECHA CON RANGO AMPLIO HACIA EL FUTURO
       ========================================================================== */
    function buildMonthYear(id, defaultVal, onChangeName) {
      const box = document.getElementById(id);
      if (!box) return;
      const [defY, defM] = (defaultVal || CURRENT_PERIOD).split("-");

      const mOpts = MONTHS_ES.map((mName, i) => {
        const v = String(i + 1).padStart(2, "0");
        return `<option value="${v}" ${v === defM ? "selected" : ""}>${mName}</option>`;
      }).join("");

      let yOpts = "";
      for (let y = CURRENT_YEAR - 3; y <= MAX_SELECT_YEAR; y++) {
        yOpts += `<option value="${y}" ${String(y) === defY ? "selected" : ""}>${y}</option>`;
      }

      const onchangeAttr = onChangeName ? `onchange="${onChangeName}()"` : "";
      box.innerHTML = `
        <select id="${id}-m" ${onchangeAttr}>${mOpts}</select>
        <select id="${id}-y" ${onchangeAttr}>${yOpts}</select>
      `;
    }

    function getMonthYear(id) {
      const m = document.getElementById(`${id}-m`)?.value || CURRENT_MONTH;
      const y = document.getElementById(`${id}-y`)?.value || String(CURRENT_YEAR);
      return `${y}-${m}`;
    }

    function buildDayMonthYear(id, defaultIso) {
      const box = document.getElementById(id);
      if (!box) return;
      const [defY, defM, defD] = (defaultIso || CURRENT_AUTO_DATE_ISO).split("-");

      let dOpts = "";
      for (let d = 1; d <= 31; d++) {
        const v = String(d).padStart(2, "0");
        dOpts += `<option value="${v}" ${v === defD ? "selected" : ""}>${v}</option>`;
      }

      const mOpts = MONTHS_ES.map((mName, i) => {
        const v = String(i + 1).padStart(2, "0");
        return `<option value="${v}" ${v === defM ? "selected" : ""}>${mName}</option>`;
      }).join("");

      let yOpts = "";
      for (let y = CURRENT_YEAR - 3; y <= MAX_SELECT_YEAR; y++) {
        yOpts += `<option value="${y}" ${String(y) === defY ? "selected" : ""}>${y}</option>`;
      }

      box.innerHTML = `
        <select id="${id}-d">${dOpts}</select>
        <select id="${id}-m">${mOpts}</select>
        <select id="${id}-y">${yOpts}</select>
      `;
    }

    function setDayMonthYear(id, isoDate) {
      const [y, m, d] = (isoDate || CURRENT_AUTO_DATE_ISO).split("-");
      if (document.getElementById(`${id}-d`)) document.getElementById(`${id}-d`).value = d;
      if (document.getElementById(`${id}-m`)) document.getElementById(`${id}-m`).value = m;
      if (document.getElementById(`${id}-y`)) document.getElementById(`${id}-y`).value = y;
    }

    function getDayMonthYear(id) {
      const d = document.getElementById(`${id}-d`)?.value || CURRENT_DAY;
      const m = document.getElementById(`${id}-m`)?.value || CURRENT_MONTH;
      const y = document.getElementById(`${id}-y`)?.value || String(CURRENT_YEAR);
      return `${y}-${m}-${d}`;
    }

    function fmtDate(iso) {
      if (!iso || !iso.includes("-")) return iso || "";
      const [y, m, d] = iso.split("-");
      return `${d}/${m}/${y}`;
    }

    function fmtPeriod(period) {
      if (!period || !period.includes("-")) return period || "";
      const [y, m] = period.split("-");
      const idx = parseInt(m, 10) - 1;
      return `${MONTHS_ES[idx] || m} ${y}`;
    }

    /* ==========================================================================
       3. DETECCIÓN DE MES ACTUAL Y ALERTA DE RESPALDO MENSUAL
       ========================================================================== */
    function autoGenerateCurrentMonthIfNeeded() {
      if (!state.items.length) return 0;

      const codesInCurrent = new Set(
        state.items
          .filter(it => it.period === CURRENT_PERIOD)
          .map(it => String(it.code || "").toUpperCase())
      );

      const latestByCode = new Map();
      state.items.forEach(it => {
        const c = String(it.code || "").toUpperCase();
        if (!c) return;
        const prev = latestByCode.get(c);
        if (!prev || String(it.period) >= String(prev.period)) {
          latestByCode.set(c, it);
        }
      });

      let added = 0;
      latestByCode.forEach((src, code) => {
        if (!codesInCurrent.has(code)) {
          state.items.push({
            ...src,
            id: "itm_" + Date.now() + "_" + Math.random().toString(36).slice(2, 7),
            code: src.code,
            period: CURRENT_PERIOD,
            date: CURRENT_AUTO_DATE_ISO,
            checked: false,
            photoName: src.photoData ? `${src.code}.jpg` : ""
          });
          added++;
        }
      });

      if (added > 0) saveState();
      return added;
    }

    function checkMonthlyBackupAlert() {
      if (!state.items.length) return;
      const status = state.backupStatusByPeriod[CURRENT_PERIOD];
      if (status === "accepted" || status === "denied") return;

      document.getElementById("backupAlertText").textContent =
        `No tienes respaldo del inventario este mes (${fmtPeriod(CURRENT_PERIOD)}), ¿deseas realizarlo?`;
      document.getElementById("backupAlertModal").classList.add("active");
    }

    function handleMonthlyBackupChoice(choice) {
      document.getElementById("backupAlertModal").classList.remove("active");
      const msg = document.getElementById("menuMsg");

      if (choice === "aceptar") {
        exportBackupJSON(true);
        state.backupStatusByPeriod[CURRENT_PERIOD] = "accepted";
        saveState();
        msg.className = "msg-box ok";
        msg.textContent = `Respaldo de ${fmtPeriod(CURRENT_PERIOD)} descargado.`;
      } else if (choice === "negar") {
        state.backupStatusByPeriod[CURRENT_PERIOD] = "denied";
        saveState();
        msg.className = "msg-box warn";
        msg.textContent = `Respaldo de ${fmtPeriod(CURRENT_PERIOD)} marcado como negado.`;
      } else {
        msg.className = "msg-box info";
        msg.textContent = `Aviso omitido para ${fmtPeriod(CURRENT_PERIOD)}.`;
      }
    }

    /* ==========================================================================
       4. NAVEGACIÓN, EMPRESA Y ENLACE DE EXTINTORES
       ========================================================================== */
    function refreshCompanyLabels() {
      const name = state.companyName ? state.companyName : "Sin empresa";
      document.getElementById("topbarCompany").textContent = name;
      const cfgInput = document.getElementById("cfgCompanyInput");
      if (cfgInput && !companyUnlocked) {
        cfgInput.value = state.companyName || "";
      }
      setupDynamicManifest();
    }

    function openView(viewName, title) {
      stopLiveCamera();
      const menuMsg = document.getElementById("menuMsg");
      if (menuMsg) menuMsg.className = "msg-box";

      document.querySelectorAll(".view").forEach(v => v.classList.remove("active"));
      document.getElementById(`view-${viewName}`).classList.add("active");
      document.getElementById("topbarTitle").textContent = title;
      document.getElementById("btnBack").style.display = "inline-flex";
      window.scrollTo({ top: 0, behavior: "smooth" });

      refreshRoleUI();

      if (viewName === "registro") {
        document.getElementById("regAutoDateLabel").textContent = `Fecha de registro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
        syncSelects();
        updateCodePreview();
      } else if (viewName === "catalogos") {
        renderCatalogs();
      } else if (viewName === "checklist") {
        syncSelects();
        renderChecklist();
      } else if (viewName === "consulta") {
        syncSelects();
        renderConsultaTable();
      } else if (viewName === "edicion") {
        syncSelects();
        cancelEditForm();
        if (canEditItems()) renderEditList();
      } else if (viewName === "config") {
        loadConfigFields();
      } else if (viewName === "retiros") {
        document.getElementById("retAutoDateLabel").textContent = `Fecha de retiro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
        document.getElementById("devAutoDateLabel").textContent = `Fecha de devolución: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
        refreshLoanSelect();
        previewRetItem();
        previewDevItem();
        renderWithdrawalsList();
        renderReturnsList();
        renderLoansList();
      }
    }

    function goMenu() {
      stopLiveCamera();
      document.querySelectorAll(".view").forEach(v => v.classList.remove("active"));
      document.getElementById("view-menu").classList.add("active");
      document.getElementById("topbarTitle").textContent = "Menú Principal";
      document.getElementById("btnBack").style.display = "none";
      refreshCompanyLabels();
    }

    function openExtinguishersAppLink() {
      const url = (state.extintoresUrl || "").trim();
      if (url) {
        window.open(url, "_blank", "noopener,noreferrer");
      } else {
        const msg = document.getElementById("menuMsg");
        msg.className = "msg-box info";
        msg.textContent = "Enlace de Registro de extintores pendiente por configurar en Configuración.";
      }
    }

    /* ==========================================================================
       5. CONFIGURACIÓN (ACCESO, EMPRESA CON CANDADO, TEMAS, SCRIPT /EXEC, RESPALDO)
       ========================================================================== */
    function loadConfigFields() {
      refreshRoleUI();
      const inp = document.getElementById("cfgCompanyInput");
      inp.value = state.companyName || "";
      companyUnlocked = false;
      inp.setAttribute("readonly", "readonly");
      const btn = document.getElementById("btnToggleLock");
      btn.textContent = "🔒 Desbloquear";
      btn.className = "btn btn-soft btn-sm";

      document.getElementById("cfgThemeSelect").value = state.theme || "moderno";
      document.getElementById("cfgScriptUrl").value = state.appsScriptUrl || "";
      document.getElementById("cfgExtintoresUrl").value = state.extintoresUrl || "";
    }

    function toggleCompanyLock() {
      const inp = document.getElementById("cfgCompanyInput");
      const btn = document.getElementById("btnToggleLock");

      if (!companyUnlocked) {
        companyUnlocked = true;
        inp.removeAttribute("readonly");
        inp.focus();
        btn.textContent = "💾 Guardar";
        btn.className = "btn btn-success btn-sm";
      } else {
        state.companyName = inp.value.trim();
        saveState();
        companyUnlocked = false;
        inp.setAttribute("readonly", "readonly");
        btn.textContent = "🔒 Desbloquear";
        btn.className = "btn btn-soft btn-sm";
        refreshCompanyLabels();
      }
    }

    function saveConfigAll() {
      const scriptUrl = document.getElementById("cfgScriptUrl").value.trim();
      const extUrl = document.getElementById("cfgExtintoresUrl").value.trim();
      const msg = document.getElementById("cfgMsg");

      if (scriptUrl && (!scriptUrl.includes("script.google.com") || !scriptUrl.endsWith("/exec"))) {
        msg.className = "msg-box err";
        msg.textContent = "La URL de Google Apps Script debe terminar en /exec.";
        return;
      }

      state.appsScriptUrl = scriptUrl;
      state.extintoresUrl = extUrl;
      saveState();

      msg.className = "msg-box ok";
      msg.textContent = "Enlaces guardados.";
    }

    async function syncCurrentMonth() {
      const scriptUrl = (document.getElementById("cfgScriptUrl").value || state.appsScriptUrl || "").trim();
      const msg = document.getElementById("cfgMsg");
      if (!scriptUrl) {
        msg.className = "msg-box warn";
        msg.textContent = "Ingresa primero el enlace de Google Apps Script (/exec).";
        return;
      }
      const list = state.items.filter(it => it.period === CURRENT_PERIOD);
      if (!list.length) {
        msg.className = "msg-box warn";
        msg.textContent = `No hay ítems en ${fmtPeriod(CURRENT_PERIOD)}.`;
        return;
      }

      const [yrStr, moStr] = CURRENT_PERIOD.split("-");
      const monthName = MONTHS_ES[parseInt(moStr, 10) - 1] || moStr;
      const payloadItems = list.map(it => ({
        ...it,
        photoName: it.photoData ? `${it.code}.jpg` : ""
      }));

      msg.className = "msg-box info";
      msg.textContent = `Enviando ${payloadItems.length} ítems de ${fmtPeriod(CURRENT_PERIOD)} al script...`;
      try {
        await fetch(scriptUrl, {
          method: "POST",
          mode: "no-cors",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            companyName: state.companyName || "",
            period: CURRENT_PERIOD,
            yearFolder: yrStr,
            monthFolder: monthName,
            periodLabel: fmtPeriod(CURRENT_PERIOD),
            items: payloadItems,
            withdrawals: state.withdrawals.filter(w => (w.period || String(w.date || "").slice(0, 7)) === CURRENT_PERIOD),
            returns: state.returns.filter(r => (r.period || String(r.date || "").slice(0, 7)) === CURRENT_PERIOD),
            loans: state.loans
          })
        });
        msg.className = "msg-box ok";
        msg.textContent = `Enviados ${payloadItems.length} ítems de ${fmtPeriod(CURRENT_PERIOD)}.`;
      } catch (e) {
        msg.className = "msg-box err";
        msg.textContent = "Error al conectar con Google Apps Script.";
      }
    }

    /* ==========================================================================
       6. CATEGORÍAS Y UBICACIONES
       ========================================================================== */
    function renderCatalogs() {
      const catEl = document.getElementById("categoryList");
      const locEl = document.getElementById("locationList");

      catEl.innerHTML = state.categories.length
        ? state.categories.map((c, i) => `
            <div class="compact-item">
              <span style="font-weight:700; color:var(--text-label);"><span class="prefix-tag">${prefix2(c)}</span>${esc(c)}</span>
              <button type="button" class="btn btn-danger-soft btn-sm" onclick="removeCategory(${i})">✕</button>
            </div>
          `).join("")
        : `<div style="font-size:12px; color:var(--text-muted);">Sin categorías.</div>`;

      locEl.innerHTML = state.locations.length
        ? state.locations.map((l, i) => `
            <div class="compact-item">
              <span style="font-weight:700; color:var(--text-label);"><span class="prefix-tag">${prefix2(l)}</span>${esc(l)}</span>
              <button type="button" class="btn btn-danger-soft btn-sm" onclick="removeLocation(${i})">✕</button>
            </div>
          `).join("")
        : `<div style="font-size:12px; color:var(--text-muted);">Sin ubicaciones.</div>`;
    }

    function addCategory() {
      const inp = document.getElementById("newCatInput");
      const v = inp.value.trim();
      if (!v) return;
      if (state.categories.some(x => x.toLowerCase() === v.toLowerCase())) {
        alert("Categoría ya registrada.");
        return;
      }
      state.categories.push(v);
      saveState();
      inp.value = "";
      renderCatalogs();
    }

    function removeCategory(i) {
      state.categories.splice(i, 1);
      saveState();
      renderCatalogs();
    }

    function addLocation() {
      const inp = document.getElementById("newLocInput");
      const v = inp.value.trim();
      if (!v) return;
      if (state.locations.some(x => x.toLowerCase() === v.toLowerCase())) {
        alert("Ubicación ya registrada.");
        return;
      }
      state.locations.push(v);
      saveState();
      inp.value = "";
      renderCatalogs();
    }

    function removeLocation(i) {
      state.locations.splice(i, 1);
      saveState();
      renderCatalogs();
    }

    function syncSelects() {
      const catOpts = state.categories.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
      const locOpts = state.locations.map(l => `<option value="${esc(l)}">${esc(l)}</option>`).join("");

      const regCat = document.getElementById("regCategory");
      const regLoc = document.getElementById("regLocation");
      const prevRC = regCat.value;
      const prevRL = regLoc.value;
      regCat.innerHTML = `<option value="">Seleccionar</option>${catOpts}`;
      regLoc.innerHTML = `<option value="">Seleccionar</option>${locOpts}`;
      if (state.categories.includes(prevRC)) regCat.value = prevRC;
      if (state.locations.includes(prevRL)) regLoc.value = prevRL;

      ["chkCategory", "qryCategory"].forEach(id => {
        const el = document.getElementById(id);
        if (!el) return;
        const prev = el.value;
        el.innerHTML = `<option value="">Seleccionar</option>${catOpts}`;
        if (state.categories.includes(prev)) el.value = prev;
      });

      ["chkLocation", "qryLocation"].forEach(id => {
        const el = document.getElementById(id);
        if (!el) return;
        const prev = el.value;
        el.innerHTML = `<option value="">Seleccionar</option>${locOpts}`;
        if (state.locations.includes(prev)) el.value = prev;
      });
    }

    /* ==========================================================================
       7. CÓDIGO ÚNICO PERMANENTE DE 6 DÍGITOS
       ========================================================================== */
    function generateUniqueCode(category, location) {
      if (!category || !location) return "";
      const pref = prefix2(category) + prefix2(location);
      const used = new Set(state.items.map(it => String(it.code || "").toUpperCase()));

      let maxSeq = 0;
      used.forEach(c => {
        const m = c.match(/(\d{6})$/);
        if (m) {
          const n = parseInt(m[1], 10);
          if (n > maxSeq) maxSeq = n;
        }
      });

      let seq = maxSeq + 1;
      let code = `${pref}${String(seq).padStart(6, "0")}`;
      while (used.has(code)) {
        seq++;
        code = `${pref}${String(seq).padStart(6, "0")}`;
      }
      return code;
    }

    function updateCodePreview() {
      const cat = document.getElementById("regCategory").value;
      const loc = document.getElementById("regLocation").value;
      const box = document.getElementById("regCodeBox");

      if (!cat || !loc) {
        box.className = "code-box pending";
        box.innerHTML = `<span>--</span>`;
      } else {
        const code = generateUniqueCode(cat, loc);
        box.className = "code-box";
        box.innerHTML = `<span>${code}</span><span style="font-size:11px; font-family:sans-serif;">Permanente</span>`;
      }
      updatePhotoNameTag();
    }

    function updatePhotoNameTag() {
      const cat = document.getElementById("regCategory").value;
      const loc = document.getElementById("regLocation").value;
      const tag = document.getElementById("photoNameTag");
      if (!cat || !loc) {
        tag.textContent = "--";
        return;
      }
      const code = generateUniqueCode(cat, loc);
      tag.textContent = `${code}.jpg`;
    }

    /* ==========================================================================
       8. CÁMARA EN VIVO + PLAN B (REGISTRO Y SOBRESCRITURA EN EDICIÓN)
       ========================================================================== */
    async function startLiveCamera(mode) {
      cameraMode = mode || "reg";
      const isEdit = cameraMode === "edit";
      const video = document.getElementById(isEdit ? "editLiveVideo" : "liveVideo");
      const msg = document.getElementById(isEdit ? "editCameraMsg" : "cameraMsg");
      stopLiveCamera();

      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        msg.className = "msg-box warn";
        msg.textContent = "Cámara en vivo no disponible. Usa Captura Directa (Plan B).";
        return;
      }

      msg.className = "msg-box info";
      msg.textContent = "Solicitando acceso a cámara...";
      try {
        cameraStream = await navigator.mediaDevices.getUserMedia({
          video: { facingMode: { ideal: "environment" } },
          audio: false
        });
        video.srcObject = cameraStream;
        video.style.display = "block";
        document.getElementById(isEdit ? "btnEditCaptureFrame" : "btnCaptureFrame").style.display = "inline-flex";
        document.getElementById(isEdit ? "btnEditStopCamera" : "btnStopCamera").style.display = "inline-flex";
        msg.className = "msg-box ok";
        msg.textContent = "Cámara lista.";
      } catch (err) {
        msg.className = "msg-box err";
        msg.textContent = (err.name === "NotAllowedError" || err.name === "PermissionDeniedError")
          ? "Permiso de cámara denegado. Usa Plan B."
          : "No se pudo abrir la cámara. Usa Plan B.";
      }
    }

    function captureLiveFrame(mode) {
      const targetMode = mode || cameraMode || "reg";
      const isEdit = targetMode === "edit";
      const video = document.getElementById(isEdit ? "editLiveVideo" : "liveVideo");
      if (!video.videoWidth) return;

      const canvas = document.getElementById("captureCanvas");
      const scale = Math.min(1, 900 / video.videoWidth);
      canvas.width = Math.round(video.videoWidth * scale);
      canvas.height = Math.round(video.videoHeight * scale);
      canvas.getContext("2d").drawImage(video, 0, 0, canvas.width, canvas.height);
      const dataUrl = canvas.toDataURL("image/jpeg", 0.76);

      if (isEdit) editPhotoUrl = dataUrl;
      else capturedPhotoUrl = dataUrl;

      showPhoto(dataUrl, targetMode);
      stopLiveCamera();
    }

    function stopLiveCamera() {
      if (cameraStream) {
        cameraStream.getTracks().forEach(t => t.stop());
        cameraStream = null;
      }
      ["liveVideo", "editLiveVideo"].forEach(id => {
        const v = document.getElementById(id);
        if (v) {
          v.style.display = "none";
          v.srcObject = null;
        }
      });
      ["btnCaptureFrame", "btnStopCamera", "btnEditCaptureFrame", "btnEditStopCamera"].forEach(id => {
        const b = document.getElementById(id);
        if (b) b.style.display = "none";
      });
    }

    function triggerFallbackCamera(mode) {
      stopLiveCamera();
      const inputId = mode === "edit" ? "editFallbackCameraInput" : "fallbackCameraInput";
      document.getElementById(inputId).click();
    }

    function handleFallbackPhoto(ev, mode) {
      const file = ev.target.files && ev.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = function (e) {
        const img = new Image();
        img.onload = function () {
          const canvas = document.getElementById("captureCanvas");
          const scale = Math.min(1, 900 / img.width);
          canvas.width = Math.round(img.width * scale);
          canvas.height = Math.round(img.height * scale);
          canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
          const dataUrl = canvas.toDataURL("image/jpeg", 0.76);

          if (mode === "edit") editPhotoUrl = dataUrl;
          else capturedPhotoUrl = dataUrl;

          showPhoto(dataUrl, mode);
        };
        img.src = e.target.result;
      };
      reader.readAsDataURL(file);
    }

    function showPhoto(dataUrl, mode) {
      const isEdit = mode === "edit";
      const p = document.getElementById(isEdit ? "editPhotoPreview" : "photoPreview");
      p.src = dataUrl;
      p.style.display = "block";
      document.getElementById(isEdit ? "editClearPhotoWrap" : "clearPhotoWrap").style.display = "block";
      const msg = document.getElementById(isEdit ? "editCameraMsg" : "cameraMsg");
      msg.className = "msg-box ok";
      msg.textContent = isEdit ? "Imagen actualizada para guardar." : "Imagen lista.";
    }

    function clearCapturedPhoto(mode) {
      const isEdit = mode === "edit";
      if (isEdit) editPhotoUrl = "";
      else capturedPhotoUrl = "";

      const p = document.getElementById(isEdit ? "editPhotoPreview" : "photoPreview");
      p.src = "";
      p.style.display = "none";
      document.getElementById(isEdit ? "editClearPhotoWrap" : "clearPhotoWrap").style.display = "none";
      document.getElementById(isEdit ? "editFallbackCameraInput" : "fallbackCameraInput").value = "";
      document.getElementById(isEdit ? "editCameraMsg" : "cameraMsg").className = "msg-box";
    }

    /* ==========================================================================
       9. GUARDAR ÍTEM
       ========================================================================== */
    function saveNewItem() {
      const period = getMonthYear("regMonthPicker");
      const officer = document.getElementById("regOfficer").value.trim();
      const category = document.getElementById("regCategory").value;
      const location = document.getElementById("regLocation").value;
      const name = document.getElementById("regName").value.trim();
      const qty = parseInt(document.getElementById("regQty").value, 10) || 1;
      const condition = document.getElementById("regCondition").value;
      const date = CURRENT_AUTO_DATE_ISO;
      const obs = document.getElementById("regObs").value.trim();
      const msg = document.getElementById("regMsg");

      if (!officer) {
        msg.className = "msg-box err";
        msg.textContent = "Completa el funcionario que registra.";
        return;
      }
      if (!category || !location) {
        msg.className = "msg-box err";
        msg.textContent = "Selecciona categoría y ubicación.";
        return;
      }
      if (!name) {
        msg.className = "msg-box err";
        msg.textContent = "Completa el nombre o descripción del ítem.";
        return;
      }

      const code = generateUniqueCode(category, location);
      const photoName = capturedPhotoUrl ? `${code}.jpg` : "";

      state.items.push({
        id: "itm_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6),
        code,
        period,
        officer,
        category,
        location,
        name,
        qty,
        condition,
        date,
        obs,
        checked: false,
        photoName,
        photoData: capturedPhotoUrl || ""
      });
      saveState();

      document.getElementById("regName").value = "";
      document.getElementById("regQty").value = "1";
      document.getElementById("regObs").value = "";
      document.getElementById("regAutoDateLabel").textContent = `Fecha de registro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
      clearCapturedPhoto("reg");
      updateCodePreview();

      msg.className = "msg-box ok";
      msg.textContent = `Guardado con código ${code}.`;
    }

    /* ==========================================================================
       10. CHECKLIST (FILTROS DESPLEGABLES IGUAL QUE CONSULTA + MES ANTERIOR / ACTUAL O FUTURO)
       ========================================================================== */
    function toggleChecklistFiltersPanel() {
      document.getElementById("chkCollapsibleFilters").classList.toggle("open");
    }

    function prevPeriodStr(period) {
      const [yStr, mStr] = period.split("-");
      let y = parseInt(yStr, 10);
      let m = parseInt(mStr, 10) - 1;
      if (m < 1) { m = 12; y -= 1; }
      return `${y}-${String(m).padStart(2, "0")}`;
    }

    function requestLoadPreviousMonth() {
      const targetPeriod = getMonthYear("chkMonthPicker");
      const prevPeriod = prevPeriodStr(targetPeriod);
      const prevItems = state.items.filter(it => it.period === prevPeriod);
      const msg = document.getElementById("chkMsg");

      if (!prevItems.length) {
        msg.className = "msg-box warn";
        msg.textContent = `Sin registros en ${fmtPeriod(prevPeriod)}.`;
        return;
      }

      const existing = state.items.filter(it => it.period === targetPeriod);
      if (existing.length > 0) {
        openConfirm(
          "Sobrescribir periodo",
          `Ya hay ${existing.length} ítems en ${fmtPeriod(targetPeriod)}. ¿Sobrescribir con los de ${fmtPeriod(prevPeriod)} conservando sus códigos únicos?`,
          () => applyCopyFromPool(prevItems, targetPeriod, true)
        );
      } else {
        applyCopyFromPool(prevItems, targetPeriod, false);
      }
    }

    function openCurrentOrFutureLoadModal() {
      document.getElementById("futureLoadErr").className = "msg-box err";
      buildMonthYear("futureTargetPicker", CURRENT_PERIOD, "");
      document.getElementById("futureLoadModal").classList.add("active");
    }

    function closeFutureLoadModal() {
      document.getElementById("futureLoadModal").classList.remove("active");
    }

    function confirmCurrentOrFutureLoad() {
      const targetPeriod = getMonthYear("futureTargetPicker");
      const errBox = document.getElementById("futureLoadErr");

      if (String(targetPeriod) < String(CURRENT_PERIOD)) {
        errBox.className = "msg-box err";
        errBox.textContent = "Solo puedes seleccionar el mes actual o meses futuros (no meses anteriores).";
        return;
      }

      const sourcePeriod = getMonthYear("chkMonthPicker");
      const sourceItems = state.items.filter(it => it.period === sourcePeriod);
      const pool = sourceItems.length ? sourceItems : state.items;

      if (!pool.length) {
        errBox.className = "msg-box err";
        errBox.textContent = "No hay ítems base disponibles para cargar.";
        return;
      }

      closeFutureLoadModal();
      const existing = state.items.filter(it => it.period === targetPeriod);
      if (existing.length > 0) {
        openConfirm(
          "Confirmar carga",
          `Ya existen ${existing.length} ítems en ${fmtPeriod(targetPeriod)}. ¿Sobrescribir conservando sus códigos únicos permanentes?`,
          () => applyCopyFromPool(pool, targetPeriod, true)
        );
      } else {
        applyCopyFromPool(pool, targetPeriod, false);
      }
    }

    function applyCopyFromPool(pool, targetPeriod, overwrite) {
      if (overwrite) {
        state.items = state.items.filter(it => it.period !== targetPeriod);
      }
      const existingCodes = new Set(
        state.items.filter(it => it.period === targetPeriod).map(it => String(it.code || "").toUpperCase())
      );

      let count = 0;
      pool.forEach(src => {
        const c = String(src.code || "").toUpperCase();
        if (!c || existingCodes.has(c)) return;
        existingCodes.add(c);
        state.items.push({
          ...src,
          id: "itm_" + Date.now() + "_" + Math.random().toString(36).slice(2, 7),
          code: src.code,
          period: targetPeriod,
          date: `${targetPeriod}-01`,
          checked: false,
          photoName: src.photoData ? `${src.code}.jpg` : ""
        });
        count++;
      });

      saveState();
      if (getMonthYear("chkMonthPicker") !== targetPeriod) {
        buildMonthYear("chkMonthPicker", targetPeriod, "renderChecklist");
      }
      renderChecklist();
      const msg = document.getElementById("chkMsg");
      msg.className = "msg-box ok";
      msg.textContent = `Cargados ${count} ítems en ${fmtPeriod(targetPeriod)}.`;
    }

    function renderChecklist() {
      const period = getMonthYear("chkMonthPicker");
      const filtersOpen = document.getElementById("chkCollapsibleFilters").classList.contains("open");
      const cat = filtersOpen ? document.getElementById("chkCategory").value : "";
      const loc = filtersOpen ? document.getElementById("chkLocation").value : "";

      const list = state.items.filter(it => {
        if (it.period !== period) return false;
        if (cat && it.category !== cat) return false;
        if (loc && it.location !== loc) return false;
        return true;
      });

      const checkedNum = list.filter(it => it.checked).length;
      document.getElementById("chkCounter").textContent = `${checkedNum} / ${list.length} verificados`;

      const cont = document.getElementById("checklistContainer");
      if (!list.length) {
        cont.innerHTML = `<div style="font-size:12.5px; color:var(--text-muted); padding:6px 0;">Sin ítems para ${esc(fmtPeriod(period))}.</div>`;
        return;
      }

      cont.innerHTML = list.map(it => `
        <div class="chk-row" id="chk-row-${it.id}">
          <div class="chk-head" onclick="toggleChkRow('${it.id}')">
            <div class="chk-head-left">
              <input type="checkbox" class="chk-check" ${it.checked ? "checked" : ""}
                onclick="event.stopPropagation(); setItemChecked('${it.id}', this.checked)" />
              <div style="min-width:0;">
                <div class="chk-title">${esc(it.name)}</div>
                <div class="chk-meta">${esc(it.code)} · ${esc(it.category)} · ${esc(it.location)}</div>
              </div>
            </div>
            <span style="font-size:12px; color:var(--text-muted);">▾</span>
          </div>
          <div class="chk-detail">
            <div><strong>Funcionario:</strong> ${esc(it.officer || "-")} · <strong>Cant:</strong> ${it.qty} · <strong>Estado:</strong> ${esc(it.condition)}</div>
            <div><strong>Fecha:</strong> ${fmtDate(it.date)}</div>
            ${it.obs ? `<div><strong>Obs.:</strong> ${esc(it.obs)}</div>` : ""}
            ${it.photoData ? `<img src="${it.photoData}" style="max-width:150px; border-radius:8px; margin-top:6px; display:block;" alt="" />` : ""}
          </div>
        </div>
      `).join("");
    }

    function toggleChkRow(id) {
      const el = document.getElementById(`chk-row-${id}`);
      if (el) el.classList.toggle("open");
    }

    function setItemChecked(id, val) {
      const it = state.items.find(x => x.id === id);
      if (!it) return;
      it.checked = val;
      saveState();
      renderChecklist();
    }

    /* ==========================================================================
       11. CONSULTA (FILTRADA POR MES/AÑO SELECCIONADO + VISOR "VER" + EXPORTAR)
       ========================================================================== */
    function toggleConsultaFilters() {
      document.getElementById("qryCollapsibleFilters").classList.toggle("open");
    }

    function getFilteredConsulta() {
      const period = getMonthYear("qryMonthPicker");
      const filtersOpen = document.getElementById("qryCollapsibleFilters").classList.contains("open");
      const term = document.getElementById("qrySearch").value.trim().toLowerCase();
      const cat = filtersOpen ? document.getElementById("qryCategory").value : "";
      const loc = filtersOpen ? document.getElementById("qryLocation").value : "";

      return state.items.filter(it => {
        if (it.period !== period) return false;
        if (cat && it.category !== cat) return false;
        if (loc && it.location !== loc) return false;
        if (term) {
          const byCode = String(it.code || "").toLowerCase().includes(term);
          const byName = String(it.name || "").toLowerCase().includes(term);
          if (!byCode && !byName) return false;
        }
        return true;
      });
    }

    function renderConsultaTable() {
      const list = getFilteredConsulta();
      document.getElementById("qryCount").textContent = `${list.length} registros`;
      const tbody = document.getElementById("qryTableBody");

      if (!list.length) {
        tbody.innerHTML = `<tr><td colspan="11" style="text-align:center; color:var(--text-muted);">Sin registros para el periodo seleccionado.</td></tr>`;
        return;
      }

      tbody.innerHTML = list.map(it => `
        <tr>
          <td><strong>${esc(it.code)}</strong></td>
          <td>
            ${it.photoData
              ? `<button type="button" class="btn btn-soft btn-xs" onclick="viewItemImage('${it.id}')">👁 Ver</button>`
              : `<span style="color:var(--text-muted);">—</span>`}
          </td>
          <td>${esc(fmtPeriod(it.period))}</td>
          <td>${esc(it.officer || "-")}</td>
          <td>${esc(it.category)}</td>
          <td>${esc(it.location)}</td>
          <td>${esc(it.name)}</td>
          <td>${it.qty}</td>
          <td>${esc(it.condition)}</td>
          <td>${fmtDate(it.date)}</td>
          <td>${it.checked ? "Sí" : "No"}</td>
        </tr>
      `).join("");
    }

    function viewItemImage(id) {
      const it = state.items.find(x => x.id === id);
      if (!it || !it.photoData) return;
      document.getElementById("viewerTitle").textContent = `${it.code} · ${it.name}`;
      document.getElementById("viewerSub").textContent =
        `${it.code}.jpg | ${it.category} · ${it.location} | ${fmtPeriod(it.period)}`;
      document.getElementById("viewerImg").src = it.photoData;
      document.getElementById("imageViewerModal").classList.add("active");
    }

    function closeImageViewer() {
      document.getElementById("imageViewerModal").classList.remove("active");
      document.getElementById("viewerImg").src = "";
    }

    function writeSpreadsheet(records, suffix) {
      const msg = document.getElementById("qryMsg");
      if (!records.length) {
        msg.className = "msg-box warn";
        msg.textContent = "Sin registros para exportar.";
        return;
      }

      const rows = records.map(it => ({
        "Empresa": state.companyName || "",
        "Código": it.code,
        "Periodo": fmtPeriod(it.period),
        "Funcionario": it.officer || "",
        "Categoría": it.category,
        "Ubicación": it.location,
        "Nombre": it.name,
        "Cantidad": it.qty,
        "Estado": it.condition,
        "Fecha": fmtDate(it.date),
        "Verificado": it.checked ? "Sí" : "No",
        "Observaciones": it.obs || "",
        "Imagen": it.photoData ? `${it.code}.jpg` : ""
      }));

      const fileBase = `Inventario_${safeFileToken(state.companyName || "Sistema")}_${suffix}_${CURRENT_PERIOD}`;

      if (typeof XLSX !== "undefined") {
        const ws = XLSX.utils.json_to_sheet(rows);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Inventario");
        XLSX.writeFile(wb, `${fileBase}.xlsx`);
      } else {
        const headers = Object.keys(rows[0]);
        const lines = [
          headers.join(";"),
          ...rows.map(r => headers.map(h => `"${String(r[h]).replace(/"/g, '""')}"`).join(";"))
        ];
        const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
        const a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = `${fileBase}.csv`;
        a.click();
      }

      msg.className = "msg-box ok";
      msg.textContent = `Exportados ${records.length} registros (${suffix}).`;
    }

    function exportExcelGeneral() {
      writeSpreadsheet(state.items, "General");
    }

    function exportExcelFiltered() {
      writeSpreadsheet(getFilteredConsulta(), "Filtro");
    }

    async function copyAllInventoryText() {
      const msg = document.getElementById("qryMsg");
      if (!state.items.length) {
        msg.className = "msg-box warn";
        msg.textContent = "No hay registros para copiar.";
        return;
      }

      const lines = state.items.map((it, idx) =>
        `${idx + 1}. [${it.code}] ${it.name} | Cant: ${it.qty} | Estado: ${it.condition} | Cat: ${it.category} | Ubic: ${it.location} | Periodo: ${fmtPeriod(it.period)} | Fecha: ${fmtDate(it.date)}${it.obs ? " | Obs: " + it.obs : ""}`
      );
      const fullText = lines.join("\n");

      try {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(fullText);
        } else {
          const ta = document.createElement("textarea");
          ta.value = fullText;
          document.body.appendChild(ta);
          ta.select();
          document.execCommand("copy");
          document.body.removeChild(ta);
        }
        msg.className = "msg-box ok";
        msg.textContent = `Copiados ${state.items.length} registros.`;
      } catch (e) {
        msg.className = "msg-box err";
        msg.textContent = "No se pudo copiar al portapapeles.";
      }
    }

    /* ==========================================================================
       12. EDICIÓN (SUPERVISOR / ADMIN + BÚSQUEDA + MES ACTUAL Y FUTUROS + FOTO)
       ========================================================================== */
    function isPeriodEditable(period) {
      return String(period) >= String(CURRENT_PERIOD);
    }

    function renderEditList() {
      if (!canEditItems()) {
        refreshRoleUI();
        return;
      }

      const period = getMonthYear("editMonthPicker");
      const canEdit = isPeriodEditable(period);
      document.getElementById("editLockMsg").style.display = canEdit ? "none" : "block";
      if (!canEdit) cancelEditForm();

      const term = document.getElementById("editSearch").value.trim().toLowerCase();
      const cont = document.getElementById("editListContainer");

      if (!term) {
        cont.innerHTML = "";
        return;
      }

      const list = state.items.filter(it => {
        if (it.period !== period) return false;
        const bCode = String(it.code || "").toLowerCase().includes(term);
        const bName = String(it.name || "").toLowerCase().includes(term);
        return bCode || bName;
      });

      if (!list.length) {
        cont.innerHTML = `<div style="font-size:12.5px; color:var(--text-muted);">Sin coincidencias en ${fmtPeriod(period)}.</div>`;
        return;
      }

      cont.innerHTML = list.map(it => `
        <div class="compact-item">
          <div style="min-width:0; flex:1;">
            <div style="font-weight:700; color:var(--text-label);">${esc(it.code)} · ${esc(it.name)}</div>
            <div style="font-size:11.5px; color:var(--text-muted);">${esc(it.category)} · ${esc(it.location)} · Cant: ${it.qty} · ${fmtDate(it.date)}</div>
          </div>
          ${canEdit ? `
            <div style="display:flex; gap:5px; flex-shrink:0;">
              <button type="button" class="btn btn-soft btn-sm" onclick="openEditItem('${it.id}')">✏️</button>
              <button type="button" class="btn btn-danger-soft btn-sm" onclick="askDeleteItem('${it.id}')">🗑</button>
            </div>
          ` : `<span style="font-size:11px; color:var(--text-muted);">Bloqueado</span>`}
        </div>
      `).join("");
    }

    function openEditItem(id) {
      if (!canEditItems()) return;
      const it = state.items.find(x => x.id === id);
      if (!it || !isPeriodEditable(it.period)) return;

      stopLiveCamera();
      document.getElementById("editItemId").value = it.id;
      document.getElementById("editCodeTitle").textContent = it.code;
      document.getElementById("editOfficer").value = it.officer || "";
      document.getElementById("editName").value = it.name;
      document.getElementById("editQty").value = it.qty;
      document.getElementById("editCondition").value = it.condition;
      setDayMonthYear("editDatePicker", it.date);
      document.getElementById("editObs").value = it.obs || "";
      document.getElementById("editPhotoNameTag").textContent = `${it.code}.jpg`;
      document.getElementById("editCameraMsg").className = "msg-box";

      editPhotoUrl = it.photoData || "";
      const preview = document.getElementById("editPhotoPreview");
      const clearWrap = document.getElementById("editClearPhotoWrap");
      if (editPhotoUrl) {
        preview.src = editPhotoUrl;
        preview.style.display = "block";
        clearWrap.style.display = "block";
      } else {
        preview.src = "";
        preview.style.display = "none";
        clearWrap.style.display = "none";
      }

      document.getElementById("editFormCard").style.display = "block";
      document.getElementById("editFormCard").scrollIntoView({ behavior: "smooth" });
    }

    function cancelEditForm() {
      stopLiveCamera();
      document.getElementById("editFormCard").style.display = "none";
      document.getElementById("editItemId").value = "";
      editPhotoUrl = "";
    }

    function saveEditedItem() {
      if (!canEditItems()) return;
      const id = document.getElementById("editItemId").value;
      const it = state.items.find(x => x.id === id);
      if (!it || !isPeriodEditable(it.period)) return;

      const name = document.getElementById("editName").value.trim();
      if (!name) {
        alert("El nombre no puede quedar vacío.");
        return;
      }

      it.officer = document.getElementById("editOfficer").value.trim();
      it.name = name;
      it.qty = parseInt(document.getElementById("editQty").value, 10) || 1;
      it.condition = document.getElementById("editCondition").value;
      it.date = getDayMonthYear("editDatePicker");
      it.obs = document.getElementById("editObs").value.trim();
      it.photoData = editPhotoUrl || "";
      it.photoName = editPhotoUrl ? `${it.code}.jpg` : "";

      saveState();
      cancelEditForm();
      renderEditList();
    }

    function askDeleteItem(id) {
      if (!canEditItems()) return;
      const it = state.items.find(x => x.id === id);
      if (!it || !isPeriodEditable(it.period)) return;

      openConfirm(
        "Eliminar Ítem",
        `¿Eliminar "${it.name}" (${it.code})?`,
        () => {
          state.items = state.items.filter(x => x.id !== id);
          saveState();
          cancelEditForm();
          renderEditList();
        }
      );
    }

    /* ==========================================================================
       13. MÓDULO RETIRO Y DEVOLUCIÓN (PESTAÑAS, HISTORIALES DESPLEGABLES Y BORRADO ADMIN)
       ========================================================================== */
    function toggleHistoryPanel(bodyId, arrowId) {
      const body = document.getElementById(bodyId);
      const arrow = document.getElementById(arrowId);
      if (!body) return;
      const isOpen = body.classList.toggle("open");
      if (arrow) arrow.textContent = isOpen ? "▾" : "▸";
    }

    function switchMovTab(tabName) {
      ["retiro", "devolucion", "prestados"].forEach(t => {
        document.getElementById(`tabBtn-${t}`).classList.toggle("active", t === tabName);
        document.getElementById(`tabPanel-${t}`).classList.toggle("active", t === tabName);
      });
      if (tabName === "retiro") {
        document.getElementById("retAutoDateLabel").textContent = `Fecha de retiro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
        renderWithdrawalsList();
      } else if (tabName === "devolucion") {
        document.getElementById("devAutoDateLabel").textContent = `Fecha de devolución: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
        refreshLoanSelect();
        previewDevItem();
        renderReturnsList();
      } else if (tabName === "prestados") {
        renderLoansList();
      }
    }

    function previewRetItem() {
      const code = document.getElementById("retItemCode").value.trim().toUpperCase();
      const box = document.getElementById("retItemPreview");
      if (!code) {
        box.className = "msg-box info";
        box.textContent = "Ingresa el código del ítem para verificar su existencia y cantidad registrada.";
        return;
      }
      const match = state.items.find(it => String(it.code || "").toUpperCase() === code);
      if (!match) {
        box.className = "msg-box warn";
        box.textContent = `Código ${code} no encontrado en inventario.`;
      } else {
        box.className = "msg-box ok";
        box.textContent = `${match.name} · ${match.category} · ${match.location} · Cant. actual: ${match.qty}`;
      }
    }

    function saveWithdrawal() {
      const firstName = document.getElementById("retFirstName").value.trim();
      const lastName = document.getElementById("retLastName").value.trim();
      const cedula = document.getElementById("retCedula").value.trim();
      const returnMode = document.getElementById("retReturnMode").value;
      const date = CURRENT_AUTO_DATE_ISO;
      const itemCode = document.getElementById("retItemCode").value.trim().toUpperCase();
      const qty = parseInt(document.getElementById("retQty").value, 10) || 0;
      const obs = document.getElementById("retObs").value.trim();
      const msg = document.getElementById("retMsg");

      if (!firstName || !lastName || !cedula) {
        msg.className = "msg-box err";
        msg.textContent = "Completa nombre, apellido y cédula.";
        return;
      }
      if (!itemCode) {
        msg.className = "msg-box err";
        msg.textContent = "Indica el código del ítem.";
        return;
      }
      if (qty < 1) {
        msg.className = "msg-box err";
        msg.textContent = "La cantidad debe ser al menos 1.";
        return;
      }

      const item = state.items.find(it => String(it.code || "").toUpperCase() === itemCode);
      if (!item) {
        msg.className = "msg-box err";
        msg.textContent = `No existe un ítem con código ${itemCode}.`;
        return;
      }

      if (qty > Number(item.qty || 0)) {
        msg.className = "msg-box err";
        msg.textContent = `Cantidad insuficiente. Disponible: ${item.qty}.`;
        return;
      }

      item.qty = Number(item.qty) - qty;
      const retPeriod = date.slice(0, 7);
      const isReturnable = returnMode === "con_retorno";

      const withdrawalRec = {
        id: "ret_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6),
        firstName,
        lastName,
        cedula,
        date,
        period: retPeriod,
        itemCode: item.code,
        itemName: item.name,
        qty,
        returnMode,
        obs
      };
      state.withdrawals.unshift(withdrawalRec);

      if (isReturnable) {
        state.loans.unshift({
          id: "loan_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6),
          firstName,
          lastName,
          cedula,
          date,
          period: retPeriod,
          itemCode: item.code,
          itemName: item.name,
          totalQty: qty,
          pendingQty: qty,
          obs
        });
      }

      saveState();

      document.getElementById("retFirstName").value = "";
      document.getElementById("retLastName").value = "";
      document.getElementById("retCedula").value = "";
      document.getElementById("retQty").value = "1";
      document.getElementById("retObs").value = "";
      document.getElementById("retAutoDateLabel").textContent = `Fecha de retiro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
      previewRetItem();
      renderWithdrawalsList();
      renderLoansList();
      refreshLoanSelect();

      msg.className = "msg-box ok";
      msg.textContent = isReturnable
        ? `Préstamo con retorno de ${qty} (${item.code}) registrado. Pasa a Materiales prestados.`
        : `Retiro sin retorno / consumible de ${qty} (${item.code}) registrado.`;
    }

    function renderWithdrawalsList() {
      const box = document.getElementById("withdrawalsList");
      const filterPeriod = getMonthYear("retFilterMonthPicker");
      const filtered = state.withdrawals.filter(w => {
        const p = w.period || String(w.date || "").slice(0, 7);
        return p === filterPeriod;
      });

      if (!filtered.length) {
        box.innerHTML = `<div style="font-size:12px; color:var(--text-muted);">Sin retiros en ${esc(fmtPeriod(filterPeriod))}.</div>`;
        return;
      }

      const allowDelete = canDeleteHistory();
      box.innerHTML = filtered.map(w => {
        const isRet = w.returnMode === "con_retorno";
        return `
          <div class="compact-item">
            <div style="min-width:0; flex:1;">
              <div style="font-weight:700; color:var(--text-label);">
                ${esc(w.firstName)} ${esc(w.lastName)} · C.I. ${esc(w.cedula)}
                <span class="badge-kind ${isRet ? "badge-retorno" : "badge-consumible"}">${isRet ? "Con retorno" : "Sin retorno / Consumible"}</span>
              </div>
              <div style="font-size:11.5px; color:var(--text-muted);">Código: <strong>${esc(w.itemCode)}</strong> · ${esc(w.itemName || "")} · Cant: <strong>${w.qty}</strong> · Fecha: ${fmtDate(w.date)}</div>
              ${w.obs ? `<div style="font-size:11.5px; color:var(--text-muted);">Obs.: ${esc(w.obs)}</div>` : ""}
            </div>
            ${allowDelete
              ? `<button type="button" class="btn btn-danger-soft btn-xs" onclick="deleteWithdrawalHistory('${w.id}')">🗑</button>`
              : ``}
          </div>
        `;
      }).join("");
    }

    function deleteWithdrawalHistory(id) {
      if (!canDeleteHistory()) {
        alert("Solo el código de Administrador permite borrar historiales.");
        return;
      }
      const w = state.withdrawals.find(x => x.id === id);
      if (!w) return;
      openConfirm(
        "Borrar registro de retiro",
        `¿Eliminar el retiro de ${w.qty} (${w.itemCode}) del historial?`,
        () => {
          state.withdrawals = state.withdrawals.filter(x => x.id !== id);
          saveState();
          renderWithdrawalsList();
        }
      );
    }

    function refreshLoanSelect() {
      const sel = document.getElementById("devLoanSelect");
      if (!sel) return;
      const activeLoans = state.loans.filter(l => Number(l.pendingQty || 0) > 0);
      if (!activeLoans.length) {
        sel.innerHTML = `<option value="">Seleccionar</option>`;
        return;
      }
      sel.innerHTML = `<option value="">Seleccionar</option>` + activeLoans.map(l =>
        `<option value="${esc(l.id)}">${esc(l.itemCode)} · ${esc(l.firstName)} ${esc(l.lastName)} (Pend: ${l.pendingQty})</option>`
      ).join("");
    }

    function syncDevFromSelect() {
      const loanId = document.getElementById("devLoanSelect").value;
      if (!loanId) return;
      const loan = state.loans.find(l => l.id === loanId);
      if (!loan) return;
      document.getElementById("devItemCode").value = loan.itemCode;
      document.getElementById("devFirstName").value = loan.firstName;
      document.getElementById("devLastName").value = loan.lastName;
      document.getElementById("devCedula").value = loan.cedula;
      document.getElementById("devQty").value = String(loan.pendingQty);
      previewDevItem();
    }

    function previewDevItem() {
      const code = document.getElementById("devItemCode").value.trim().toUpperCase();
      const box = document.getElementById("devItemPreview");
      if (!code) {
        box.className = "msg-box info";
        box.textContent = "Selecciona un préstamo o ingresa el código del ítem con retorno pendiente.";
        return;
      }
      const matchingLoans = state.loans.filter(l =>
        String(l.itemCode || "").toUpperCase() === code && Number(l.pendingQty || 0) > 0
      );
      if (!matchingLoans.length) {
        box.className = "msg-box warn";
        box.textContent = `No hay préstamos pendientes con código ${code}.`;
      } else {
        const totalPend = matchingLoans.reduce((acc, l) => acc + Number(l.pendingQty || 0), 0);
        box.className = "msg-box ok";
        box.textContent = `${matchingLoans[0].itemName || code} · Código ${code} · Pendiente por devolver: ${totalPend}`;
      }
    }

    function saveReturn() {
      const selectedLoanId = document.getElementById("devLoanSelect").value;
      const itemCode = document.getElementById("devItemCode").value.trim().toUpperCase();
      const firstName = document.getElementById("devFirstName").value.trim();
      const lastName = document.getElementById("devLastName").value.trim();
      const cedula = document.getElementById("devCedula").value.trim();
      const qty = parseInt(document.getElementById("devQty").value, 10) || 0;
      const obs = document.getElementById("devObs").value.trim();
      const date = CURRENT_AUTO_DATE_ISO;
      const msg = document.getElementById("devMsg");

      if (!itemCode || qty < 1) {
        msg.className = "msg-box err";
        msg.textContent = "Indica el código del ítem y una cantidad válida a devolver.";
        return;
      }

      let targetLoan = null;
      if (selectedLoanId) {
        targetLoan = state.loans.find(l => l.id === selectedLoanId && Number(l.pendingQty || 0) > 0);
      }
      if (!targetLoan) {
        targetLoan = state.loans.find(l =>
          String(l.itemCode || "").toUpperCase() === itemCode && Number(l.pendingQty || 0) > 0
        );
      }

      if (!targetLoan) {
        msg.className = "msg-box err";
        msg.textContent = `No se encontró un préstamo activo para el código ${itemCode}.`;
        return;
      }

      if (qty > Number(targetLoan.pendingQty || 0)) {
        msg.className = "msg-box err";
        msg.textContent = `La cantidad devuelta supera lo pendiente (${targetLoan.pendingQty}).`;
        return;
      }

      targetLoan.pendingQty = Number(targetLoan.pendingQty) - qty;

      const invItem = state.items.find(it => String(it.code || "").toUpperCase() === targetLoan.itemCode.toUpperCase());
      if (invItem) {
        invItem.qty = Number(invItem.qty || 0) + qty;
      }

      const devPeriod = date.slice(0, 7);
      state.returns.unshift({
        id: "dev_" + Date.now() + "_" + Math.random().toString(36).slice(2, 6),
        firstName: firstName || targetLoan.firstName,
        lastName: lastName || targetLoan.lastName,
        cedula: cedula || targetLoan.cedula,
        date,
        period: devPeriod,
        itemCode: targetLoan.itemCode,
        itemName: targetLoan.itemName || "",
        qty,
        obs
      });

      saveState();

      document.getElementById("devItemCode").value = "";
      document.getElementById("devFirstName").value = "";
      document.getElementById("devLastName").value = "";
      document.getElementById("devCedula").value = "";
      document.getElementById("devQty").value = "1";
      document.getElementById("devObs").value = "";
      document.getElementById("devAutoDateLabel").textContent = `Fecha de devolución: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;

      refreshLoanSelect();
      previewDevItem();
      renderReturnsList();
      renderLoansList();

      msg.className = "msg-box ok";
      msg.textContent = targetLoan.pendingQty === 0
        ? `Devolución completa de ${qty} (${targetLoan.itemCode}). Ya salió de Materiales prestados.`
        : `Devolución parcial de ${qty} (${targetLoan.itemCode}). Restan ${targetLoan.pendingQty} en prestados.`;
    }

    function renderReturnsList() {
      const box = document.getElementById("returnsList");
      const filterPeriod = getMonthYear("devFilterMonthPicker");
      const filtered = state.returns.filter(r => {
        const p = r.period || String(r.date || "").slice(0, 7);
        return p === filterPeriod;
      });

      if (!filtered.length) {
        box.innerHTML = `<div style="font-size:12px; color:var(--text-muted);">Sin devoluciones en ${esc(fmtPeriod(filterPeriod))}.</div>`;
        return;
      }

      const allowDelete = canDeleteHistory();
      box.innerHTML = filtered.map(r => `
        <div class="compact-item">
          <div style="min-width:0; flex:1;">
            <div style="font-weight:700; color:var(--text-label);">${esc(r.firstName)} ${esc(r.lastName)} · C.I. ${esc(r.cedula)}</div>
            <div style="font-size:11.5px; color:var(--text-muted);">Código: <strong>${esc(r.itemCode)}</strong> · ${esc(r.itemName || "")} · Devuelto: <strong>${r.qty}</strong> · Fecha: ${fmtDate(r.date)}</div>
            ${r.obs ? `<div style="font-size:11.5px; color:var(--text-muted);">Obs.: ${esc(r.obs)}</div>` : ""}
          </div>
          ${allowDelete
            ? `<button type="button" class="btn btn-danger-soft btn-xs" onclick="deleteReturnHistory('${r.id}')">🗑</button>`
            : ``}
        </div>
      `).join("");
    }

    function deleteReturnHistory(id) {
      if (!canDeleteHistory()) {
        alert("Solo el código de Administrador permite borrar historiales.");
        return;
      }
      const r = state.returns.find(x => x.id === id);
      if (!r) return;
      openConfirm(
        "Borrar registro de devolución",
        `¿Eliminar la devolución de ${r.qty} (${r.itemCode}) del historial?`,
        () => {
          state.returns = state.returns.filter(x => x.id !== id);
          saveState();
          renderReturnsList();
        }
      );
    }

    function renderLoansList() {
      const box = document.getElementById("loansList");
      const filterPeriod = getMonthYear("loanFilterMonthPicker");
      const active = state.loans.filter(l => {
        if (Number(l.pendingQty || 0) <= 0) return false;
        const p = l.period || String(l.date || "").slice(0, 7);
        return p === filterPeriod;
      });

      if (!active.length) {
        box.innerHTML = `<div style="font-size:12px; color:var(--text-muted);">Sin materiales prestados pendientes en ${esc(fmtPeriod(filterPeriod))}.</div>`;
        return;
      }

      box.innerHTML = active.map(l => `
        <div class="compact-item">
          <div style="min-width:0; flex:1;">
            <div style="font-weight:700; color:var(--text-label);">${esc(l.itemCode)} · ${esc(l.itemName || "")} <span class="badge-kind badge-retorno">Pendiente: ${l.pendingQty}</span></div>
            <div style="font-size:11.5px; color:var(--text-muted);">Prestado a: ${esc(l.firstName)} ${esc(l.lastName)} (C.I. ${esc(l.cedula)}) · Fecha: ${fmtDate(l.date)}</div>
            ${l.obs ? `<div style="font-size:11.5px; color:var(--text-muted);">Obs.: ${esc(l.obs)}</div>` : ""}
          </div>
          <button type="button" class="btn btn-soft btn-xs" onclick="quickSelectLoanForReturn('${l.id}')">Devolver</button>
        </div>
      `).join("");
    }

    function quickSelectLoanForReturn(loanId) {
      switchMovTab("devolucion");
      const sel = document.getElementById("devLoanSelect");
      sel.value = loanId;
      syncDevFromSelect();
    }

    /* ==========================================================================
       14. RESPALDO JSON
       ========================================================================== */
    function exportBackupJSON(silent) {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `Respaldo_Inventario_${CURRENT_PERIOD}.json`;
      a.click();

      state.backupStatusByPeriod[CURRENT_PERIOD] = "accepted";
      saveState();

      if (!silent) {
        const msg = document.getElementById("backupMsg");
        msg.className = "msg-box ok";
        msg.textContent = `Respaldo de ${fmtPeriod(CURRENT_PERIOD)} descargado.`;
      }
    }

    function handleImportBackup(ev) {
      const file = ev.target.files && ev.target.files[0];
      ev.target.value = "";
      if (!file) return;

      const reader = new FileReader();
      reader.onload = function (e) {
        try {
          const d = JSON.parse(e.target.result);
          if (!d || !Array.isArray(d.items)) throw new Error("Inválido");

          openConfirm(
            "Cargar Respaldo",
            `Se restaurarán ${d.items.length} ítems y se reemplazarán los datos actuales. ¿Continuar?`,
            () => {
              state = {
                companyName: d.companyName || "",
                theme: d.theme || "moderno",
                appsScriptUrl: d.appsScriptUrl || "",
                extintoresUrl: d.extintoresUrl || "",
                categories: Array.isArray(d.categories) ? d.categories : [],
                locations: Array.isArray(d.locations) ? d.locations : [],
                items: d.items,
                withdrawals: Array.isArray(d.withdrawals) ? d.withdrawals : [],
                returns: Array.isArray(d.returns) ? d.returns : [],
                loans: Array.isArray(d.loans) ? d.loans : [],
                backupStatusByPeriod: d.backupStatusByPeriod || {}
              };
              saveState();
              applyTheme(state.theme, false);
              refreshCompanyLabels();
              const msg = document.getElementById("backupMsg");
              msg.className = "msg-box ok";
              msg.textContent = `Respaldo cargado (${state.items.length} ítems).`;
            }
          );
        } catch (err) {
          const msg = document.getElementById("backupMsg");
          msg.className = "msg-box err";
          msg.textContent = "Archivo JSON no válido.";
        }
      };
      reader.readAsText(file);
    }

    /* ==========================================================================
       15. VISOR / IMPORTADOR (.JSON / .CSV)
       ========================================================================== */
    function onImportFileChange(ev) {
      const file = ev.target.files && ev.target.files[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = function (e) {
        const txt = e.target.result || "";
        document.getElementById("impPasteText").value = txt;
        analyzeImportContent(txt, file.name);
      };
      reader.readAsText(file);
    }

    function analyzeImportInput() {
      const file = document.getElementById("impFileInput").files && document.getElementById("impFileInput").files[0];
      const txt = document.getElementById("impPasteText").value;
      analyzeImportContent(txt, file ? file.name : "contenido");
    }

    function clearImportInput() {
      analyzedImportPayload = null;
      document.getElementById("impFileInput").value = "";
      document.getElementById("impPasteText").value = "";
      document.getElementById("impFormatNotice").className = "msg-box";
      document.getElementById("impPreviewSection").style.display = "none";
      document.getElementById("impStatusMsg").className = "msg-box";
    }

    function parseSimpleCsv(rawText) {
      const lines = rawText.split(/\r?\n/).filter(l => l.trim().length > 0);
      if (!lines.length) return { headers: [], rows: [] };
      const first = lines[0];
      const sep = (first.split(";").length > first.split(",").length) ? ";" : ",";

      const splitCsvLine = (line) => {
        const out = [];
        let cur = "";
        let inQuotes = false;
        for (let i = 0; i < line.length; i++) {
          const ch = line[i];
          const nxt = line[i + 1];
          if (ch === '"') {
            if (inQuotes && nxt === '"') {
              cur += '"';
              i++;
            } else {
              inQuotes = !inQuotes;
            }
          } else if (ch === sep && !inQuotes) {
            out.push(cur.trim());
            cur = "";
          } else {
            cur += ch;
          }
        }
        out.push(cur.trim());
        return out;
      };

      const headers = splitCsvLine(lines[0]).map((h, idx) => h || `Columna_${idx + 1}`);
      const rows = lines.slice(1).map(l => {
        const parts = splitCsvLine(l);
        const obj = {};
        headers.forEach((h, idx) => {
          obj[h] = parts[idx] ?? "";
        });
        return obj;
      });
      return { headers, rows };
    }

    function mapCsvRowToItem(r, idx) {
      const code = String(r["Código"] || r["Codigo"] || r["codigo"] || r["code"] || `IMP${String(idx + 1).padStart(6, "0")}`).trim();
      const name = String(r["Nombre"] || r["nombre"] || r["Item"] || r["item"] || `Ítem ${idx + 1}`).trim();
      const category = String(r["Categoría"] || r["Categoria"] || r["categoria"] || "General").trim();
      const location = String(r["Ubicación"] || r["Ubicacion"] || r["ubicacion"] || "General").trim();
      const qty = parseInt(r["Cantidad"] || r["cantidad"] || r["Cant."] || 1, 10) || 1;
      const condition = String(r["Estado"] || r["estado"] || "Operativo").trim();
      const officer = String(r["Funcionario"] || r["funcionario"] || "").trim();
      const obs = String(r["Observaciones"] || r["observaciones"] || "").trim();

      let period = CURRENT_PERIOD;
      const rawPeriod = String(r["Periodo"] || r["periodo"] || "").trim();
      if (/^\d{4}-\d{2}$/.test(rawPeriod)) {
        period = rawPeriod;
      } else if (rawPeriod) {
        const lowerP = rawPeriod.toLowerCase();
        const foundIdx = MONTHS_ES.findIndex(m => lowerP.startsWith(m.toLowerCase()));
        const yrMatch = rawPeriod.match(/\d{4}/);
        if (foundIdx >= 0 && yrMatch) {
          period = `${yrMatch[0]}-${String(foundIdx + 1).padStart(2, "0")}`;
        }
      }

      return {
        id: "imp_" + Date.now() + "_" + idx + "_" + Math.random().toString(36).slice(2, 6),
        code,
        period,
        officer,
        category,
        location,
        name,
        qty,
        condition,
        date: CURRENT_AUTO_DATE_ISO,
        obs,
        checked: String(r["Verificado"] || "").toLowerCase() === "sí" || String(r["Verificado"] || "").toLowerCase() === "si",
        photoName: "",
        photoData: ""
      };
    }

    function analyzeImportContent(rawText, fileName) {
      const trimmed = String(rawText || "").trim();
      const notice = document.getElementById("impFormatNotice");
      const previewSec = document.getElementById("impPreviewSection");
      const statusMsg = document.getElementById("impStatusMsg");
      statusMsg.className = "msg-box";

      if (!trimmed) {
        previewSec.style.display = "none";
        notice.className = "msg-box warn";
        notice.textContent = "Selecciona un archivo (.json o .csv) o pega contenido para analizar.";
        return;
      }

      const lowerName = String(fileName || "").toLowerCase();
      const looksJson = lowerName.endsWith(".json") || trimmed.startsWith("{") || trimmed.startsWith("[");

      if (looksJson) {
        try {
          const parsed = JSON.parse(trimmed);
          let items = [];
          let categories = [];
          let locations = [];
          let withdrawals = [];
          let returns = [];
          let loans = [];

          if (Array.isArray(parsed)) {
            items = parsed;
          } else if (parsed && typeof parsed === "object") {
            items = Array.isArray(parsed.items) ? parsed.items : [];
            categories = Array.isArray(parsed.categories) ? parsed.categories : [];
            locations = Array.isArray(parsed.locations) ? parsed.locations : [];
            withdrawals = Array.isArray(parsed.withdrawals) ? parsed.withdrawals : [];
            returns = Array.isArray(parsed.returns) ? parsed.returns : [];
            loans = Array.isArray(parsed.loans) ? parsed.loans : [];
          }

          analyzedImportPayload = {
            format: "JSON",
            items,
            categories,
            locations,
            withdrawals,
            returns,
            loans
          };

          notice.className = "msg-box info";
          notice.textContent =
            "El archivo que estás cargando es un archivo JSON, lo cual te va a permitir ver su contenido estructurado y cargar los datos en la app como si los hubieras registrado en ella.";

          const sampleRows = items.length ? items : [parsed];
          const cols = Object.keys(sampleRows[0] || { dato: "" }).slice(0, 6);
          document.getElementById("impPreviewSummary").textContent =
            `Formato JSON válido (${esc(fileName)}) · Ítems: ${items.length} · Categorías: ${categories.length} · Ubicaciones: ${locations.length}`;

          document.getElementById("impPreviewHead").innerHTML =
            `<tr>${cols.map(c => `<th>${esc(c)}</th>`).join("")}</tr>`;
          document.getElementById("impPreviewBody").innerHTML = sampleRows.slice(0, 15).map(r =>
            `<tr>${cols.map(c => {
              const v = r && typeof r === "object" ? r[c] : r;
              const txtVal = typeof v === "object" && v !== null ? JSON.stringify(v) : String(v ?? "");
              return `<td>${esc(txtVal.slice(0, 60))}</td>`;
            }).join("")}</tr>`
          ).join("");

          previewSec.style.display = "block";
        } catch (err) {
          analyzedImportPayload = null;
          previewSec.style.display = "none";
          notice.className = "msg-box err";
          notice.textContent = "El contenido JSON no es válido: revisa la estructura del archivo.";
        }
      } else {
        const { headers, rows } = parseSimpleCsv(trimmed);
        if (!headers.length || !rows.length) {
          analyzedImportPayload = null;
          previewSec.style.display = "none";
          notice.className = "msg-box warn";
          notice.textContent = "No se detectaron filas o columnas en el CSV.";
          return;
        }

        const mappedItems = rows.map((r, idx) => mapCsvRowToItem(r, idx));
        analyzedImportPayload = {
          format: "CSV",
          items: mappedItems,
          categories: [],
          locations: [],
          withdrawals: [],
          returns: [],
          loans: []
        };

        notice.className = "msg-box info";
        notice.textContent =
          "El archivo que estás cargando es un archivo CSV, lo cual te va a permitir ver sus filas y columnas y cargarlas en la app como si los hubieras registrado en ella.";

        const cols = headers.slice(0, 6);
        document.getElementById("impPreviewSummary").textContent =
          `Formato CSV detectado (${esc(fileName)}) · ${rows.length} fila(s) listas para cargar en el inventario.`;

        document.getElementById("impPreviewHead").innerHTML =
          `<tr>${cols.map(c => `<th>${esc(c)}</th>`).join("")}</tr>`;
        document.getElementById("impPreviewBody").innerHTML = rows.slice(0, 15).map(r =>
          `<tr>${cols.map(c => `<td>${esc(String(r[c] ?? "").slice(0, 60))}</td>`).join("")}</tr>`
        ).join("");

        previewSec.style.display = "block";
      }
    }

    function backupThenImportData() {
      exportBackupJSON(true);
      importDataWithoutBackup();
    }

    function importDataWithoutBackup() {
      const statusMsg = document.getElementById("impStatusMsg");
      if (!analyzedImportPayload) {
        statusMsg.className = "msg-box warn";
        statusMsg.textContent = "Primero analiza un archivo o contenido.";
        return;
      }

      const mode = document.getElementById("impLoadMode").value;
      const incomingItems = analyzedImportPayload.items || [];

      if (mode === "replace") {
        state.items = incomingItems.map((it, idx) => ({
          ...it,
          id: it.id || ("imp_" + Date.now() + "_" + idx),
          qty: parseInt(it.qty, 10) || 1,
          period: it.period || CURRENT_PERIOD,
          date: it.date || CURRENT_AUTO_DATE_ISO
        }));
        if (analyzedImportPayload.categories.length) state.categories = analyzedImportPayload.categories;
        if (analyzedImportPayload.locations.length) state.locations = analyzedImportPayload.locations;
        if (analyzedImportPayload.withdrawals.length) state.withdrawals = analyzedImportPayload.withdrawals;
        if (analyzedImportPayload.returns.length) state.returns = analyzedImportPayload.returns;
        if (analyzedImportPayload.loans.length) state.loans = analyzedImportPayload.loans;
      } else {
        const map = new Map();
        state.items.forEach(it => {
          const k = `${String(it.code || "").toUpperCase()}__${it.period || ""}`;
          map.set(k, it);
        });
        incomingItems.forEach((it, idx) => {
          const code = String(it.code || `IMP${String(idx + 1).padStart(6, "0")}`).toUpperCase();
          const period = it.period || CURRENT_PERIOD;
          const k = `${code}__${period}`;
          const prev = map.get(k);
          map.set(k, {
            ...(prev || {}),
            ...it,
            id: (prev && prev.id) || it.id || ("imp_" + Date.now() + "_" + idx),
            code,
            period,
            qty: parseInt(it.qty, 10) || 1,
            date: it.date || CURRENT_AUTO_DATE_ISO
          });
        });
        state.items = Array.from(map.values());

        if (analyzedImportPayload.categories.length) {
          state.categories = Array.from(new Set([...state.categories, ...analyzedImportPayload.categories]));
        }
        if (analyzedImportPayload.locations.length) {
          state.locations = Array.from(new Set([...state.locations, ...analyzedImportPayload.locations]));
        }
        if (analyzedImportPayload.withdrawals.length) {
          state.withdrawals = [...analyzedImportPayload.withdrawals, ...state.withdrawals];
        }
        if (analyzedImportPayload.returns.length) {
          state.returns = [...analyzedImportPayload.returns, ...state.returns];
        }
        if (analyzedImportPayload.loans.length) {
          state.loans = [...analyzedImportPayload.loans, ...state.loans];
        }
      }

      saveState();
      syncSelects();
      updateCodePreview();

      statusMsg.className = "msg-box ok";
      statusMsg.textContent =
        `Datos cargados en la aplicación (${analyzedImportPayload.format}). Total en inventario: ${state.items.length} ítem(s).`;
    }

    /* ==========================================================================
       16. MODAL Y ARRANQUE AUTOMÁTICO
       ========================================================================== */
    function openConfirm(title, text, onOk) {
      document.getElementById("modalTitle").textContent = title;
      document.getElementById("modalText").textContent = text;
      pendingConfirmFn = onOk;
      document.getElementById("confirmModal").classList.add("active");
    }

    function closeModal() {
      document.getElementById("confirmModal").classList.remove("active");
      pendingConfirmFn = null;
    }

    document.getElementById("modalConfirmBtn").addEventListener("click", () => {
      if (typeof pendingConfirmFn === "function") pendingConfirmFn();
      closeModal();
    });

    (function init() {
      restoreSessionOnStart();
      applyTheme(state.theme, false);
      autoGenerateCurrentMonthIfNeeded();
      refreshCompanyLabels();
      refreshRoleUI();

      document.getElementById("regAutoDateLabel").textContent = `Fecha de registro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
      document.getElementById("retAutoDateLabel").textContent = `Fecha de retiro: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;
      document.getElementById("devAutoDateLabel").textContent = `Fecha de devolución: ${fmtDate(CURRENT_AUTO_DATE_ISO)}`;

      buildMonthYear("regMonthPicker", CURRENT_PERIOD, "");
      buildMonthYear("chkMonthPicker", CURRENT_PERIOD, "renderChecklist");
      buildMonthYear("qryMonthPicker", CURRENT_PERIOD, "renderConsultaTable");
      buildMonthYear("editMonthPicker", CURRENT_PERIOD, "renderEditList");
      buildMonthYear("retFilterMonthPicker", CURRENT_PERIOD, "renderWithdrawalsList");
      buildMonthYear("devFilterMonthPicker", CURRENT_PERIOD, "renderReturnsList");
      buildMonthYear("loanFilterMonthPicker", CURRENT_PERIOD, "renderLoansList");
      buildDayMonthYear("editDatePicker", CURRENT_AUTO_DATE_ISO);

      syncSelects();
      updateCodePreview();
      checkMonthlyBackupAlert();
    })();
  </script>
</body>
</html>
