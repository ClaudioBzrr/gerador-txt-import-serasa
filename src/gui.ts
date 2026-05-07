import * as os from "os";
import * as path from "path";
import * as fs from "fs";
import { readSpreadsheet } from "./reader";
import { buildHeaderLine, buildDetailLine, buildTrailerLine } from "./builder";
import { generateTemplateBuffer } from "./create-template";
import type { SpreadsheetRow } from "./types";

const HTML = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Importador SERASA</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

    :root {
      --bg: #09090b;
      --surface: #111113;
      --surface-2: #18181b;
      --border: #27272a;
      --border-focus: #3b82f6;
      --text: #fafafa;
      --muted: #71717a;
      --muted-2: #a1a1aa;
      --accent: #3b82f6;
      --accent-hover: #2563eb;
      --accent-dim: rgba(59,130,246,0.12);
      --purple: #8b5cf6;
      --purple-dim: rgba(139,92,246,0.12);
      --success: #22c55e;
      --success-dim: rgba(34,197,94,0.12);
      --error: #ef4444;
      --error-dim: rgba(239,68,68,0.12);
      --warn: #f59e0b;
    }

    html, body { height: 100%; }

    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
      background: var(--bg);
      color: var(--text);
      display: flex;
      flex-direction: column;
      min-height: 100vh;
      -webkit-font-smoothing: antialiased;
    }

    /* ── Header ─────────────────────────────────────────────── */
    .header {
      height: 56px;
      padding: 0 28px;
      display: flex;
      align-items: center;
      gap: 12px;
      border-bottom: 1px solid var(--border);
      background: rgba(17,17,19,0.9);
      backdrop-filter: blur(12px);
      position: sticky;
      top: 0;
      z-index: 10;
    }
    .logo {
      width: 30px; height: 30px;
      background: linear-gradient(135deg, #3b82f6 0%, #6366f1 100%);
      border-radius: 8px;
      display: flex; align-items: center; justify-content: center;
      flex-shrink: 0;
    }
    .logo svg { width: 16px; height: 16px; stroke: #fff; }
    .header-title { font-size: 14px; font-weight: 600; letter-spacing: -0.2px; }
    .header-badge {
      font-size: 10px; font-weight: 600;
      padding: 2px 7px;
      background: var(--accent-dim);
      color: var(--accent);
      border: 1px solid rgba(59,130,246,0.25);
      border-radius: 999px;
      letter-spacing: 0.3px;
    }
    .header-spacer { flex: 1; }
    .header-status {
      display: flex; align-items: center; gap: 6px;
      font-size: 12px; color: var(--muted-2);
    }
    .status-dot {
      width: 7px; height: 7px;
      border-radius: 50%;
      background: var(--success);
      box-shadow: 0 0 6px var(--success);
      animation: pulse 2s ease-in-out infinite;
      transition: background 0.3s, box-shadow 0.3s;
    }
    .status-dot.offline {
      background: var(--error);
      box-shadow: 0 0 6px var(--error);
      animation: none;
    }
    @keyframes pulse {
      0%, 100% { opacity: 1; }
      50% { opacity: 0.4; }
    }

    /* ── Main layout ─────────────────────────────────────────── */
    .main {
      flex: 1;
      padding: 36px 28px 48px;
      max-width: 1000px;
      margin: 0 auto;
      width: 100%;
    }
    .page-heading {
      margin-bottom: 28px;
    }
    .page-title {
      font-size: 22px; font-weight: 700;
      letter-spacing: -0.5px;
      line-height: 1.2;
      margin-bottom: 6px;
    }
    .page-sub {
      font-size: 13px; color: var(--muted-2);
      line-height: 1.5;
    }

    /* ── Grid ───────────────────────────────────────────────── */
    .grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 16px;
      margin-bottom: 16px;
    }
    @media (max-width: 680px) { .grid { grid-template-columns: 1fr; } }

    /* ── Card ───────────────────────────────────────────────── */
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 24px;
      display: flex;
      flex-direction: column;
      gap: 18px;
    }
    .card-icon {
      width: 38px; height: 38px;
      border-radius: 10px;
      display: flex; align-items: center; justify-content: center;
    }
    .card-icon.blue { background: var(--accent-dim); color: var(--accent); }
    .card-icon.purple { background: var(--purple-dim); color: var(--purple); }
    .card-title { font-size: 15px; font-weight: 600; letter-spacing: -0.2px; margin-top: 2px; }
    .card-desc { font-size: 12.5px; color: var(--muted-2); line-height: 1.65; margin-top: 2px; }

    .feature-list {
      display: flex; flex-direction: column; gap: 7px;
    }
    .feature-item {
      display: flex; align-items: center; gap: 9px;
      font-size: 12.5px; color: var(--muted-2);
    }
    .feature-item svg { flex-shrink: 0; }

    /* ── Drop zone ───────────────────────────────────────────── */
    .drop-zone {
      border: 1.5px dashed var(--border);
      border-radius: 12px;
      padding: 26px 18px;
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 8px;
      cursor: pointer;
      transition: border-color 0.2s, background 0.2s;
      text-align: center;
      user-select: none;
    }
    .drop-zone:hover { border-color: var(--accent); background: var(--accent-dim); }
    .drop-zone.drag-over { border-color: var(--accent); background: var(--accent-dim); border-style: solid; }
    .drop-zone.has-file { border-style: solid; border-color: rgba(59,130,246,0.4); background: rgba(59,130,246,0.06); }
    .dz-icon { color: var(--muted); transition: color 0.2s; }
    .drop-zone.has-file .dz-icon { color: var(--accent); }
    .dz-label { font-size: 13px; color: var(--muted-2); }
    .dz-hint { font-size: 11.5px; color: var(--muted); }
    .dz-filename { font-size: 13px; font-weight: 500; color: var(--text); word-break: break-all; }

    /* ── Buttons ────────────────────────────────────────────── */
    .btn {
      display: inline-flex; align-items: center; justify-content: center;
      gap: 7px;
      padding: 9px 16px;
      border-radius: 9px;
      font-size: 13px; font-weight: 500; font-family: inherit;
      cursor: pointer; border: none;
      transition: background 0.15s, transform 0.1s, opacity 0.15s;
      white-space: nowrap;
      line-height: 1;
    }
    .btn:active:not(:disabled) { transform: scale(0.97); }
    .btn-full { width: 100%; }
    .btn-primary { background: var(--accent); color: #fff; }
    .btn-primary:hover:not(:disabled) { background: var(--accent-hover); }
    .btn-primary:disabled { background: #1a2f52; color: #3d6296; cursor: not-allowed; }
    .btn-outline {
      background: transparent; color: var(--text);
      border: 1px solid var(--border);
    }
    .btn-outline:hover:not(:disabled) { background: var(--surface-2); border-color: #3f3f46; }
    .btn-outline:disabled { opacity: 0.4; cursor: not-allowed; }

    /* ── Spinner ─────────────────────────────────────────────── */
    .spinner {
      width: 14px; height: 14px;
      border: 2px solid rgba(255,255,255,0.25);
      border-top-color: #fff;
      border-radius: 50%;
      animation: spin 0.55s linear infinite;
      flex-shrink: 0;
    }
    @keyframes spin { to { transform: rotate(360deg); } }

    /* ── Log section ─────────────────────────────────────────── */
    .log-section {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 16px;
      overflow: hidden;
    }
    .log-header {
      padding: 12px 20px;
      border-bottom: 1px solid var(--border);
      display: flex; align-items: center; justify-content: space-between;
    }
    .log-header-title {
      font-size: 11px; font-weight: 600; color: var(--muted);
      text-transform: uppercase; letter-spacing: 0.7px;
    }
    .log-btn-clear {
      font-size: 12px; color: var(--muted);
      background: none; border: none; cursor: pointer;
      font-family: inherit; padding: 3px 8px; border-radius: 6px;
      transition: background 0.15s, color 0.15s;
    }
    .log-btn-clear:hover { background: var(--surface-2); color: var(--text); }
    .log-body {
      padding: 14px 20px;
      min-height: 110px; max-height: 240px;
      overflow-y: auto;
      font-family: 'JetBrains Mono', 'Cascadia Code', 'Fira Code', 'Consolas', monospace;
      font-size: 12px; line-height: 1.75;
      scroll-behavior: smooth;
    }
    .log-entry { display: flex; gap: 12px; }
    .log-time { color: #3f3f46; flex-shrink: 0; }
    .log-info { color: var(--muted-2); }
    .log-success { color: var(--success); }
    .log-error { color: var(--error); }
    .log-warn { color: var(--warn); }
    .log-empty { color: var(--muted); font-size: 12px; }

    /* ── Toasts ──────────────────────────────────────────────── */
    .toast-container {
      position: fixed; bottom: 20px; right: 20px;
      display: flex; flex-direction: column; gap: 8px;
      z-index: 100; pointer-events: none;
    }
    .toast {
      padding: 11px 16px;
      border-radius: 10px;
      font-size: 13px; font-weight: 500;
      display: flex; align-items: center; gap: 9px;
      animation: toast-in 0.25s ease;
      pointer-events: all;
      max-width: 320px;
    }
    .toast svg { flex-shrink: 0; }
    .toast.success { background: #14532d; color: #86efac; border: 1px solid #166534; }
    .toast.error { background: #450a0a; color: #fca5a5; border: 1px solid #991b1b; }
    @keyframes toast-in {
      from { transform: translateY(12px) scale(0.97); opacity: 0; }
      to { transform: translateY(0) scale(1); opacity: 1; }
    }

    /* ── Separator ───────────────────────────────────────────── */
    .sep { width: 100%; height: 1px; background: var(--border); }
  </style>
</head>
<body>

  <header class="header">
    <div class="logo">
      <svg viewBox="0 0 24 24" fill="none" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
        <polyline points="14 2 14 8 20 8"/>
        <line x1="12" y1="18" x2="12" y2="12"/>
        <line x1="9" y1="15" x2="15" y2="15"/>
      </svg>
    </div>
    <span class="header-title">Importador SERASA</span>
    <span class="header-badge">REMESSA</span>
    <div class="header-spacer"></div>
    <div class="header-status">
      <div class="status-dot" id="statusDot"></div>
      <span id="statusLabel">Servidor ativo</span>
    </div>
  </header>

  <main class="main">
    <div class="page-heading">
      <h1 class="page-title">Central de operações</h1>
      <p class="page-sub">Gere o arquivo de remessa no formato SERASA a partir de uma planilha Excel preenchida.</p>
    </div>

    <div class="grid">

      <!-- Card Template -->
      <div class="card">
        <div>
          <div class="card-icon blue">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
              <polyline points="14 2 14 8 20 8"/>
              <line x1="16" y1="13" x2="8" y2="13"/>
              <line x1="16" y1="17" x2="8" y2="17"/>
            </svg>
          </div>
          <div class="card-title" style="margin-top:10px;">Planilha Modelo</div>
          <div class="card-desc">Baixe a planilha Excel com as abas <strong>Config</strong> e <strong>Dados</strong> já formatadas e com linha de exemplo.</div>
        </div>

        <div class="feature-list">
          <div class="feature-item">
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="#22c55e" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
            Aba Config com dados do credor
          </div>
          <div class="feature-item">
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="#22c55e" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
            Aba Dados com exemplo preenchido
          </div>
          <div class="feature-item">
            <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="#22c55e" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
            Tabelas de Natureza e Motivo Baixa
          </div>
        </div>

        <div class="sep"></div>

        <button id="btnTemplate" class="btn btn-outline btn-full" onclick="downloadTemplate()">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
            <polyline points="7 10 12 15 17 10"/>
            <line x1="12" y1="15" x2="12" y2="3"/>
          </svg>
          Baixar Template
        </button>
      </div>

      <!-- Card Converter -->
      <div class="card">
        <div>
          <div class="card-icon purple">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
              <polyline points="16 3 21 3 21 8"/>
              <line x1="4" y1="20" x2="21" y2="3"/>
              <polyline points="21 16 21 21 16 21"/>
              <line x1="15" y1="15" x2="21" y2="21"/>
            </svg>
          </div>
          <div class="card-title" style="margin-top:10px;">Converter para TXT</div>
          <div class="card-desc">Selecione a planilha preenchida e gere o arquivo de remessa SERASA com encoding correto.</div>
        </div>

        <div
          id="dropZone"
          class="drop-zone"
          onclick="selectFile()"
          ondragover="handleDragOver(event)"
          ondragleave="handleDragLeave(event)"
          ondrop="handleDrop(event)"
        >
          <div class="dz-icon" id="dzIcon">
            <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
              <polyline points="17 8 12 3 7 8"/>
              <line x1="12" y1="3" x2="12" y2="15"/>
            </svg>
          </div>
          <span id="dzLabel" class="dz-label">Clique ou arraste o arquivo <strong>.xlsx</strong></span>
          <span class="dz-hint" id="dzHint">Somente arquivos Excel gerados pelo template</span>
          <span id="dzFilename" class="dz-filename" style="display:none"></span>
        </div>

        <input type="file" id="fileInput" accept=".xlsx" style="display:none" onchange="handleInputChange(event)">

        <button id="btnConvert" class="btn btn-primary btn-full" onclick="convert()" disabled>
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <path d="M5 12h14"/><path d="m12 5 7 7-7 7"/>
          </svg>
          Gerar TXT
        </button>
      </div>

    </div><!-- /grid -->

    <!-- Log -->
    <div class="log-section">
      <div class="log-header">
        <span class="log-header-title">Log de operações</span>
        <button class="log-btn-clear" onclick="clearLog()">Limpar</button>
      </div>
      <div class="log-body" id="logBody">
        <span class="log-empty">Nenhuma operação realizada ainda.</span>
      </div>
    </div>

  </main>

  <div class="toast-container" id="toasts"></div>

  <script>
    var selectedFile = null;

    /* ── Server health check ── */
    (function startHealthCheck() {
      var dot = document.getElementById('statusDot');
      var label = document.getElementById('statusLabel');
      var wasOffline = false;

      async function check() {
        try {
          var res = await fetch('/api/health', { cache: 'no-store' });
          if (!res.ok) throw new Error();
          if (wasOffline) {
            dot.classList.remove('offline');
            label.textContent = 'Servidor ativo';
            wasOffline = false;
          }
        } catch (_) {
          if (!wasOffline) {
            dot.classList.add('offline');
            label.textContent = 'Servidor encerrado';
            wasOffline = true;
          }
        }
      }

      setInterval(check, 3000);
    })();

    function now() {
      var d = new Date();
      var h = String(d.getHours()).padStart(2,'0');
      var m = String(d.getMinutes()).padStart(2,'0');
      var s = String(d.getSeconds()).padStart(2,'0');
      return h + ':' + m + ':' + s;
    }

    function log(msg, type) {
      type = type || 'info';
      var body = document.getElementById('logBody');
      var empty = body.querySelector('.log-empty');
      if (empty) empty.remove();
      var entry = document.createElement('div');
      entry.className = 'log-entry';
      entry.innerHTML = '<span class="log-time">' + now() + '</span><span class="log-' + type + '">' + msg + '</span>';
      body.appendChild(entry);
      body.scrollTop = body.scrollHeight;
    }

    function clearLog() {
      var body = document.getElementById('logBody');
      body.innerHTML = '<span class="log-empty">Nenhuma operação realizada ainda.</span>';
    }

    function toast(msg, type) {
      type = type || 'success';
      var icon = type === 'success'
        ? '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>'
        : '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>';
      var c = document.getElementById('toasts');
      var t = document.createElement('div');
      t.className = 'toast ' + type;
      t.innerHTML = icon + msg;
      c.appendChild(t);
      setTimeout(function(){ t.remove(); }, 4200);
    }

    function setLoading(btnId, loading, originalHTML) {
      var btn = document.getElementById(btnId);
      if (loading) {
        btn._orig = btn.innerHTML;
        btn.innerHTML = '<div class="spinner"></div> Aguarde...';
        btn.disabled = true;
      } else {
        btn.innerHTML = originalHTML || btn._orig || btn.innerHTML;
        btn.disabled = false;
      }
    }

    /* ── Template download ── */
    async function downloadTemplate() {
      setLoading('btnTemplate', true);
      log('Gerando planilha template...', 'info');
      try {
        var res = await fetch('/api/template');
        if (!res.ok) throw new Error('Falha ao gerar o template');
        var blob = await res.blob();
        await saveBlob(blob, 'template_serasa.xlsx');
        log('Template gerado com sucesso.', 'success');
        toast('Template baixado com sucesso!');
      } catch(e) {
        log('Erro ao gerar template: ' + e.message, 'error');
        toast(e.message, 'error');
      } finally {
        setLoading('btnTemplate', false);
      }
    }

    /* ── File selection ── */
    async function selectFile() {
      if (window.showOpenFilePicker) {
        try {
          var handles = await window.showOpenFilePicker({
            types: [{ description: 'Planilha Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }],
            multiple: false
          });
          var file = await handles[0].getFile();
          applyFile(file);
          return;
        } catch(e) {
          if (e.name === 'AbortError') return;
        }
      }
      document.getElementById('fileInput').click();
    }

    function handleInputChange(e) {
      var f = e.target.files[0];
      if (f) applyFile(f);
    }

    function applyFile(file) {
      selectedFile = file;
      var zone = document.getElementById('dropZone');
      zone.classList.add('has-file');
      document.getElementById('dzLabel').style.display = 'none';
      document.getElementById('dzHint').style.display = 'none';
      var fn = document.getElementById('dzFilename');
      fn.textContent = file.name;
      fn.style.display = '';
      document.getElementById('btnConvert').disabled = false;
      log('Arquivo selecionado: ' + file.name, 'info');
    }

    /* ── Drag & drop ── */
    function handleDragOver(e) {
      e.preventDefault();
      document.getElementById('dropZone').classList.add('drag-over');
    }
    function handleDragLeave() {
      document.getElementById('dropZone').classList.remove('drag-over');
    }
    function handleDrop(e) {
      e.preventDefault();
      document.getElementById('dropZone').classList.remove('drag-over');
      var f = e.dataTransfer.files[0];
      if (f && f.name.toLowerCase().endsWith('.xlsx')) {
        applyFile(f);
      } else {
        toast('Selecione um arquivo .xlsx', 'error');
      }
    }

    /* ── Convert ── */
    async function convert() {
      if (!selectedFile) return;
      var origHTML = document.getElementById('btnConvert').innerHTML;
      setLoading('btnConvert', true);
      log('Iniciando conversão de "' + selectedFile.name + '"...', 'info');
      try {
        var form = new FormData();
        form.append('file', selectedFile);
        var res = await fetch('/api/convert', { method: 'POST', body: form });
        if (!res.ok) {
          var body = await res.json();
          throw new Error(body.error || 'Erro desconhecido');
        }
        var count = res.headers.get('X-Record-Count') || '?';
        var blob = await res.blob();
        var base = selectedFile.name.replace(/\.[^.]+$/, '');
        await saveBlob(blob, base + '_remessa_serasa.txt');
        log('Conversão concluída — ' + count + ' registro(s) processado(s).', 'success');
        toast(count + ' registro(s) convertido(s) com sucesso!');
      } catch(e) {
        log('Erro na conversão: ' + e.message, 'error');
        toast('Erro: ' + e.message, 'error');
      } finally {
        setLoading('btnConvert', false, origHTML);
        document.getElementById('btnConvert').disabled = !selectedFile;
      }
    }

    /* ── Save blob (native picker with fallback) ── */
    async function saveBlob(blob, name) {
      if (window.showSaveFilePicker) {
        var ext = name.split('.').pop().toLowerCase();
        var mimes = { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', txt: 'text/plain' };
        try {
          var handle = await window.showSaveFilePicker({
            suggestedName: name,
            types: [{ description: 'Arquivo', accept: { [mimes[ext] || 'application/octet-stream']: ['.' + ext] } }]
          });
          var w = await handle.createWritable();
          await w.write(blob);
          await w.close();
          return;
        } catch(e) {
          if (e.name === 'AbortError') return;
        }
      }
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = name; a.click();
      setTimeout(function(){ URL.revokeObjectURL(url); }, 1000);
    }
  </script>

</body>
</html>`;

export async function startGUI(): Promise<void> {
    const server = Bun.serve({
        port: 0, // random available port
        async fetch(req: Request): Promise<Response> {
            const url = new URL(req.url);

            if (url.pathname === "/") {
                return new Response(HTML, {
                    headers: { "Content-Type": "text/html; charset=utf-8" },
                });
            }

            if (url.pathname === "/api/health") {
                return new Response("ok", { headers: { "Content-Type": "text/plain" } });
            }

            if (url.pathname === "/api/template" && req.method === "GET") {
                try {
                    const buffer = generateTemplateBuffer();
                    return new Response(buffer, {
                        headers: {
                            "Content-Type":
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            "Content-Disposition":
                                'attachment; filename="template_serasa.xlsx"',
                        },
                    });
                } catch (err) {
                    return new Response(
                        JSON.stringify({ error: (err as Error).message }),
                        {
                            status: 500,
                            headers: { "Content-Type": "application/json" },
                        }
                    );
                }
            }

            if (url.pathname === "/api/convert" && req.method === "POST") {
                let tmpPath: string | null = null;
                try {
                    const formData = await req.formData();
                    const file = formData.get("file") as File | null;
                    if (!file) {
                        return new Response(
                            JSON.stringify({ error: "Nenhum arquivo enviado." }),
                            {
                                status: 400,
                                headers: { "Content-Type": "application/json" },
                            }
                        );
                    }

                    const arrayBuf = await file.arrayBuffer();
                    tmpPath = path.join(
                        os.tmpdir(),
                        "serasa_" + Date.now() + ".xlsx"
                    );
                    fs.writeFileSync(tmpPath, Buffer.from(arrayBuf));

                    const { config, rows } = readSpreadsheet(tmpPath);

                    if (rows.length === 0) {
                        return new Response(
                            JSON.stringify({
                                error: "Nenhuma linha de dados encontrada na planilha.",
                            }),
                            {
                                status: 400,
                                headers: { "Content-Type": "application/json" },
                            }
                        );
                    }

                    const lines: string[] = [];
                    lines.push(buildHeaderLine(config, 1));
                    for (let i = 0; i < rows.length; i++) {
                        lines.push(buildDetailLine(rows[i] as SpreadsheetRow, i + 2));
                    }
                    lines.push(buildTrailerLine(rows.length + 2));

                    const output = lines.join("\r\n") + "\r\n";
                    const outBuffer = Buffer.from(output, "latin1");

                    return new Response(outBuffer, {
                        headers: {
                            "Content-Type": "application/octet-stream",
                            "Content-Disposition":
                                'attachment; filename="remessa_serasa.txt"',
                            "X-Record-Count": String(rows.length),
                        },
                    });
                } catch (err) {
                    return new Response(
                        JSON.stringify({ error: (err as Error).message }),
                        {
                            status: 500,
                            headers: { "Content-Type": "application/json" },
                        }
                    );
                } finally {
                    if (tmpPath && fs.existsSync(tmpPath)) {
                        fs.unlinkSync(tmpPath);
                    }
                }
            }

            return new Response("Not Found", { status: 404 });
        },
    });

    const url = `http://localhost:${server.port}`;
    console.log("\n  Importador SERASA — Interface Gráfica");
    console.log("  ─────────────────────────────────────");
    console.log("  URL: " + url);
    console.log("  Pressione Ctrl+C para encerrar.\n");

    // Open the default browser on Windows
    Bun.spawn(["cmd", "/c", "start", "", url], { stdout: "ignore", stderr: "ignore" });
}
