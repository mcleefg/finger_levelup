/* ============================================================
 * v20 패치 — 계정관리 확장 (2026-08-27)
 * 기능: 사원리스트 엑셀 업로드/다운로드 · 행 추가/삭제 · 전체 리셋
 * 방식: #/admin/accounts 라우트에서 기존 화면 위에 패치 패널 장착
 * 데이터: localStorage("flu_accounts_v20") — 시뮬레이션용, 새로고침 유지
 * ============================================================ */
(function () {
  'use strict';

  var LS_KEY = 'flu_accounts_v20';
  var COLS = ['사번', '이름', '부서', '직급', '레벨', '역할', '상태'];
  var SEED = [
    { 사번: '12345602', 이름: '관리자', 부서: '인사총무팀', 직급: '매니저', 레벨: 'L3', 역할: '인사총무팀', 상태: '활성' },
    { 사번: '12345603', 이름: '정민호', 부서: '경영지원팀', 직급: '매니저', 레벨: 'L2', 역할: '—', 상태: '미발급' },
    { 사번: '12345001', 이름: '김철수', 부서: '기술연구소', 직급: '선임', 레벨: 'L2', 역할: '—', 상태: '미발급' }
  ];

  function load() {
    try {
      var raw = localStorage.getItem(LS_KEY);
      if (raw) { var v = JSON.parse(raw); if (Array.isArray(v)) return v; }
    } catch (e) {}
    return SEED.map(function (r) { return Object.assign({}, r); });
  }
  function save(rows) {
    try { localStorage.setItem(LS_KEY, JSON.stringify(rows)); } catch (e) {}
  }

  var rows = load();

  /* ---------- UI ---------- */
  var GREEN = 'hsl(185,62%,22%)';
  var PANEL_ID = 'flu-v20-accounts-panel';

  function el(tag, style, html) {
    var n = document.createElement(tag);
    if (style) n.setAttribute('style', style);
    if (html != null) n.innerHTML = html;
    return n;
  }

  function toast(msg, warn) {
    var t = el('div',
      'position:fixed;bottom:24px;left:50%;transform:translateX(-50%);z-index:99999;' +
      'background:' + (warn ? '#b45309' : GREEN) + ';color:#fff;padding:10px 22px;border-radius:10px;' +
      'font-size:14px;box-shadow:0 4px 16px rgba(0,0,0,.25);', msg);
    document.body.appendChild(t);
    setTimeout(function () { t.remove(); }, 2600);
  }

  function btn(label, bg, fg) {
    var b = el('button', 'background:' + bg + ';color:' + fg + ';border:none;border-radius:9px;' +
      'padding:9px 16px;font-size:13px;font-weight:600;cursor:pointer;');
    b.textContent = label;
    return b;
  }

  function render() {
    var panel = document.getElementById(PANEL_ID);
    if (!panel) return;
    var body = panel.querySelector('[data-flu-body]');
    body.innerHTML = '';

    /* 표 */
    var wrap = el('div', 'overflow-x:auto;');
    var table = el('table', 'width:100%;border-collapse:collapse;font-size:13px;background:#fff;');
    var thead = el('thead', '');
    var trh = el('tr', '');
    COLS.concat(['삭제']).forEach(function (c) {
      var th = el('th', 'text-align:left;padding:10px 12px;border-bottom:2px solid #e2e8e8;color:#5b6b6e;font-size:12px;white-space:nowrap;');
      th.textContent = c;
      trh.appendChild(th);
    });
    thead.appendChild(trh);
    table.appendChild(thead);

    var tbody = el('tbody', '');
    if (rows.length === 0) {
      var trE = el('tr', '');
      var tdE = el('td', 'padding:24px;text-align:center;color:#8a9698;');
      tdE.colSpan = COLS.length + 1;
      tdE.textContent = '사원 데이터가 없습니다 — [엑셀 업로드] 또는 [+ 행 추가]로 시작하세요';
      trE.appendChild(tdE);
      tbody.appendChild(trE);
    }
    rows.forEach(function (r, i) {
      var tr = el('tr', '');
      COLS.forEach(function (c) {
        var td = el('td', 'padding:8px 12px;border-bottom:1px solid #eef2f2;white-space:nowrap;');
        td.textContent = r[c] != null ? String(r[c]) : '';
        td.contentEditable = 'true';
        td.style.outline = 'none';
        td.addEventListener('blur', function () {
          rows[i][c] = td.textContent.trim();
          save(rows);
        });
        tr.appendChild(td);
      });
      var tdDel = el('td', 'padding:8px 12px;border-bottom:1px solid #eef2f2;');
      var bDel = btn('삭제', '#fee2e2', '#b91c1c');
      bDel.style.padding = '5px 12px';
      bDel.addEventListener('click', function () {
        if (!confirm('[' + (r.이름 || '(이름 없음)') + ' · ' + (r.사번 || '사번 없음') + '] 행을 삭제할까요?')) return;
        rows.splice(i, 1);
        save(rows);
        render();
        toast('1건 삭제됨 (총 ' + rows.length + '명)');
      });
      tdDel.appendChild(bDel);
      tr.appendChild(tdDel);
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    wrap.appendChild(table);
    body.appendChild(wrap);

    var cnt = panel.querySelector('[data-flu-count]');
    cnt.textContent = '전체 ' + rows.length + '명';
  }

  /* ---------- 엑셀 ---------- */
  function download() {
    if (typeof XLSX === 'undefined') { toast('엑셀 라이브러리 로드 실패', true); return; }
    var ws = XLSX.utils.json_to_sheet(rows, { header: COLS });
    ws['!cols'] = COLS.map(function () { return { wch: 14 }; });
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '사원리스트');
    var d = new Date();
    var name = '사원리스트_' + d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0') + '.xlsx';
    XLSX.writeFile(wb, name);
    toast('엑셀 다운로드 완료 — ' + name);
  }

  function upload(file) {
    if (typeof XLSX === 'undefined') { toast('엑셀 라이브러리 로드 실패', true); return; }
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
        var ws = wb.Sheets[wb.SheetNames[0]];
        var json = XLSX.utils.sheet_to_json(ws, { defval: '' });
        if (!json.length) { toast('시트에 데이터가 없습니다', true); return; }
        /* 열 이름 유연 매칭: 공백 제거 후 비교 */
        var mapped = json.map(function (row) {
          var out = {};
          COLS.forEach(function (c) { out[c] = ''; });
          Object.keys(row).forEach(function (k) {
            var key = k.replace(/\s/g, '');
            COLS.forEach(function (c) {
              if (key === c || key.indexOf(c) === 0) out[c] = String(row[k]).trim();
            });
          });
          return out;
        });
        var valid = mapped.filter(function (r) { return r.사번 || r.이름; });
        if (!valid.length) { toast('사번/이름 열을 찾지 못했습니다 — 첫 행이 제목(사번·이름·부서…)인지 확인하세요', true); return; }
        if (!confirm('업로드한 ' + valid.length + '명으로 현재 리스트(' + rows.length + '명)를 교체할까요?')) return;
        rows = valid;
        save(rows);
        render();
        toast('업로드 완료 — ' + valid.length + '명 반영');
      } catch (err) {
        toast('파일을 읽지 못했습니다: ' + err.message, true);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  /* ---------- 패널 장착 ---------- */
  function mount() {
    var main = document.querySelector('main');
    if (!main || document.getElementById(PANEL_ID)) return;

    var panel = el('section', 'background:#fff;border-radius:16px;box-shadow:0 2px 12px rgba(0,0,0,.06);' +
      'padding:20px 24px;margin:0 0 16px 0;font-family:inherit;');
    panel.id = PANEL_ID;

    var head = el('div', 'display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px;margin-bottom:14px;');
    head.appendChild(el('div', '',
      '<div style="font-size:16px;font-weight:700;color:' + GREEN + ';">사원 리스트 관리 <span style="font-size:11px;background:' + GREEN + ';color:#fff;border-radius:999px;padding:2px 8px;vertical-align:2px;">v20 신규</span></div>' +
      '<div style="font-size:12px;color:#8a9698;margin-top:3px;">엑셀 업로드/다운로드 · 셀 클릭 시 바로 수정 · 시뮬레이션 데이터는 이 브라우저에만 저장됩니다</div>'));
    var cnt = el('div', 'font-size:13px;color:#5b6b6e;font-weight:600;');
    cnt.setAttribute('data-flu-count', '');
    head.appendChild(cnt);
    panel.appendChild(head);

    var bar = el('div', 'display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;');

    var fileInput = el('input', 'display:none;');
    fileInput.type = 'file';
    fileInput.accept = '.xlsx,.xls,.csv';
    fileInput.addEventListener('change', function () {
      if (fileInput.files[0]) upload(fileInput.files[0]);
      fileInput.value = '';
    });
    panel.appendChild(fileInput);

    var bUp = btn('📤 엑셀 업로드', GREEN, '#fff');
    bUp.addEventListener('click', function () { fileInput.click(); });
    var bDown = btn('📥 엑셀 다운로드', GREEN, '#fff');
    bDown.addEventListener('click', download);
    var bAdd = btn('＋ 행 추가', '#eef2f2', GREEN);
    bAdd.addEventListener('click', function () {
      rows.push({ 사번: '', 이름: '', 부서: '', 직급: '', 레벨: '', 역할: '—', 상태: '미발급' });
      save(rows);
      render();
      toast('빈 행 추가 — 셀을 클릭해 입력하세요');
    });
    var bReset = btn('🗑 전체 리셋', '#fee2e2', '#b91c1c');
    bReset.addEventListener('click', function () {
      if (!confirm('전체 ' + rows.length + '명을 삭제하고 초기 예시 3명으로 되돌립니다.\n계속할까요?')) return;
      rows = SEED.map(function (r) { return Object.assign({}, r); });
      save(rows);
      render();
      toast('전체 리셋 완료 — 예시 3명으로 복원');
    });

    bar.appendChild(bUp); bar.appendChild(bDown); bar.appendChild(bAdd); bar.appendChild(bReset);
    panel.appendChild(bar);

    var body = el('div', '');
    body.setAttribute('data-flu-body', '');
    panel.appendChild(body);

    main.insertBefore(panel, main.firstChild);
    render();
  }

  function tick() {
    var onRoute = (location.hash || '').indexOf('/admin/accounts') !== -1;
    var mounted = !!document.getElementById(PANEL_ID);
    if (onRoute && !mounted) mount();
    if (!onRoute && mounted) document.getElementById(PANEL_ID).remove();
  }

  setInterval(tick, 400); /* React 재렌더로 패널이 지워져도 자동 복구 */
  window.addEventListener('hashchange', tick);
  tick();
})();
