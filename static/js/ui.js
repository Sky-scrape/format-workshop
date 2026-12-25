/* 格式工坊公共交互模块：统一确认弹窗、可搜索期刊选择器、真实阶段进度轮询、拖拽上传 */
(function () {
  'use strict';

  /* 1. 统一确认弹窗（替代原生 confirm） */
  window.showConfirm = function (opts) {
    var dlg = document.getElementById('confirmDialog');
    if (!dlg) {
      return Promise.resolve(window.confirm((opts && opts.body) || '确定继续吗？'));
    }
    var titleEl = document.getElementById('confirmTitle');
    var bodyEl = document.getElementById('confirmBody');
    var okBtn = document.getElementById('confirmOk');
    var cancelBtn = document.getElementById('confirmCancel');
    titleEl.textContent = (opts && opts.title) || '请确认';
    bodyEl.textContent = (opts && opts.body) || '';
    okBtn.textContent = (opts && opts.okText) || '确定';
    cancelBtn.textContent = (opts && opts.cancelText) || '取消';
    okBtn.classList.toggle('btn-danger', !!(opts && opts.danger));

    return new Promise(function (resolve) {
      var settled = false;
      function finish(val) {
        if (settled) return;
        settled = true;
        cleanup();
        if (dlg.open) dlg.close();
        resolve(val);
      }
      function onOk() { finish(true); }
      function onCancel() { finish(false); }
      function onDialogClose() { finish(false); }
      function cleanup() {
        okBtn.removeEventListener('click', onOk);
        cancelBtn.removeEventListener('click', onCancel);
        dlg.removeEventListener('close', onDialogClose);
      }
      okBtn.addEventListener('click', onOk);
      cancelBtn.addEventListener('click', onCancel);
      dlg.addEventListener('close', onDialogClose);
      dlg.showModal();
    });
  };

  /* 自动接管所有 data-confirm 表单提交 */
  document.addEventListener('submit', function (e) {
    var form = e.target;
    if (!form || !form.dataset || !form.dataset.confirm) return;
    if (form.dataset.confirmPassed === '1') {
      delete form.dataset.confirmPassed;
      return;
    }
    e.preventDefault();
    var submitter = e.submitter || null;
    window.showConfirm({
      title: form.dataset.confirmTitle || '请确认操作',
      body: form.dataset.confirm,
      okText: form.dataset.confirmOk || '确认',
      danger: form.dataset.confirmDanger !== '0'
    }).then(function (ok) {
      if (!ok) return;
      form.dataset.confirmPassed = '1';
      if (submitter && typeof form.requestSubmit === 'function') {
        form.requestSubmit(submitter);
      } else {
        form.submit();
      }
    });
  });

  /* 2. 可搜索/语言筛选期刊选择器（升级任意 <select class="js-jpicker">） */
  window.initJpickerSelect = function (sel) {
    if (!sel || sel.dataset.jpickerInited) return;
    sel.dataset.jpickerInited = '1';

    var options = Array.prototype.slice.call(sel.options).map(function (o) {
      var text = (o.textContent || '').trim();
      var lang = o.dataset.lang || (/[\u4e00-\u9fff]/.test(text) ? 'zh' : 'en');
      return {
        value: o.value,
        label: text,
        en: o.dataset.en || '',
        lang: lang,
        search: (o.value + ' ' + text + ' ' + (o.dataset.en || '')).toLowerCase()
      };
    });

    var wrap = document.createElement('div');
    wrap.className = 'jp-inline';

    var trigger = document.createElement('button');
    trigger.type = 'button';
    trigger.className = 'jp-inline-btn';
    trigger.setAttribute('aria-haspopup', 'listbox');
    trigger.setAttribute('aria-expanded', 'false');

    var labelSpan = document.createElement('span');
    labelSpan.className = 'jp-inline-val';
    var caret = document.createElement('span');
    caret.className = 'jp-inline-caret';
    caret.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" width="15" height="15"><path d="m6 9 6 6 6-6"/></svg>';
    trigger.appendChild(labelSpan);
    trigger.appendChild(caret);

    var pop = document.createElement('div');
    pop.className = 'jp-inline-pop';
    pop.hidden = true;

    var tools = document.createElement('div');
    tools.className = 'jp-inline-tools';
    var searchInput = document.createElement('input');
    searchInput.type = 'search';
    searchInput.className = 'jp-inline-search';
    searchInput.placeholder = '搜刊名、英文名或代号…';
    tools.appendChild(searchInput);

    var filters = document.createElement('div');
    filters.className = 'jp-inline-filters';
    var langMode = 'all';
    [['all', '全部'], ['zh', '中文'], ['en', '英文']].forEach(function (pair) {
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'filter-btn' + (pair[0] === 'all' ? ' on' : '');
      b.textContent = pair[1];
      b.addEventListener('click', function () {
        langMode = pair[0];
        filters.querySelectorAll('.filter-btn').forEach(function (x) {
          x.classList.toggle('on', x === b);
        });
        renderList();
      });
      filters.appendChild(b);
    });
    tools.appendChild(filters);

    var list = document.createElement('div');
    list.className = 'jp-inline-list';
    list.setAttribute('role', 'listbox');

    pop.appendChild(tools);
    pop.appendChild(list);

    sel.parentNode.insertBefore(wrap, sel);
    wrap.appendChild(sel);
    sel.classList.add('sr-only-select');
    wrap.appendChild(trigger);
    wrap.appendChild(pop);

    function syncLabel() {
      var cur = options.find(function (o) { return o.value === sel.value; }) || options[0];
      labelSpan.textContent = cur ? cur.label : '请选择期刊';
    }

    function renderList() {
      var q = searchInput.value.trim().toLowerCase();
      list.innerHTML = '';
      var shown = 0;
      options.forEach(function (o) {
        if (langMode !== 'all' && o.lang !== langMode) return;
        if (q && o.search.indexOf(q) === -1) return;
        shown++;
        var item = document.createElement('button');
        item.type = 'button';
        item.className = 'jp-inline-opt' + (o.value === sel.value ? ' sel' : '');
        item.setAttribute('role', 'option');
        item.innerHTML = '<strong></strong>' + (o.en ? '<small></small>' : '');
        item.querySelector('strong').textContent = o.label;
        if (o.en) item.querySelector('small').textContent = o.en;
        item.addEventListener('click', function () {
          sel.value = o.value;
          sel.dispatchEvent(new Event('change', { bubbles: true }));
          syncLabel();
          closePop();
        });
        list.appendChild(item);
      });
      if (!shown) {
        var empty = document.createElement('div');
        empty.className = 'jp-inline-empty';
        empty.textContent = '没有匹配的期刊';
        list.appendChild(empty);
      }
    }

    function openPop() {
      pop.hidden = false;
      trigger.setAttribute('aria-expanded', 'true');
      renderList();
      setTimeout(function () { searchInput.focus(); }, 0);
    }
    function closePop() {
      pop.hidden = true;
      trigger.setAttribute('aria-expanded', 'false');
    }

    trigger.addEventListener('click', function (e) {
      e.stopPropagation();
      if (pop.hidden) openPop(); else closePop();
    });
    searchInput.addEventListener('input', renderList);
    pop.addEventListener('click', function (e) { e.stopPropagation(); });
    document.addEventListener('click', function () { if (!pop.hidden) closePop(); });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && !pop.hidden) closePop(); });
    sel.addEventListener('change', syncLabel);
    syncLabel();
  };

  document.addEventListener('DOMContentLoaded', function () {
    document.querySelectorAll('select.js-jpicker').forEach(window.initJpickerSelect);
  });

  /* 3. 真实后端阶段进度轮询（不造假百分比，只报真实后端阶段） */
  window.startProgressPoll = function (token, stageEl) {
    if (!token || !stageEl) return function () {};
    var stopped = false;
    var timer = null;
    function tick() {
      if (stopped) return;
      fetch('/api/progress/' + encodeURIComponent(token), { cache: 'no-store' })
        .then(function (r) { return r.ok ? r.json() : null; })
        .then(function (d) {
          if (stopped || !d) return;
          if (d.label) {
            stageEl.textContent = d.step ? ('阶段 ' + d.step + ' · ' + d.label) : d.label;
            stageEl.hidden = false;
          }
          if (!d.done) {
            timer = setTimeout(tick, 550);
          }
        })
        .catch(function () {
          if (!stopped) timer = setTimeout(tick, 900);
        });
    }
    timer = setTimeout(tick, 350);
    return function () {
      stopped = true;
      if (timer) clearTimeout(timer);
    };
  };

  /* 4. 生成短随机 progress token */
  window.newProgressToken = function () {
    var arr = new Uint8Array(6);
    if (window.crypto && window.crypto.getRandomValues) {
      window.crypto.getRandomValues(arr);
    } else {
      for (var i = 0; i < arr.length; i++) arr[i] = Math.floor(Math.random() * 256);
    }
    return Array.prototype.map.call(arr, function (b) {
      return ('0' + b.toString(16)).slice(-2);
    }).join('');
  };
})();
