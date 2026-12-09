/**
 * 网页版应用逻辑
 * ------------------------------------------------------------------
 * 全部在浏览器本地完成：读取 docx → 修复 → 生成新 docx → 下载。
 * 不上传任何数据。
 */

(function () {
  'use strict';

  const Q = window.QFF;
  const $ = (id) => document.getElementById(id);

  const state = {
    files: [],
    result: null,        // { blob, name }
    strategy: 'auto',
    unifiedFont: '宋体',
    handleSingle: true,
    handleStraight: false,
    busy: false,
  };

  // ---------------------------------------------------------------
  // 选项定义
  // ---------------------------------------------------------------
  const STRATEGIES = [
    {
      id: 'auto',
      title: '按引号内文字自动匹配',
      desc: '引号内有中文就用中文字体；全是数字或西文时，跟随前面最近中文的字体',
    },
    {
      id: 'unify',
      title: '统一指定字体',
      desc: '所有引号统一为下方所选字体',
      font: true,
    },
    {
      id: 'para',
      title: '跟随所在段落正文字体',
      desc: '整段引号与该段正文保持一致',
    },
  ];

  const CHECKS = [
    { id: 'handleSingle', label: '处理单引号 ‘’' },
    { id: 'handleStraight', label: '处理半角直引号 " \'' },
  ];

  // ---------------------------------------------------------------
  // 渲染选项
  // ---------------------------------------------------------------
  function buildFontOptions() {
    const font = $('font');
    if (!font) return;
    font.innerHTML = '';
    Q.COMMON_CN_FONTS.forEach((f) => {
      const o = document.createElement('option');
      o.value = f;
      o.textContent = f;
      font.appendChild(o);
    });
    const c = document.createElement('option');
    c.value = '__custom__';
    c.textContent = '其他字体…';
    font.appendChild(c);
  }

  function renderOptions() {
    const hidden = $('strategy');
    if (hidden) hidden.value = state.strategy;

    // 策略下拉的说明文字
    const cur = STRATEGIES.find((s) => s.id === state.strategy) || STRATEGIES[0];
    const desc = $('stratDesc');
    if (desc) desc.textContent = cur.desc;

    // 字体下拉：仅在「统一指定字体」时启用
    const font = $('font');
    if (font) {
      const on = state.strategy === 'unify';
      font.disabled = !on;
      if (Array.from(font.options).some((o) => o.value === state.unifiedFont)) {
        font.value = state.unifiedFont;
      }
      const note = $('fontNote');
      if (note) {
        note.textContent = on
          ? '全部引号使用此字体'
          : '选择「统一指定字体」后可用';
      }
    }

    const cb = $('checks');
    cb.innerHTML = '';
    CHECKS.forEach((c) => {
      const d = document.createElement('div');
      d.className = 'chk' + (state[c.id] ? ' on' : '');
      d.innerHTML = '<span class="bx"></span><span>' + c.label + '</span>';
      d.addEventListener('click', () => {
        state[c.id] = !state[c.id];
        renderOptions();
      });
      cb.appendChild(d);
    });
  }

  // ---------------------------------------------------------------
  // 文件列表
  // ---------------------------------------------------------------
  function fmtSize(n) {
    if (n < 1024) return n + ' B';
    if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
    return (n / 1024 / 1024).toFixed(2) + ' MB';
  }

  function renderFiles() {
    const box = $('files');
    box.innerHTML = '';
    state.files.forEach((f, i) => {
      const row = document.createElement('div');
      row.className = 'file';
      row.innerHTML =
        '<span class="nm" title="' + f.name + '">' + f.name + '</span>' +
        '<span class="sz">' + fmtSize(f.size) + '</span>';
      const rm = document.createElement('button');
      rm.className = 'rm';
      rm.textContent = '×';
      rm.addEventListener('click', () => {
        state.files.splice(i, 1);
        renderFiles();
      });
      row.appendChild(rm);
      box.appendChild(row);
    });
    const ok = state.files.length > 0 && !state.busy;
    $('go').disabled = !ok;
    $('go').textContent = state.busy
      ? '处理中…'
      : (state.files.length ? '开始修复' : '选择文档后即可开始');
    // 单文件模式：上传区在已有文件时收起文案，避免重复提示
    const drop = $('drop');
    if (drop) drop.classList.toggle('has-file', state.files.length > 0);
  }

  /**
   * 只接受一个文件。再次选择时直接替换掉原来的，
   * 因为结果只输出一个 docx，多选会让用户以为都能下载。
   */
  function addFiles(fileList) {
    const all = Array.from(fileList);
    const arr = all.filter((f) => /\.docx$/i.test(f.name));
    if (!arr.length) {
      alert('请选择 .docx 格式的 Word 文档');
      return;
    }
    if (arr.length > 1 || all.length > 1) {
      alert('一次只能处理一个文档，已选取第一个：' + arr[0].name);
    }
    state.files = [arr[0]];
    renderFiles();
  }

  // ---------------------------------------------------------------
  // 日志（页面已移除日志面板，保留该函数作为空实现，
  //       避免散落各处的调用点报错；需要排障时把下面两行注释解开即可）
  // ---------------------------------------------------------------
  function log(html, cls) {
    const card = $('logCard');
    const box = $('log');
    if (!card || !box) return;
    card.style.display = '';
    const el = document.createElement('div');
    if (cls) el.className = cls;
    el.innerHTML = html;
    box.appendChild(el);
    box.scrollTop = box.scrollHeight;
  }

  function progress(p) {
    const bar = $('bar');
    bar.classList.add('on');
    bar.firstElementChild.style.width = Math.round(p * 100) + '%';
  }

  // ---------------------------------------------------------------
  // 统计
  // ---------------------------------------------------------------
  function renderStats(report, totalFiles) {
    const s = $('stats');
    s.style.display = '';
    s.innerHTML = '';
    const items = [
      { l: '处理文档', v: totalFiles, tip: '这次一共处理了几个文件' },
      { l: '检出引号', v: report.totalQuotes, tip: '文档里找到的引号总数（含双引号和单引号）' },
      { l: '已修复', v: report.fixedQuotes, ok: true, tip: '字体已改正的引号数量，通常应等于「检出引号」' },
      {
        l: '改动片段', v: report.changedRuns,
        tip: 'Word 把格式相同的连续文字算作一段（run）。这里指为了改引号字体，被拆开过的文字段落数。它只反映改动的波及范围，不是字数，可以忽略。',
      },
    ];
    items.forEach((it) => {
      const d = document.createElement('div');
      d.className = 'stat';
      d.title = it.tip || '';
      d.innerHTML = '<div class="l">' + it.l + '</div><div class="v' +
        (it.ok ? ' ok' : '') + '">' + it.v + '</div>';
      s.appendChild(d);
    });

    const dist = $('dist');
    dist.innerHTML = '';
    const entries = Object.entries(report.byFont).sort((a, b) => b[1] - a[1]);
    if (!entries.length) {
      dist.style.display = 'none';
      return;
    }
    dist.style.display = '';

    const head = document.createElement('div');
    head.className = 'disthead';
    head.textContent = '引号最终使用的字体';
    dist.appendChild(head);

    entries.forEach(([font, n]) => {
      const c = document.createElement('span');
      c.className = 'dchip';
      c.innerHTML = '<i></i>' + font + ' <b>' + n + '</b>';
      dist.appendChild(c);
    });

    // 若存在西文字体，补一句解释，避免误以为漏改
    const westFonts = entries.filter(([f]) => !Q.isCjkFontName(f)).map(([f]) => f);
    const note = $('distNote');
    if (note) {
      if (westFonts.length) {
        note.style.display = '';
        note.innerHTML = '<b>' + westFonts.join('、') + '</b> 下的引号是<b>有意保持不动</b>的 —— '
          + '这些引号里装的是西文或数字，本来就该跟随西文字体。若里面是中文却留在这个字体下，才需要再检查。';
      } else {
        note.style.display = 'none';
      }
    }
  }

  // ---------------------------------------------------------------
  // 主流程
  // ---------------------------------------------------------------
  async function run() {
    if (state.busy || !state.files.length) return;
    state.busy = true;
    renderFiles();
    $('out').classList.remove('on');
    progress(0);

    const opts = {
      strategy: state.strategy,
      unifiedFont: state.unifiedFont,
      handleSingleQuotes: state.handleSingle,
      handleStraightQuotes: state.handleStraight,
    };

    const merged = { totalQuotes: 0, fixedQuotes: 0, changedRuns: 0, byFont: {} };
    let lastBlob = null;
    let lastName = '';
    let failed = 0;

    for (let i = 0; i < state.files.length; i++) {
      const f = state.files[i];
      log('处理 <b>' + f.name + '</b> …', 'b');
      try {
        const buf = await f.arrayBuffer();
        const res = await Q.fixDocxBuffer(buf, opts);
        const blob = new Blob([res.buffer], {
          type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        });
        lastBlob = blob;
        lastName = f.name.replace(/\.docx$/i, '') + '_fixed.docx';

        merged.totalQuotes += res.report.totalQuotes;
        merged.fixedQuotes += res.report.fixedQuotes;
        merged.changedRuns += res.report.changedRuns;
        for (const [k, v] of Object.entries(res.report.byFont)) {
          merged.byFont[k] = (merged.byFont[k] || 0) + v;
        }

        log('✓ 完成：引号 <span class="g">' + res.report.fixedQuotes + ' / '
          + res.report.totalQuotes + '</span> 个已修复', 'g');
        const dist = Object.entries(res.report.byFont)
          .sort((a, b) => b[1] - a[1])
          .map(([k, v]) => k + '×' + v).join('，');
        if (dist) log('　字体分布：' + dist, 'd');
      } catch (e) {
        failed++;
        log('✗ 失败：' + e.message, 'r');
        if (window.console) console.error(e);
      }
      progress((i + 1) / state.files.length);
    }

    state.busy = false;
    renderFiles();
    renderStats(merged, state.files.length - failed);

    if (lastBlob) {
      state.result = { blob: lastBlob, name: lastName };
      $('outMsg').textContent = '输出文件：' + lastName +
        '（' + fmtSize(lastBlob.size) + '）';
      $('out').classList.add('on');
      log('全部完成，输出 <b>' + lastName + '</b>', 'g');
    } else {
      log('没有生成结果文件', 'r');
    }
    if (failed) log(failed + ' 个文档处理失败', 'r');
  }

  function download() {
    if (!state.result) return;
    const url = URL.createObjectURL(state.result.blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = state.result.name;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }

  // ---------------------------------------------------------------
  // 事件绑定
  // ---------------------------------------------------------------
  function init() {
    buildFontOptions();
    renderOptions();
    renderFiles();

    const drop = $('drop');
    const picker = $('picker');

    drop.addEventListener('click', () => picker.click());
    picker.addEventListener('change', (e) => {
      addFiles(e.target.files);
      e.target.value = '';
    });

    ['dragenter', 'dragover'].forEach((ev) => {
      drop.addEventListener(ev, (e) => {
        e.preventDefault();
        drop.classList.add('over');
      });
    });
    ['dragleave', 'drop'].forEach((ev) => {
      drop.addEventListener(ev, (e) => {
        e.preventDefault();
        drop.classList.remove('over');
      });
    });
    drop.addEventListener('drop', (e) => {
      if (e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files);
    });

    // 防止整页拖放时浏览器直接打开文件
    ['dragover', 'drop'].forEach((ev) => {
      window.addEventListener(ev, (e) => {
        if (e.target !== drop && !drop.contains(e.target)) e.preventDefault();
      });
    });

    // 策略下拉
    const strat = $('strategy');
    if (strat) {
      strat.addEventListener('change', (e) => {
        state.strategy = e.target.value;
        renderOptions();
        const s = STRATEGIES.find((x) => x.id === state.strategy);
        if (s) log('策略切换为 <b>' + s.title + '</b>', 'd');
      });
    }

    // 字体下拉：选中的值作为统一字体；支持「其他」手动输入
    const font = $('font');
    if (font) {
      font.addEventListener('change', (e) => {
        if (e.target.value === '__custom__') {
          const v = window.prompt('请输入字体名称（需与 Word 中显示的完全一致）', state.unifiedFont);
          const name = Q.cleanFontName(v);
          if (name) {
            state.unifiedFont = name;
            if (!Array.from(font.options).some((o) => o.value === name)) {
              const o = document.createElement('option');
              o.value = name;
              o.textContent = name;
              font.insertBefore(o, font.querySelector('option[value="__custom__"]'));
            }
            log('统一字体已设为 <b>' + name + '</b>', 'd');
          }
        } else {
          state.unifiedFont = e.target.value;
          log('统一字体已设为 <b>' + state.unifiedFont + '</b>', 'd');
        }
        renderOptions();
      });
    }

    $('go').addEventListener('click', run);
    $('dl').addEventListener('click', download);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
