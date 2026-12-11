// ==UserScript==
// @name         S1 Sheets
// @namespace    https://stage1st.com/s1-sheets
// @version      1.2.0
// @description  Stage1st behind a budget workbook.
// @match        https://stage1st.com/2b/*
// @match        https://*.stage1st.com/2b/*
// @run-at       document-idle
// @grant        none
// @noframes
// ==/UserScript==

(() => {
  'use strict';

  const FLAG_KEY = 's1s:off';
  const FILE_NAME = '2026年度预算_终稿v7.xlsx';
  const DOC_TITLE = FILE_NAME + ' - Excel';
  const FAVICON = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32"><rect x="1" y="1" width="30" height="30" rx="6" fill="#107c41"/><path d="M9 9L23 23M23 9L9 23" stroke="#fff" stroke-width="4" stroke-linecap="round"/></svg>');
  const MAX_DISPLAY = 300;
  const REPLY_HINT = '点击输入回复…';
  const CHALLENGE_TITLE = /^(滑动验证页面|验证页面|Verification|Just a moment\.{0,3}|Security Check|安全验证)$/i;
  const SVG_NS = 'http://www.w3.org/2000/svg';

  const nfMoney = new Intl.NumberFormat('zh-CN', {
    style: 'currency',
    currency: 'CNY',
    maximumFractionDigits: 0,
  });
  const nfPct = new Intl.NumberFormat('zh-CN', {
    style: 'percent',
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  });
  const nfAgg = new Intl.NumberFormat('zh-CN', { maximumFractionDigits: 2 });

  const money = (n) => nfMoney.format(n);
  const pct = (n) => nfPct.format(n);
  const col = (key, label, width, align = 'left') => ({ key, label, width, align });

  // ---------------------------------------------------------------------------
  // Escape hatch. One handler toggles the flag in both directions.
  // ---------------------------------------------------------------------------

  function flagOn() {
    try {
      return localStorage.getItem(FLAG_KEY) === '1';
    } catch {
      return false;
    }
  }

  function setFlag(on) {
    try {
      if (on) localStorage.setItem(FLAG_KEY, '1');
      else localStorage.removeItem(FLAG_KEY);
    } catch {
      // Storage unavailable: the reload still leaves the forum untouched.
    }
  }

  function showOriginal() {
    setFlag(true);
    location.reload();
  }

  function showSheets() {
    setFlag(false);
    location.reload();
  }

  function onEscapeKey(e) {
    if (!e.altKey || !e.shiftKey || String(e.key).toLowerCase() !== 'x') return;
    e.preventDefault();
    e.stopPropagation();
    if (flagOn()) showSheets();
    else showOriginal();
  }

  // Restored forum: a small logo in the top-left corner brings the workbook
  // back, mirroring the × on the disguised page.
  function mountReturnLogo() {
    if (document.getElementById('s1s-return')) return;
    const style = document.createElement('style');
    style.textContent = [
      '#s1s-return{position:fixed;left:8px;top:8px;z-index:2147483647;width:30px;height:30px;padding:0;',
      'border:1px solid rgba(255,255,255,.55);border-radius:6px;background:#0b5c30;color:#fff;',
      "font:700 11px/1 'Segoe UI','Microsoft YaHei',sans-serif;letter-spacing:.4px;",
      'display:grid;place-items:center;cursor:pointer;box-shadow:0 1px 3px rgba(0,0,0,.35)}',
      '#s1s-return:hover{background:#107c41}',
      '#s1s-return:active{background:#0e6b39}',
    ].join('');
    const button = document.createElement('button');
    button.id = 's1s-return';
    button.type = 'button';
    button.textContent = 'S1';
    button.title = 'S1 Sheets：进入表格（Alt+Shift+X）';
    button.setAttribute('aria-label', '进入表格');
    button.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      showSheets();
    });
    (document.head || document.documentElement).appendChild(style);
    document.body.appendChild(button);
  }

  if (flagOn()) {
    window.addEventListener('keydown', onEscapeKey, true);
    if (document.body && !isChallenge(document)) mountReturnLogo();
    return;
  }

  if (document.getElementById('s1s-app') || !document.body) return;
  if (isChallenge(document)) return;

  // ---------------------------------------------------------------------------
  // Workbook data. Derived cells are always computed from their inputs.
  // ---------------------------------------------------------------------------

  const SUMMARY_COLUMNS = [
    col('dept', '部门', 150),
    col('budget', '年度预算', 130, 'right'),
    col('used', '已用金额', 130, 'right'),
    col('remaining', '剩余', 130, 'right'),
    col('rate', '使用率', 90, 'right'),
    col('owner', '负责人', 100),
  ];

  const DETAIL_COLUMNS = [
    col('item', '项目', 240),
    col('category', '一级科目', 120),
    col('reported', '申报金额', 130, 'right'),
    col('approved', '审批金额', 130, 'right'),
    col('diff', '差异', 110, 'right'),
    col('status', '状态', 80),
  ];

  const SUPPLIER_COLUMNS = [
    col('supplier', '供应商', 200),
    col('contract', '合同号', 130),
    col('amount', '金额', 130, 'right'),
    col('expiry', '到期日', 110),
    col('contact', '联系人', 90),
    col('status', '状态', 90),
  ];

  const FORUM_COLUMNS = [
    col('index', '序号', 60, 'right'),
    col('title', '标题', 420),
    col('author', '作者', 110),
    col('replies', '回复', 70, 'right'),
    col('views', '查看', 70, 'right'),
    col('lastPoster', '最后回复', 100),
    col('lastTime', '最后发表', 130),
  ];

  const BOARD_COLUMNS = [
    col('board', '版面', 320),
    col('threads', '主题', 100, 'right'),
    col('posts', '帖数', 110, 'right'),
    col('today', '今日', 80, 'right'),
  ];

  const THREAD_COLUMNS = [
    col('floor', '楼层', 70),
    col('author', '作者', 130),
    col('time', '时间', 150),
    col('content', '内容', 620),
  ];

  const DEPARTMENTS = [
    { name: '市场部', budget: 4_800_000, used: 3_215_400, owner: '陈静' },
    { name: '研发中心', budget: 9_600_000, used: 6_932_100, owner: '李维' },
    { name: '人力资源部', budget: 2_350_000, used: 1_884_200, owner: '王敏' },
    { name: '财务部', budget: 1_980_000, used: 1_402_600, owner: '赵强' },
    { name: '供应链', budget: 6_400_000, used: 4_860_300, owner: '周凯' },
    { name: '客户成功', budget: 3_150_000, used: 2_109_800, owner: '孙悦' },
    { name: '法务部', budget: 1_260_000, used: 864_500, owner: '郑楠' },
    { name: '行政部', budget: 2_080_000, used: 1_776_400, owner: '何平' },
    { name: '信息技术部', budget: 5_700_000, used: 4_115_900, owner: '陈昊' },
    { name: '品牌公关', budget: 2_740_000, used: 1_698_200, owner: '林晓' },
    { name: '战略投资', budget: 8_900_000, used: 5_340_000, owner: '吴凡' },
    { name: '质量部', budget: 1_450_000, used: 1_012_700, owner: '徐静' },
  ];

  const DETAIL_ITEMS = [
    ['春季品牌发布会', '市场推广', 1_280_000, 1_150_000, '已审'],
    ['行业展会搭建', '市场推广', 860_000, 720_000, '已审'],
    ['招聘平台年度服务', '人力成本', 240_000, 240_000, '已审'],
    ['校招差旅', '差旅', 185_000, 150_000, '已审'],
    ['研发测试设备', '研发采购', 1_620_000, 1_480_000, '已审'],
    ['云服务续费', '研发采购', 980_000, 1_020_000, '待审'],
    ['办公区绿植租赁', '行政办公', 96_000, 72_000, '已审'],
    ['法务外部咨询', '专业服务', 310_000, 280_000, '已审'],
    ['客户答谢晚宴', '市场推广', 420_000, 300_000, '退回'],
    ['海外市场调研', '市场推广', 560_000, 560_000, '待审'],
    ['员工体检', '人力成本', 270_000, 248_000, '已审'],
    ['差旅报销系统升级', '差旅', 190_000, 160_000, '已审'],
    ['数据中心机柜扩容', '研发采购', 750_000, 680_000, '待审'],
    ['办公用品集采', '行政办公', 155_000, 142_000, '已审'],
    ['内控审计服务', '专业服务', 380_000, 380_000, '已审'],
    ['校园开放日', '市场推广', 210_000, 180_000, '退回'],
    ['员工培训课程', '人力成本', 330_000, 295_000, '已审'],
    ['产品发布会直播', '市场推广', 145_000, 120_000, '已审'],
    ['差旅平台服务费', '差旅', 88_000, 88_000, '已审'],
    ['研发样机打样', '研发采购', 520_000, 460_000, '待审'],
    ['办公室搬迁', '行政办公', 640_000, 600_000, '已审'],
    ['商标注册代理', '专业服务', 75_000, 68_000, '已审'],
  ];

  const SUPPLIERS = [
    ['蓝海会展服务', 'HT-2026-0142', 1_150_000, '2027-03-31', '周敏', '履约中'],
    ['云图信息技术', 'HT-2026-0088', 1_020_000, '2027-06-30', '李昂', '履约中'],
    ['华信设备租赁', 'HT-2026-0126', 480_000, '2026-12-31', '陈曦', '即将到期'],
    ['绿源办公用品', 'HT-2025-0441', 260_000, '2026-11-30', '王可', '已完成'],
    ['博远律师事务所', 'HT-2026-0032', 280_000, '2027-02-28', '张涛', '履约中'],
    ['星河广告传媒', 'HT-2026-0198', 300_000, '2027-01-31', '刘颖', '履约中'],
    ['迅达差旅管理', 'HT-2025-0399', 176_000, '2026-12-15', '何静', '即将到期'],
    ['恒信安防工程', 'HT-2026-0075', 96_000, '2027-05-31', '徐磊', '履约中'],
    ['知行培训咨询', 'HT-2026-0111', 295_000, '2027-04-30', '赵倩', '履约中'],
    ['锐思数据服务', 'HT-2026-0163', 420_000, '2027-07-31', '孙鹏', '履约中'],
    ['宏达搬迁服务', 'HT-2026-0204', 600_000, '2026-12-20', '郑军', '即将到期'],
    ['明德会计师事务所', 'HT-2025-0517', 380_000, '2026-10-31', '吴桐', '已完成'],
  ];

  function padSheet(sheet) {
    const missing = Math.max(0, 14 - sheet.columns.length);
    if (missing) {
      const extras = [];
      for (let i = 0; i < missing; i += 1) {
        extras.push(col('filler_' + (sheet.columns.length + i), '', 80));
      }
      sheet.columns = sheet.columns.concat(extras);
    }
    return sheet;
  }

  function summarySheet() {
    const totalBudget = DEPARTMENTS.reduce((sum, d) => sum + d.budget, 0);
    const totalUsed = DEPARTMENTS.reduce((sum, d) => sum + d.used, 0);
    const rows = [{
      id: 'summary-total',
      cells: ['合计', money(totalBudget), money(totalUsed), money(totalBudget - totalUsed), pct(totalUsed / totalBudget), ''],
      formulas: {
        budget: '=SUM(B3:B14)',
        used: '=SUM(C3:C14)',
        remaining: '=B2-C2',
        rate: '=C2/B2',
      },
    }];

    DEPARTMENTS.forEach((d, i) => {
      rows.push({
        id: 'department-' + i,
        cells: [d.name, money(d.budget), money(d.used), money(d.budget - d.used), pct(d.used / d.budget), d.owner],
        formulas: i === 0 ? { remaining: '=B3-C3', rate: '=C3/B3' } : undefined,
      });
    });

    return { id: 'summary', name: '汇总', columns: SUMMARY_COLUMNS, rows };
  }

  function detailSheet() {
    const rows = DETAIL_ITEMS.map(([item, category, reported, approved, status], i) => ({
      id: 'detail-' + i,
      cells: [item, category, money(reported), money(approved), money(reported - approved), status],
      formulas: { diff: `=C${i + 2}-D${i + 2}` },
    }));
    return { id: 'detail', name: '预算明细', columns: DETAIL_COLUMNS, rows };
  }

  function supplierSheet() {
    const rows = SUPPLIERS.map(([supplier, contract, amount, expiry, contact, status], i) => ({
      id: 'supplier-' + i,
      cells: [supplier, contract, money(amount), expiry, contact, status],
    }));
    return { id: 'suppliers', name: '供应商', columns: SUPPLIER_COLUMNS, rows };
  }

  // ---------------------------------------------------------------------------
  // Adapters. All forum DOM knowledge stops at this boundary.
  // ---------------------------------------------------------------------------

  function textOf(node) {
    return node ? (node.textContent || '').replace(/\s+/g, ' ').trim() : '';
  }

  function absoluteUrl(href, base) {
    if (!href) return '';
    try {
      return new URL(href, base || location.href).href;
    } catch {
      return href;
    }
  }

  async function fetchDoc(url) {
    const response = await fetch(url, { credentials: 'include' });
    const html = await response.text();
    const doc = new DOMParser().parseFromString(html, 'text/html');
    // The WAF serves its challenge with a 4xx status, so the body has to be
    // recognised before the status turns a solvable challenge into a load
    // failure.
    if (isChallenge(doc)) return doc;
    if (!response.ok) throw new Error('HTTP ' + response.status);
    return doc;
  }

  // A visible marker beats a loose title match: thread titles embed the
  // subject, so `/验证/` alone would reject "谷歌验证码收不到".
  function isChallenge(doc) {
    const title = ((doc.querySelector('title') || {}).textContent || '').trim();
    if (CHALLENGE_TITLE.test(title)) return true;
    if (!doc.body) return false;
    const probe = doc.body.cloneNode(true);
    probe.querySelectorAll('script, style, noscript, template').forEach((node) => node.remove());
    const text = (probe.textContent || '').replace(/\s+/g, '');
    return /RequestID[:：]/.test(text) && /验证您是真人|请按住滑块|滑动验证/.test(text);
  }

  function flattenBody(node) {
    if (!node) return '';
    const tmp = document.createElement('div');
    tmp.appendChild(node.cloneNode(true));
    tmp.querySelectorAll('script, style').forEach((n) => n.remove());
    tmp.querySelectorAll('i.pstatus, .pstatus').forEach((n) => n.remove());
    tmp.querySelectorAll('br').forEach((br) => br.replaceWith('\n'));
    tmp.querySelectorAll('p, div, li, tr, blockquote, table, ul, ol, h1, h2, h3, h4, h5, h6')
      .forEach((block) => block.appendChild(document.createTextNode('\n')));
    return (tmp.textContent || '').replace(/\s+/g, ' ').trim();
  }

  function decodeTitle(text) {
    if (!/%[0-9a-f]{2}/i.test(text)) return text;
    try {
      return decodeURIComponent(text) || text;
    } catch {
      return text;
    }
  }

  function readForum(doc, baseUrl) {
    const base = baseUrl || doc.baseURI || location.href;
    const threadRows = doc.querySelectorAll(
      '#threadlisttableid tbody[id^="normalthread_"] tr, #threadlisttableid tbody[id^="stickthread_"] tr'
    );
    const rows = [];
    let sequence = 0;

    threadRows.forEach((tr) => {
      const link = tr.querySelector('th.new a.s.xst') || tr.querySelector('a.s.xst') || tr.querySelector('th a');
      const title = decodeTitle(textOf(link));
      if (!title) return;

      const byCells = tr.querySelectorAll('td.by');
      const firstBy = byCells[0] || null;
      const lastBy = byCells.length ? byCells[byCells.length - 1] : null;
      const author = textOf(firstBy && firstBy.querySelector('cite')) || textOf(tr.querySelector('td.by cite'));
      const lastPoster = textOf(lastBy && lastBy.querySelector('cite')) || author;
      const lastTime = textOf(lastBy && lastBy.querySelector('em')) || textOf(tr.querySelector('td.by em'));
      const replies = textOf(tr.querySelector('td.num a.xi2')) || textOf(tr.querySelector('td.num a'));
      const views = textOf(tr.querySelector('td.num em'));
      const href = absoluteUrl(link && link.getAttribute('href'), base);

      sequence += 1;
      rows.push({
        id: 'forum-thread-' + sequence,
        cells: [String(sequence), title, author, replies, views, lastPoster, lastTime],
        href: href || undefined,
        hrefKind: href ? 'thread' : undefined,
      });
    });

    const nextLink = doc.querySelector('.pg a.nxt') ||
      Array.from(doc.querySelectorAll('.pg a')).find((a) => textOf(a) === '下一页');
    if (nextLink) {
      const href = absoluteUrl(nextLink.getAttribute('href'), base);
      if (href) {
        rows.push({
          id: 'forum-next-page',
          cells: ['下一页 →', '', '', '', '', '', ''],
          href,
          hrefKind: 'next',
        });
      }
    }

    if (!rows.length) {
      rows.push({ id: 'forum-empty', cells: ['', '没有可显示的主题', '', '', '', '', ''] });
    }

    return { id: 'forum', name: 'S1论坛', columns: FORUM_COLUMNS, rows };
  }

  // Forum index: board groups, no thread table. Its rows point at board pages,
  // which the same follow() path turns into thread-list sheets.
  function readIndex(doc, baseUrl) {
    const base = baseUrl || doc.baseURI || location.href;
    const seen = new Set();
    const rows = [];

    const add = (link, counts) => {
      const name = textOf(link);
      const href = absoluteUrl(link && link.getAttribute('href'), base);
      if (!name || !href || !/forum-\d+-\d+\.html/.test(href) || seen.has(href)) return;
      seen.add(href);
      rows.push({
        id: 'board-' + rows.length,
        cells: [name, counts[0] || '', counts[1] || '', counts[2] || ''],
        href,
        hrefKind: 'forum',
      });
    };

    const count = (label, text) => {
      const m = text.match(new RegExp(label + '[:：]?\\s*[（(]?\\s*([\\d,]+)(?:\\s*(万|亿))?'));
      if (!m) return '';
      let n = Number(m[1].replace(/,/g, ''));
      if (m[2] === '万') n *= 1e4;
      if (m[2] === '亿') n *= 1e8;
      return nfAgg.format(n);
    };

    doc.querySelectorAll('.bm dl, .bm_c dl').forEach((block) => {
      const link = block.querySelector('dt a[href*="forum-"]') || block.querySelector('a[href*="forum-"]');
      if (!link) return;
      const info = [...block.querySelectorAll('dt, dd')].map(textOf).join(' ');
      const postsSpan = block.querySelector('dd span[title]');
      const posts = postsSpan && /^\d+$/.test(postsSpan.getAttribute('title'))
        ? nfAgg.format(Number(postsSpan.getAttribute('title')))
        : count('帖数', info);
      const todayText = textOf(block.querySelector('dt em[title="今日"]'));
      const today = /\d/.test(todayText)
        ? nfAgg.format(Number(todayText.replace(/[^\d]/g, '')))
        : count('今日', info);
      add(link, [count('主题', info), posts, today]);
    });

    if (!rows.length) {
      doc.querySelectorAll('#wp a[href*="forum-"]').forEach((link) => add(link, []));
    }

    return {
      id: 'boards',
      name: '版面',
      columns: BOARD_COLUMNS,
      rows: rows.length ? rows : [{ id: 'boards-empty', cells: ['没有可显示的版面', '', '', ''] }],
    };
  }

  function readEntry(doc, baseUrl) {
    if (doc.querySelector('#threadlisttableid')) return readForum(doc, baseUrl);
    const boards = readIndex(doc, baseUrl);
    return boards.rows.length && boards.rows[0].id !== 'boards-empty' ? boards : readForum(doc, baseUrl);
  }

  // Where the board list lives, regardless of the page the user landed on:
  // the header logo is the forum index, `/2b/` is the stock fallback.
  function boardIndexUrls(doc) {
    const urls = [];
    const add = (href) => {
      const url = absoluteUrl(href, doc.baseURI || location.href);
      if (url && !urls.includes(url)) urls.push(url);
    };
    const logo = doc.querySelector('#hd a#logo[href], #hd a[href*="forum.php"]');
    add(logo && logo.getAttribute('href'));
    add(new URL('/2b/', location.href).href);
    return urls;
  }

  // Landing on a board or a thread leaves no 版面 sheet behind, so the
  // workbook would have no way back to the list. Fetch the index once and
  // put the board sheet in front of the landing sheet.
  async function loadBoardIndex(entry) {
    for (const url of boardIndexUrls(document)) {
      let doc;
      try {
        doc = await fetchDoc(url);
      } catch {
        continue;
      }
      if (isChallenge(doc)) continue;
      const boards = padSheet(readIndex(doc, url));
      if (!boards.rows.length || boards.rows[0].id === 'boards-empty') continue;
      const active = currentSheet();
      const at = state.workbook.sheets.indexOf(entry);
      state.workbook.sheets.splice(at === -1 ? 0 : at, 0, boards);
      state.workbook.active = Math.max(0, state.workbook.sheets.indexOf(active));
      renderTabs();
      return;
    }
  }

  function readUserName(doc) {
    return textOf(
      doc.querySelector('#um .vwmy a') ||
      doc.querySelector('#um a[href*="mod=space&uid"]') ||
      doc.querySelector('#um a[href*="space-uid"]')
    );
  }

  // The fast-reply form carries the session formhash the POST needs. Guests
  // and locked threads ship no form, so those sheets get no reply row.
  function readReplyInfo(doc, baseUrl) {
    const form = doc.querySelector('#fastpostform') || doc.querySelector('form[action*="action=reply"]');
    if (!form) return null;
    const action = absoluteUrl(form.getAttribute('action'), baseUrl || doc.baseURI || location.href);
    if (!action) return null;
    const fields = {};
    form.querySelectorAll('input[name]').forEach((input) => {
      if (input.disabled || input.type === 'file' || input.type === 'submit' || input.type === 'button') return;
      if ((input.type === 'checkbox' || input.type === 'radio') && !input.checked) return;
      fields[input.name] = input.value;
    });
    return { action, fields, url: baseUrl || doc.baseURI || location.href };
  }

  function readThread(doc, baseUrl) {
    const posts = doc.querySelectorAll('#postlist > div[id^="post_"]');
    const rows = [];

    posts.forEach((post, i) => {
      const floorText = textOf(post.querySelector('td.plc .pi a > em')) ||
        textOf(post.querySelector('td.plc .pi a em'));
      const floor = i === 0
        ? '楼主'
        : floorText
          ? (/^\d+$/.test(floorText) ? floorText + '#' : floorText)
          : String(i + 1) + '#';
      const author = textOf(post.querySelector('.authi .xw1')) || textOf(post.querySelector('.pls .xw1'));
      const time = (textOf(post.querySelector('.authi em')) || textOf(post.querySelector('em[id^="authorposton"]')))
        .replace(/^发表于\s*/, '');
      const body = post.querySelector('td.t_f') || post.querySelector('[id^="postmessage_"]');
      rows.push({
        id: post.id || 'post-' + i,
        cells: [floor, author, time, flattenBody(body)],
      });
    });

    if (!rows.length) {
      rows.push({ id: 'thread-empty', cells: ['', '', '', '没有可显示的楼层'] });
    }

    const thread = readReplyInfo(doc, baseUrl);
    if (thread) {
      rows.push({ id: 'thread-reply', reply: true, cells: ['回复', readUserName(doc), '', ''] });
    }

    return {
      id: 'thread',
      name: textOf(doc.querySelector('#thread_subject')) || '帖子',
      columns: THREAD_COLUMNS,
      rows,
      thread: thread || undefined,
    };
  }

  // ---------------------------------------------------------------------------
  // DOM helpers.
  // ---------------------------------------------------------------------------

  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text !== undefined && text !== null) node.textContent = text;
    return node;
  }

  function svgIcon(paths) {
    const svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('viewBox', '0 0 16 16');
    svg.setAttribute('width', '16');
    svg.setAttribute('height', '16');
    svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor');
    svg.setAttribute('stroke-width', '1.4');
    svg.setAttribute('stroke-linecap', 'round');
    svg.setAttribute('stroke-linejoin', 'round');
    svg.setAttribute('aria-hidden', 'true');
    paths.forEach((d) => {
      const path = document.createElementNS(SVG_NS, 'path');
      path.setAttribute('d', d);
      svg.appendChild(path);
    });
    return svg;
  }

  function toolButton(title, content) {
    const button = el('button', 's1s-tool-btn');
    button.type = 'button';
    button.title = title;
    button.setAttribute('aria-label', title);
    button.tabIndex = -1;
    if (typeof content === 'string') button.textContent = content;
    else if (content) button.appendChild(content);
    return button;
  }

  function chevron() {
    return el('span', 's1s-chev', '▾');
  }

  function ribbonGroup(label, controls) {
    const group = el('div', 's1s-group');
    const row = el('div', 's1s-group-row');
    controls.forEach((control) => row.appendChild(control));
    group.appendChild(row);
    group.appendChild(el('div', 's1s-group-label', label));
    return group;
  }

  function divider() {
    return el('span', 's1s-divider');
  }

  function excelLogo() {
    const svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('viewBox', '0 0 20 20');
    svg.setAttribute('width', '20');
    svg.setAttribute('height', '20');
    svg.setAttribute('class', 's1s-excel-logo');
    svg.setAttribute('aria-hidden', 'true');

    const rect = document.createElementNS(SVG_NS, 'rect');
    rect.setAttribute('x', '1');
    rect.setAttribute('y', '1');
    rect.setAttribute('width', '18');
    rect.setAttribute('height', '18');
    rect.setAttribute('rx', '3');
    rect.setAttribute('fill', '#0b5c30');
    rect.setAttribute('stroke', 'rgba(255,255,255,.85)');
    rect.setAttribute('stroke-width', '1');

    const slashA = document.createElementNS(SVG_NS, 'path');
    slashA.setAttribute('d', 'M6.2 6.2 L13.8 13.8');
    slashA.setAttribute('stroke', '#ffffff');
    slashA.setAttribute('stroke-width', '2.2');
    slashA.setAttribute('stroke-linecap', 'round');

    const slashB = document.createElementNS(SVG_NS, 'path');
    slashB.setAttribute('d', 'M13.8 6.2 L6.2 13.8');
    slashB.setAttribute('stroke', '#ffffff');
    slashB.setAttribute('stroke-width', '2.2');
    slashB.setAttribute('stroke-linecap', 'round');

    svg.append(rect, slashA, slashB);
    return svg;
  }

  // ---------------------------------------------------------------------------
  // App shell.
  // ---------------------------------------------------------------------------

  const CSS = `
html, body { margin: 0 !important; padding: 0 !important; height: 100% !important; overflow: hidden !important; background: #fff !important; }
#s1s-original[hidden] { display: none !important; }
#s1s-app { position: fixed; inset: 0; z-index: 2147483647; display: flex; flex-direction: column; background: #fff; color: #1f1f1f; font: 12px 'Segoe UI', 'Microsoft YaHei', sans-serif; }
#s1s-app *, #s1s-app *::before, #s1s-app *::after { box-sizing: border-box; }
.s1s-titlebar { flex: 0 0 34px; height: 34px; display: flex; align-items: center; gap: 8px; padding: 0 12px; background: #107c41; color: #fff; user-select: none; }
.s1s-excel-logo { width: 20px; height: 20px; flex: 0 0 20px; display: block; }
.s1s-file { font-size: 13px; font-weight: 600; letter-spacing: .1px; white-space: nowrap; }
.s1s-saved { font-size: 11px; color: rgba(255,255,255,.76); white-space: nowrap; }
.s1s-restore { flex: 0 0 24px; width: 24px; height: 24px; padding: 0; border: none; border-radius: 4px; background: transparent; color: #fff; font: 12px/1 'Segoe UI', sans-serif; display: grid; place-items: center; cursor: pointer; }
.s1s-restore:hover { background: rgba(255,255,255,.16); }
.s1s-restore:active { background: rgba(255,255,255,.24); }
.s1s-avatar { margin-left: auto; width: 26px; height: 26px; border-radius: 50%; background: #fff; color: #107c41; font-size: 12px; font-weight: 600; display: grid; place-items: center; }
.s1s-ribbon { flex: 0 0 auto; background: #fff; border-bottom: 1px solid #e1dfdd; }
.s1s-tabs { height: 33px; display: flex; align-items: stretch; gap: 1px; padding: 0 8px; border-bottom: 1px solid #edebe9; user-select: none; }
.s1s-ribbon-tab { display: flex; align-items: center; padding: 0 12px; font-size: 12px; color: #444; border-bottom: 2px solid transparent; white-space: nowrap; }
.s1s-ribbon-tab.s1s-active { color: #107c41; border-bottom-color: #107c41; font-weight: 600; }
.s1s-toolbar { height: 68px; display: flex; align-items: stretch; gap: 0; padding: 3px 8px 0; overflow: hidden; }
.s1s-group { display: flex; flex-direction: column; justify-content: space-between; align-items: center; height: 64px; padding: 0 8px; flex: 0 0 auto; }
.s1s-group-row { display: flex; align-items: center; gap: 2px; height: 40px; }
.s1s-group-label { font-size: 10px; color: #777; line-height: 12px; padding-bottom: 3px; white-space: nowrap; }
.s1s-divider { align-self: center; width: 1px; height: 48px; background: #e1dfdd; margin: 0 4px; flex: 0 0 1px; }
.s1s-tool-btn { height: 26px; min-width: 26px; padding: 0 5px; border: 1px solid transparent; border-radius: 3px; background: transparent; color: #323130; font: inherit; display: inline-flex; align-items: center; justify-content: center; gap: 3px; cursor: pointer; white-space: nowrap; }
.s1s-tool-btn:hover { background: #f3f2f1; }
.s1s-tool-btn:active { background: #edebe9; }
.s1s-font-name { width: 76px; justify-content: space-between; border-color: #d2d0ce; }
.s1s-font-size { width: 46px; justify-content: space-between; border-color: #d2d0ce; }
.s1s-chev { font-size: 9px; color: #666; }
.s1s-font-bold { font-weight: 700; }
.s1s-font-italic { font-style: italic; font-family: Georgia, 'Times New Roman', serif; }
.s1s-font-underline { text-decoration: underline; }
.s1s-tool-on { background: #edebe9; }
.s1s-formulabar { flex: 0 0 auto; min-height: 30px; display: flex; align-items: stretch; background: #fff; border-bottom: 1px solid #d2d0ce; }
.s1s-namebox { flex: 0 0 120px; width: 120px; display: flex; align-items: center; gap: 6px; padding: 0 8px; border-right: 1px solid #d2d0ce; font-size: 12px; overflow: hidden; }
.s1s-name-value { flex: 1; min-width: 0; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.s1s-name-arrow { font-size: 9px; color: #666; }
.s1s-fx { flex: 0 0 38px; display: flex; align-items: center; justify-content: center; border-right: 1px solid #e1dfdd; font: italic 14px Georgia, 'Times New Roman', serif; color: #605e5c; }
.s1s-formula-text { flex: 1; min-width: 0; display: flex; align-items: center; padding: 0 8px; font-size: 12px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.s1s-formulabar.s1s-fx-open .s1s-formula-text { align-items: flex-start; max-height: 38vh; padding: 5px 8px; white-space: pre-wrap; overflow: auto; text-overflow: clip; line-height: 18px; overflow-wrap: anywhere; }
.s1s-fx-toggle { flex: 0 0 24px; width: 24px; border: none; background: transparent; color: #605e5c; font: 13px/1 'Segoe UI', sans-serif; cursor: pointer; padding: 0; }
.s1s-fx-toggle:hover { background: #f3f2f1; }
.s1s-fx-toggle:active { background: #edebe9; }
.s1s-gridwrap { flex: 1 1 auto; min-height: 0; position: relative; background: #fff; }
.s1s-scroll { position: absolute; inset: 0; overflow: auto; outline: none; background: #fff; overscroll-behavior: contain; }
.s1s-grid { min-height: 100%; }
.s1s-grid-table { border-collapse: separate; border-spacing: 0; table-layout: fixed; background: #fff; }
.s1s-grid-table td { height: 23px; padding: 0 6px; border-right: 1px solid #e3e3e3; border-bottom: 1px solid #e3e3e3; background: #fff; color: #1f1f1f; font: 12.5px 'Segoe UI', 'Microsoft YaHei', sans-serif; line-height: 22px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; vertical-align: middle; }
.s1s-grid-table.s1s-wrap td.s1s-cell { height: auto; padding-top: 2px; padding-bottom: 2px; white-space: normal; overflow: visible; text-overflow: clip; vertical-align: top; line-height: 20px; overflow-wrap: anywhere; }
.s1s-letters td { position: sticky; top: 0; z-index: 4; height: 24px; padding: 0; background: #f7f7f7; color: #555; font-size: 11px; text-align: center; line-height: 23px; }
.s1s-letters .s1s-corner { left: 0; z-index: 6; }
.s1s-labels td { position: sticky; top: 24px; z-index: 3; background: #f7f7f7; font-weight: 600; color: #333; }
.s1s-labels .s1s-rownum { z-index: 5; }
.s1s-rownum { position: sticky; left: 0; z-index: 2; padding: 0; background: #f7f7f7; color: #666; font-size: 11px; text-align: center; }
.s1s-letters td.s1s-head-active, .s1s-rownum.s1s-head-active { background: #e6f4ea; color: #107c41; }
.s1s-cell.s1s-selected { background: rgba(16,124,65,.08); }
.s1s-cell.s1s-active { background: #fff; }
.s1s-cell.s1s-num { text-align: right; }
.s1s-cell.s1s-center { text-align: center; }
.s1s-cell.s1s-nav { cursor: pointer; }
.s1s-cell.s1s-nav:hover:not(.s1s-selected):not(.s1s-active) { background: #f3f2f1; }
.s1s-cell.s1s-link { color: #0563c1; text-decoration: underline; cursor: pointer; }
.s1s-cell.s1s-reply-cell { padding: 0; white-space: nowrap; cursor: text; }
.s1s-wrap td.s1s-cell.s1s-reply-cell { padding: 0; height: auto; white-space: nowrap; }
.s1s-reply-cell .s1s-reply-hint { display: block; padding: 0 6px; color: #8a8886; font-style: italic; overflow: hidden; text-overflow: ellipsis; }
.s1s-reply-cell.s1s-reply-draft { color: #1f1f1f; }
.s1s-cell.s1s-editing { box-shadow: inset 0 0 0 2px #107c41 !important; background: #fff; }
.s1s-reply-box { display: flex; align-items: flex-end; }
.s1s-reply-input { flex: 1 1 auto; min-width: 0; display: block; min-height: 22px; margin: 0; padding: 0 5px; border: 0; outline: 0; resize: none; background: #fff; color: #1f1f1f; font: 12.5px/20px 'Segoe UI', 'Microsoft YaHei', sans-serif; white-space: pre-wrap; overflow: hidden; }
.s1s-reply-send { flex: 0 0 auto; height: 19px; margin: 0 2px 2px 0; padding: 0 5px; border: 1px solid #c8c6c4; border-radius: 3px; background: #f3f2f1; color: #107c41; font: 11px/1 'Segoe UI', 'Microsoft YaHei', sans-serif; cursor: pointer; }
.s1s-reply-send:hover:not(:disabled) { background: #e6f4ea; border-color: #107c41; }
.s1s-reply-send:active:not(:disabled) { background: #d7ecdd; }
.s1s-reply-send:disabled { opacity: .45; cursor: default; }
.s1s-reply-cell.s1s-reply-sending .s1s-reply-input { color: #8a8886; }
.s1s-scroll::-webkit-scrollbar { width: 14px; height: 14px; }
.s1s-scroll::-webkit-scrollbar-thumb { background: #c8c6c4; border: 3px solid #fff; border-radius: 8px; }
.s1s-scroll::-webkit-scrollbar-track { background: #fff; }
.s1s-sheetbar { flex: 0 0 35px; height: 35px; display: flex; align-items: flex-end; gap: 2px; padding: 0 6px; background: #f3f2f1; border-top: 1px solid #d2d0ce; }
.s1s-sheet-tabs { display: flex; align-items: flex-end; gap: 2px; overflow-x: auto; scrollbar-width: none; }
.s1s-sheet-tabs::-webkit-scrollbar { display: none; }
.s1s-sheet-tab { display: inline-flex; align-items: center; gap: 6px; height: 31px; padding: 0 14px; border: 1px solid transparent; border-bottom: none; border-radius: 4px 4px 0 0; background: transparent; color: #444; font: 12px 'Segoe UI', 'Microsoft YaHei', sans-serif; cursor: pointer; white-space: nowrap; }
.s1s-sheet-tab:hover { background: #edebe9; }
.s1s-sheet-tab.s1s-active { background: #fff; border-color: #d2d0ce; color: #107c41; font-weight: 600; box-shadow: inset 0 -2px 0 #107c41; }
.s1s-sheet-tab.s1s-closable { padding-right: 8px; }
.s1s-sheet-close { display: inline-flex; align-items: center; justify-content: center; width: 15px; height: 15px; border-radius: 3px; color: #8a8886; font: 11px/1 'Segoe UI', sans-serif; }
.s1s-sheet-close:hover { background: #d2d0ce; color: #a4262c; }
.s1s-sheet-add { width: 28px; height: 31px; border: none; border-radius: 4px 4px 0 0; background: transparent; color: #444; font: 16px 'Segoe UI', sans-serif; cursor: pointer; }
.s1s-sheet-add:hover { background: #edebe9; }
.s1s-sheet-more { margin-left: auto; color: #777; padding: 0 6px 8px; font-size: 14px; }
.s1s-statusbar { flex: 0 0 24px; height: 24px; display: flex; align-items: center; gap: 18px; padding: 0 12px; background: #f3f2f1; border-top: 1px solid #e1dfdd; color: #444; font-size: 11px; }
.s1s-status-text { min-width: 64px; max-width: 45%; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.s1s-agg { white-space: nowrap; color: #333; }
.s1s-agg[hidden] { display: none; }
.s1s-status-spacer { flex: 1; }
.s1s-zoom-label { color: #444; }
.s1s-zoom { width: 84px; accent-color: #107c41; }
`;

  const refs = {};
  const state = {
    workbook: null,
    sel: { ar: 0, ac: 0, fr: 0, fc: 0 },
    cellEls: [],
    letters: [],
    rowHeads: [],
    painted: [],
    activeEl: null,
    tintColEl: null,
    tintRowEl: null,
    maxGridRow: 0,
    dragging: false,
    wrap: false,
    fxExpanded: false,
    fxAuto: false,
    reply: null,
    drafts: new Map(),
  };
  let baseStatus = '就绪';
  let statusTimer = 0;

  const app = el('div');
  app.id = 's1s-app';

  function buildTitleBar() {
    const bar = el('div', 's1s-titlebar');
    const restore = el('button', 's1s-restore', '✕');
    restore.type = 'button';
    restore.title = '还原原页面（Alt+Shift+X）';
    restore.setAttribute('aria-label', '还原原页面');
    restore.tabIndex = -1;
    restore.addEventListener('click', showOriginal);
    bar.append(restore, excelLogo());
    bar.appendChild(el('span', 's1s-file', FILE_NAME));
    bar.appendChild(el('span', 's1s-saved', '已保存到此电脑'));
    bar.appendChild(el('div', 's1s-avatar', '王'));
    return bar;
  }

  function buildRibbon() {
    const ribbon = el('div', 's1s-ribbon');

    const tabs = el('div', 's1s-tabs');
    ['文件', '开始', '插入', '绘图', '页面布局', '公式', '数据', '审阅', '视图', '帮助'].forEach((name) => {
      tabs.appendChild(el('span', 's1s-ribbon-tab' + (name === '开始' ? ' s1s-active' : ''), name));
    });

    const toolbar = el('div', 's1s-toolbar');

    const clipboard = ribbonGroup('剪贴板', [
      toolButton('粘贴', svgIcon(['M5 3.5h6v10H5z', 'M6.5 2h3v3h-3z'])),
      toolButton('剪切', svgIcon(['M4 4l8 8', 'M12 4l-5 5', 'M4.7 12.3a1.8 1.8 0 1 0-2.4-2.4 1.8 1.8 0 0 0 2.4 2.4z', 'M11.7 12.3a1.8 1.8 0 1 0 2.4-2.4 1.8 1.8 0 0 0-2.4 2.4z'])),
      toolButton('复制', svgIcon(['M5 5h7v9H5z', 'M3 2h7v2', 'M3 2v9h2'])),
    ]);

    const fontName = toolButton('字体', '等线');
    fontName.classList.add('s1s-font-name');
    fontName.appendChild(chevron());
    const fontSize = toolButton('字号', '11');
    fontSize.classList.add('s1s-font-size');
    fontSize.appendChild(chevron());
    const bold = toolButton('加粗', 'B');
    bold.classList.add('s1s-font-bold');
    const italic = toolButton('倾斜', 'I');
    italic.classList.add('s1s-font-italic');
    const underline = toolButton('下划线', 'U');
    underline.classList.add('s1s-font-underline');
    const font = ribbonGroup('字体', [fontName, fontSize, bold, italic, underline]);

    const alignLeft = toolButton('左对齐', svgIcon(['M2 4h12', 'M2 7.5h8', 'M2 11h12', 'M2 14h6']));
    alignLeft.classList.add('s1s-tool-on');
    const alignCenter = toolButton('居中', svgIcon(['M2 4h12', 'M4 7.5h8', 'M2 11h12', 'M5 14h6']));
    const alignRight = toolButton('右对齐', svgIcon(['M2 4h12', 'M6 7.5h8', 'M2 11h12', 'M8 14h6']));
    const wrap = toolButton('自动换行（展开全文）', svgIcon(['M3 3.5h10', 'M3 7.5h6', 'M3 11.5h10', 'M10.5 5.5v5', 'M8.8 8.8l1.7 1.7 1.7-1.7']));
    wrap.classList.add('s1s-wrap-btn');
    wrap.setAttribute('aria-pressed', 'false');
    wrap.addEventListener('click', toggleWrap);
    refs.wrapButton = wrap;
    const align = ribbonGroup('对齐方式', [alignLeft, alignCenter, alignRight, wrap]);

    const number = ribbonGroup('数字', [
      toolButton('货币格式', '¥'),
      toolButton('百分比格式', '%'),
      toolButton('千位分隔符', ','),
      toolButton('增加小数位', '.00'),
    ]);

    const style = ribbonGroup('样式', [
      toolButton('边框', svgIcon(['M2.5 2.5h11v11h-11z', 'M2.5 8h11', 'M8 2.5v11'])),
      toolButton('填充', svgIcon(['M3 8.5l5.5-5.5 4.5 4.5-4.5 4.5z', 'M12.5 10c0 1-.7 1.8-1.6 1.8s-1.6-.8-1.6-1.8 1.6-2.2 1.6-2.2 1.6 1.2 1.6 2.2z'])),
      toolButton('筛选', svgIcon(['M2 3h12l-4.6 5v4.8l-2.8-1.4V8z'])),
      toolButton('排序', svgIcon(['M2 4h6', 'M2 8h4', 'M2 12h2', 'M11 3v10', 'M8.5 10.5L11 13l2.5-2.5'])),
    ]);

    toolbar.append(clipboard, divider(), font, divider(), align, divider(), number, divider(), style);
    ribbon.append(tabs, toolbar);
    return ribbon;
  }

  function buildFormulaBar() {
    const bar = el('div', 's1s-formulabar');
    const nameBox = el('div', 's1s-namebox');
    refs.nameBox = el('span', 's1s-name-value', 'A1');
    nameBox.append(refs.nameBox, el('span', 's1s-name-arrow', '▾'));
    refs.formula = el('div', 's1s-formula-text', '');
    const toggle = el('button', 's1s-fx-toggle', '⌄');
    toggle.type = 'button';
    toggle.title = '展开/收起公式栏';
    toggle.setAttribute('aria-label', '展开/收起公式栏');
    toggle.setAttribute('aria-expanded', 'false');
    toggle.tabIndex = -1;
    toggle.addEventListener('click', () => setFormulaExpanded(!state.fxExpanded, false));
    refs.fxToggle = toggle;
    refs.formulaBar = bar;
    bar.append(nameBox, el('div', 's1s-fx', 'fx'), refs.formula, toggle);
    return bar;
  }

  function buildGridArea() {
    const wrap = el('div', 's1s-gridwrap');
    const scroll = el('div', 's1s-scroll');
    scroll.tabIndex = 0;
    const grid = el('div', 's1s-grid');
    grid.id = 's1s-grid';
    scroll.appendChild(grid);
    wrap.appendChild(scroll);
    refs.scroll = scroll;
    refs.grid = grid;
    return wrap;
  }

  function buildSheetBar() {
    const bar = el('div', 's1s-sheetbar');
    refs.tabs = el('div', 's1s-sheet-tabs');
    refs.tabs.setAttribute('role', 'tablist');
    refs.tabs.addEventListener('wheel', (e) => {
      const delta = e.deltaX || e.deltaY;
      if (!delta) return;
      const before = refs.tabs.scrollLeft;
      refs.tabs.scrollLeft = before + delta;
      if (refs.tabs.scrollLeft !== before) e.preventDefault();
    }, { passive: false });
    const add = el('button', 's1s-sheet-add', '+');
    add.type = 'button';
    add.title = '新工作表';
    add.setAttribute('aria-label', '新工作表');
    add.tabIndex = -1;
    const more = el('span', 's1s-sheet-more', '»');
    bar.append(refs.tabs, add, more);
    return bar;
  }

  function buildStatusBar() {
    const bar = el('div', 's1s-statusbar');
    refs.statusText = el('span', 's1s-status-text', '就绪');
    refs.agg = el('span', 's1s-agg');
    refs.agg.hidden = true;
    const spacer = el('span', 's1s-status-spacer');
    const zoomLabel = el('span', 's1s-zoom-label', '100%');
    const zoom = document.createElement('input');
    zoom.type = 'range';
    zoom.className = 's1s-zoom';
    zoom.min = '50';
    zoom.max = '200';
    zoom.value = '100';
    zoom.setAttribute('aria-label', '缩放');
    zoom.addEventListener('input', () => {
      zoomLabel.textContent = zoom.value + '%';
    });
    bar.append(refs.statusText, refs.agg, spacer, zoomLabel, zoom);
    return bar;
  }

  // ---------------------------------------------------------------------------
  // Rendering and selection.
  // ---------------------------------------------------------------------------

  function currentSheet() {
    return state.workbook.sheets[state.workbook.active];
  }

  function columnLetter(index) {
    let n = index + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function cellName(row, column) {
    return columnLetter(column) + (row + 1);
  }

  function selectionRect() {
    const s = state.sel;
    return {
      r0: Math.min(s.ar, s.fr),
      r1: Math.max(s.ar, s.fr),
      c0: Math.min(s.ac, s.fc),
      c1: Math.max(s.ac, s.fc),
    };
  }

  function rawCell(row, column) {
    const sheet = currentSheet();
    if (row === 0) return sheet.columns[column] ? sheet.columns[column].label : '';
    const data = sheet.rows[row - 1];
    if (!data) return '';
    if (data.reply && sheet.columns[column] && sheet.columns[column].key === 'content') {
      return state.drafts.get(sheet.id) || '';
    }
    const value = data.cells[column];
    return value === undefined || value === null ? '' : String(value);
  }

  function dataRow(gridRow) {
    return gridRow > 0 ? currentSheet().rows[gridRow - 1] || null : null;
  }

  function paintSelection() {
    state.painted.forEach((td) => {
      td.classList.remove('s1s-selected');
      td.style.boxShadow = '';
    });
    state.painted.length = 0;
    if (state.activeEl) state.activeEl.classList.remove('s1s-active');
    state.activeEl = null;
    if (state.tintColEl) state.tintColEl.classList.remove('s1s-head-active');
    if (state.tintRowEl) state.tintRowEl.classList.remove('s1s-head-active');
    state.tintColEl = null;
    state.tintRowEl = null;

    const rect = selectionRect();
    for (let r = rect.r0; r <= rect.r1; r += 1) {
      const cells = state.cellEls[r];
      if (!cells) continue;
      for (let c = rect.c0; c <= rect.c1; c += 1) {
        const td = cells[c];
        if (!td) continue;
        td.classList.add('s1s-selected');
        const edges = [];
        if (r === rect.r0) edges.push('inset 0 2px 0 #107c41');
        if (r === rect.r1) edges.push('inset 0 -2px 0 #107c41');
        if (c === rect.c0) edges.push('inset 2px 0 0 #107c41');
        if (c === rect.c1) edges.push('inset -2px 0 0 #107c41');
        if (edges.length) td.style.boxShadow = edges.join(', ');
        state.painted.push(td);
      }
    }

    const active = state.cellEls[state.sel.fr] && state.cellEls[state.sel.fr][state.sel.fc];
    if (active) {
      active.classList.add('s1s-active');
      state.activeEl = active;
    }

    const tintCol = state.letters[state.sel.fc];
    if (tintCol) {
      tintCol.classList.add('s1s-head-active');
      state.tintColEl = tintCol;
    }
    const tintRow = state.rowHeads[state.sel.fr];
    if (tintRow) {
      tintRow.classList.add('s1s-head-active');
      state.tintRowEl = tintRow;
    }
  }

  function updateStatus() {
    const rect = selectionRect();
    let count = 0;
    let sum = 0;

    for (let r = rect.r0; r <= rect.r1; r += 1) {
      for (let c = rect.c0; c <= rect.c1; c += 1) {
        const value = parseNumeric(rawCell(r, c));
        if (value !== null) {
          count += 1;
          sum += value;
        }
      }
    }

    if (count === 0) {
      refs.agg.hidden = true;
      refs.agg.textContent = '';
      return;
    }

    refs.agg.hidden = false;
    refs.agg.textContent = '平均值: ' + nfAgg.format(sum / count) +
      '  计数: ' + count +
      '  求和: ' + nfAgg.format(sum);
  }

  function parseNumeric(value) {
    if (typeof value !== 'string') return null;
    let s = value.replace(/[¥￥,\s]/g, '');
    if (!s) return null;
    let scale = 1;
    if (s.endsWith('%')) {
      s = s.slice(0, -1);
      scale = 0.01;
    }
    if (!/^-?\d+(\.\d+)?$/.test(s)) return null;
    return parseFloat(s) * scale;
  }

  function updateFormulaBar() {
    const sheet = currentSheet();
    const rect = selectionRect();
    if (state.reply) {
      const column = replyColumn(sheet);
      refs.nameBox.textContent = column === -1 ? '' : cellName(state.reply.rowIndex, column);
      refs.formula.textContent = state.reply.textarea.value;
      refs.formula.scrollTop = 0;
      return;
    }
    refs.nameBox.textContent = rect.r0 === rect.r1 && rect.c0 === rect.c1
      ? cellName(rect.r0, rect.c0)
      : cellName(rect.r0, rect.c0) + ':' + cellName(rect.r1, rect.c1);

    let fx = '';
    if (state.sel.fr === 0) {
      const column = sheet.columns[state.sel.fc];
      fx = column ? column.label : '';
    } else {
      const row = sheet.rows[state.sel.fr - 1];
      const column = sheet.columns[state.sel.fc];
      if (row && column) {
        fx = row.formulas && row.formulas[column.key] ? row.formulas[column.key] : rawCell(state.sel.fr, state.sel.fc);
      }
    }
    refs.formula.textContent = fx;
    refs.formula.scrollTop = 0;
  }

  // The formula bar doubles as a reading pane: opening it shows the full cell
  // text instead of the single-line ellipsis.
  function setFormulaExpanded(expanded, auto) {
    state.fxExpanded = !!expanded;
    state.fxAuto = !!expanded && !!auto;
    refs.formulaBar.classList.toggle('s1s-fx-open', state.fxExpanded);
    refs.fxToggle.textContent = state.fxExpanded ? '⌃' : '⌄';
    refs.fxToggle.setAttribute('aria-expanded', String(state.fxExpanded));
    refs.fxToggle.title = state.fxExpanded ? '收起公式栏' : '展开公式栏';
  }

  function autoExpandFormula() {
    if (state.wrap) return;
    if (state.fxAuto) setFormulaExpanded(false, false);
    if (refs.formula.scrollWidth > refs.formula.clientWidth + 1) {
      setFormulaExpanded(true, true);
      ensureVisible(state.sel.fr, state.sel.fc);
    }
  }

  function updateUi() {
    updateFormulaBar();
    updateStatus();
  }

  function ensureVisible(row, column) {
    const td = state.cellEls[row] && state.cellEls[row][column];
    if (!td) return;
    const cell = td.getBoundingClientRect();
    const view = refs.scroll.getBoundingClientRect();
    const topGuard = view.top + 48;
    // A row taller than the viewport can never fit; keep its top (the start of
    // the post) on screen instead of aligning its bottom.
    if (cell.top < topGuard || cell.height > view.height - 48) refs.scroll.scrollTop -= topGuard - cell.top;
    else if (cell.bottom > view.bottom) refs.scroll.scrollTop += cell.bottom - view.bottom;
    if (cell.left < view.left) refs.scroll.scrollLeft -= view.left - cell.left;
    else if (cell.right > view.right) refs.scroll.scrollLeft += cell.right - view.right;
  }

  function clampPosition(row, column) {
    const sheet = currentSheet();
    return {
      r: Math.max(0, Math.min(state.maxGridRow, row)),
      c: Math.max(0, Math.min(sheet.columns.length - 1, column)),
    };
  }

  function setSelection(row, column, resetAnchor) {
    const p = clampPosition(row, column);
    state.sel.fr = p.r;
    state.sel.fc = p.c;
    if (resetAnchor !== false) {
      state.sel.ar = p.r;
      state.sel.ac = p.c;
    }
    paintSelection();
    updateUi();
    ensureVisible(p.r, p.c);
  }

  function renderSheet(resetSelection = true) {
    endReply(true);
    const prevSel = state.sel;
    if (state.fxAuto) setFormulaExpanded(false, false);
    const sheet = currentSheet();
    const total = 46 + sheet.columns.reduce((sum, column) => sum + column.width, 0);
    const table = el('table', 's1s-grid-table');
    if (state.wrap) table.classList.add('s1s-wrap');
    table.style.width = total + 'px';
    table.style.minWidth = total + 'px';

    const colgroup = document.createElement('colgroup');
    const gutter = document.createElement('col');
    gutter.style.width = '46px';
    colgroup.appendChild(gutter);
    sheet.columns.forEach((column) => {
      const c = document.createElement('col');
      c.style.width = column.width + 'px';
      colgroup.appendChild(c);
    });
    table.appendChild(colgroup);

    const tbody = document.createElement('tbody');
    const cellEls = [];
    const letters = [];
    const rowHeads = [];

    const lettersTr = el('tr', 's1s-letters');
    lettersTr.appendChild(el('td', 's1s-corner', ''));
    sheet.columns.forEach((column, index) => {
      const td = el('td', 's1s-letter', columnLetter(index));
      letters.push(td);
      lettersTr.appendChild(td);
    });
    tbody.appendChild(lettersTr);

    const labelsTr = el('tr', 's1s-labels');
    const labelHead = el('td', 's1s-rownum', '1');
    rowHeads[0] = labelHead;
    labelsTr.appendChild(labelHead);
    const labelCells = [];
    sheet.columns.forEach((column, index) => {
      const td = el('td', 's1s-cell s1s-labelcell', column.label);
      if (column.align === 'right') td.classList.add('s1s-num');
      else if (column.align === 'center') td.classList.add('s1s-center');
      td.dataset.r = '0';
      td.dataset.c = String(index);
      labelCells.push(td);
      labelsTr.appendChild(td);
    });
    cellEls[0] = labelCells;
    tbody.appendChild(labelsTr);

    sheet.rows.forEach((row, rowIndex) => {
      const gridRow = rowIndex + 1;
      const tr = el('tr');
      const rowHead = el('td', 's1s-rownum', String(gridRow + 1));
      rowHeads[gridRow] = rowHead;
      tr.appendChild(rowHead);

      const cells = [];
      sheet.columns.forEach((column, columnIndex) => {
        const value = row.cells[columnIndex] === undefined || row.cells[columnIndex] === null
          ? ''
          : String(row.cells[columnIndex]);
        const display = !state.wrap && value.length > MAX_DISPLAY
          ? value.slice(0, MAX_DISPLAY) + '…'
          : value;
        const td = el('td', 's1s-cell');
        if (row.reply && column.key === 'content') {
          td.classList.add('s1s-reply-cell');
          paintReplyCell(td, sheet);
        } else {
          td.textContent = display;
        }
        if (column.align === 'right') td.classList.add('s1s-num');
        else if (column.align === 'center') td.classList.add('s1s-center');
        if (row.href) {
          // Titles stay plain text; only the pager keeps the link look.
          if (row.hrefKind === 'next' ? column.key === 'index' : column.key === 'title') {
            td.classList.add(row.hrefKind === 'next' ? 's1s-link' : 's1s-nav');
          }
        }
        td.dataset.r = String(gridRow);
        td.dataset.c = String(columnIndex);
        cells.push(td);
        tr.appendChild(td);
      });

      cellEls[gridRow] = cells;
      tbody.appendChild(tr);
    });

    table.appendChild(tbody);
    refs.grid.replaceChildren(table);

    // Row heights differ in wrap mode, so measure the real table before
    // padding the visible area with blank rows.
    const spare = refs.scroll.clientHeight - table.offsetHeight;
    const fillerRows = Math.max(0, Math.ceil(spare / 23));
    for (let i = 0; i < fillerRows; i += 1) {
      const gridRow = sheet.rows.length + 1 + i;
      const tr = el('tr');
      const rowHead = el('td', 's1s-rownum', String(gridRow + 1));
      rowHeads[gridRow] = rowHead;
      tr.appendChild(rowHead);
      const cells = [];
      for (let c = 0; c < sheet.columns.length; c += 1) {
        const td = el('td', 's1s-cell');
        td.dataset.r = String(gridRow);
        td.dataset.c = String(c);
        cells.push(td);
        tr.appendChild(td);
      }
      cellEls[gridRow] = cells;
      tbody.appendChild(tr);
    }

    state.cellEls = cellEls;
    state.letters = letters;
    state.rowHeads = rowHeads;
    const maxRow = sheet.rows.length + fillerRows;
    const maxCol = sheet.columns.length - 1;
    state.maxGridRow = maxRow;
    state.painted = [];
    state.activeEl = null;
    state.tintColEl = null;
    state.tintRowEl = null;
    state.sel = resetSelection
      ? { ar: 0, ac: 0, fr: 0, fc: 0 }
      : {
          ar: Math.min(prevSel.ar, maxRow),
          ac: Math.min(prevSel.ac, maxCol),
          fr: Math.min(prevSel.fr, maxRow),
          fc: Math.min(prevSel.fc, maxCol),
        };
    paintSelection();
    updateUi();
    ensureVisible(state.sel.fr, state.sel.fc);
  }

  function renderTabs() {
    const fragment = document.createDocumentFragment();
    state.workbook.sheets.forEach((sheet, index) => {
      const button = el('button', 's1s-sheet-tab', sheet.name);
      button.type = 'button';
      button.setAttribute('role', 'tab');
      button.setAttribute('aria-selected', String(index === state.workbook.active));
      if (index === state.workbook.active) button.classList.add('s1s-active');
      button.addEventListener('click', () => activateSheet(index));
      if (sheet.transient) {
        button.classList.add('s1s-closable');
        button.title = sheet.name + '（中键关闭）';
        const close = el('span', 's1s-sheet-close', '×');
        close.setAttribute('role', 'button');
        close.setAttribute('aria-label', '关闭 ' + sheet.name);
        close.title = '关闭工作表';
        close.addEventListener('click', (e) => {
          e.stopPropagation();
          closeSheet(sheet);
        });
        button.appendChild(close);
        button.addEventListener('auxclick', (e) => {
          if (e.button === 1) {
            e.preventDefault();
            closeSheet(sheet);
          }
        });
      }
      fragment.appendChild(button);
    });
    refs.tabs.replaceChildren(fragment);

    // Overflowing tabs must never hide the active sheet.
    const active = refs.tabs.querySelector('.s1s-sheet-tab.s1s-active');
    if (active && refs.tabs.clientWidth) {
      const strip = refs.tabs.getBoundingClientRect();
      const box = active.getBoundingClientRect();
      if (box.left < strip.left) refs.tabs.scrollLeft -= strip.left - box.left;
      else if (box.right > strip.right) refs.tabs.scrollLeft += box.right - strip.right;
    }
  }

  function activateSheet(index) {
    if (index < 0 || index >= state.workbook.sheets.length) return;
    state.workbook.active = index;
    renderTabs();
    renderSheet();
  }

  function closeSheet(sheet) {
    const sheets = state.workbook.sheets;
    const index = sheets.indexOf(sheet);
    if (index === -1 || !sheet.transient) return;
    const active = state.workbook.active;
    sheets.splice(index, 1);
    state.workbook.active = index < active
      ? active - 1
      : index === active
        ? Math.min(index, sheets.length - 1)
        : active;
    activateSheet(state.workbook.active);
  }

  function addSheet(sheet, afterId) {
    sheet.transient = true;
    const sheets = state.workbook.sheets;
    const existing = sheets.findIndex((s) => s.id === sheet.id);
    if (existing !== -1) {
      sheets[existing] = sheet;
      activateSheet(existing);
      return;
    }
    const anchor = sheets.findIndex((s) => s.id === afterId);
    const insertAt = anchor === -1 ? sheets.length : anchor + 1;
    sheets.splice(insertAt, 0, sheet);
    activateSheet(insertAt);
  }

  // ---------------------------------------------------------------------------
  // Status bar.
  // ---------------------------------------------------------------------------

  function setBaseStatus(text) {
    baseStatus = text;
    if (!statusTimer) refs.statusText.textContent = text;
  }

  function flashStatus(text, ms) {
    clearTimeout(statusTimer);
    refs.statusText.textContent = text;
    statusTimer = window.setTimeout(() => {
      statusTimer = 0;
      refs.statusText.textContent = baseStatus;
    }, ms);
  }

  // ---------------------------------------------------------------------------
  // Actions.
  // ---------------------------------------------------------------------------

  function toggleWrap() {
    state.wrap = !state.wrap;
    refs.wrapButton.classList.toggle('s1s-tool-on', state.wrap);
    refs.wrapButton.setAttribute('aria-pressed', String(state.wrap));
    refs.wrapButton.title = state.wrap ? '恢复紧凑单元格' : '自动换行（展开全文）';
    setFormulaExpanded(false, false);
    renderSheet(false);
    flashStatus(state.wrap ? '单元格已展开，显示全文' : '已恢复紧凑单元格', 1400);
  }

  // A challenge only clears as a real document: the slider sets the WAF cookie
  // and the page then redirects to the URL that was asked for. Fetching would
  // only hit the challenge again, so give the URL back to the browser.
  function openChallenge(url) {
    setBaseStatus('站点要求人机验证，正在打开验证页…');
    location.assign(url);
  }

  async function follow(row) {
    if (!row || !row.href) return;

    let url;
    try {
      url = new URL(row.href, location.href);
    } catch {
      return;
    }
    if (url.protocol !== 'https:' && url.protocol !== 'http:') return;

    const anchorId = currentSheet().id;
    const anchorName = currentSheet().name;
    setBaseStatus('正在加载…');
    try {
      const doc = await fetchDoc(url.href);
      if (isChallenge(doc)) {
        openChallenge(url.href);
        return;
      }

      if (row.hrefKind === 'next') {
        const page = pageNumber(url.href);
        const sheet = padSheet(readForum(doc, url.href));
        sheet.id = anchorId + '-page-' + page;
        sheet.name = anchorName + ' 第' + page + '页';
        addSheet(sheet, anchorId);
      } else if (row.hrefKind === 'forum') {
        const board = padSheet(readEntry(doc, url.href));
        const fid = (url.href.match(/forum-(\d+)/) || [])[1];
        board.id = 'board-' + (fid || Date.now());
        board.name = textOf(doc.querySelector('h1.xs2 a')) || textOf(doc.querySelector('h1 a')) || '版面';
        addSheet(board, anchorId);
      } else {
        const tid = threadIdFromUrl(url.href);
        const sheet = padSheet(readThread(doc, url.href));
        sheet.id = tid ? 'thread-' + tid : 'thread-' + Date.now();
        if (tid) sheet.name = '#' + tid;
        addSheet(sheet, anchorId);
      }
      setBaseStatus('就绪');
    } catch {
      setBaseStatus('无法加载: ' + url.href);
    }
  }

  function pageNumber(url) {
    try {
      const parsed = new URL(url, location.href);
      const page = parsed.searchParams.get('page');
      if (page && /^\d+$/.test(page)) return page;
      const filePage = parsed.pathname.match(/forum-\d+-(\d+)\.html$/);
      if (filePage) return filePage[1];
    } catch {
      // Fall through to the tab count.
    }
    const pages = state.workbook.sheets.filter((s) => /-page-\d+$/.test(s.id)).length;
    return String(pages + 2);
  }

  function threadIdFromUrl(url) {
    const match = String(url).match(/thread-(\d+)-/i) || String(url).match(/[?&]tid=(\d+)/i);
    return match ? match[1] : '';
  }

  function selectionToTsv() {
    const rect = selectionRect();
    const lines = [];
    for (let r = rect.r0; r <= rect.r1; r += 1) {
      const values = [];
      for (let c = rect.c0; c <= rect.c1; c += 1) {
        values.push(rawCell(r, c).replace(/\t/g, ' ').replace(/\r?\n/g, ' '));
      }
      lines.push(values.join('\t'));
    }
    return lines.join('\n');
  }

  async function copySelection() {
    const text = selectionToTsv();
    let copied = false;

    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        copied = true;
      }
    } catch {
      copied = false;
    }

    if (!copied) {
      const area = document.createElement('textarea');
      area.value = text;
      area.setAttribute('readonly', '');
      area.style.cssText = 'position:fixed;top:0;left:-9999px;opacity:0;';
      document.body.appendChild(area);
      area.select();
      try {
        copied = document.execCommand('copy');
      } catch {
        copied = false;
      }
      area.remove();
    }

    flashStatus(copied ? '已复制' : '复制失败', 1200);
  }

  // ---------------------------------------------------------------------------
  // Reply row. The composer lives inside a cell so the workbook keeps its
  // shape; Ctrl/Cmd+Enter posts through the thread's own fast-reply form.
  // ---------------------------------------------------------------------------

  function replyColumn(sheet) {
    return sheet.columns.findIndex((column) => column.key === 'content');
  }

  function paintReplyCell(td, sheet) {
    const draft = state.drafts.get(sheet.id) || '';
    td.replaceChildren();
    if (draft) {
      td.textContent = draft;
      td.classList.add('s1s-reply-draft');
      td.title = draft;
    } else {
      td.classList.remove('s1s-reply-draft');
      td.removeAttribute('title');
      const hint = el('span', 's1s-reply-hint', REPLY_HINT);
      hint.title = 'Ctrl+Enter（⌘+Enter）发表，Esc 收起';
      td.appendChild(hint);
    }
  }

  function growReplyBox(textarea) {
    textarea.style.height = 'auto';
    textarea.style.height = Math.max(22, textarea.scrollHeight) + 'px';
  }

  function beginReply(rowIndex, initial) {
    const sheet = currentSheet();
    if (!sheet.thread) {
      flashStatus('当前页面没有可用的回复入口', 1800);
      return;
    }
    if (state.reply) {
      if (state.reply.sheetId === sheet.id && state.reply.rowIndex === rowIndex) {
        state.reply.textarea.focus();
        return;
      }
      endReply(true);
    }

    const column = replyColumn(sheet);
    const td = column === -1 ? null : state.cellEls[rowIndex] && state.cellEls[rowIndex][column];
    if (!td) return;

    setSelection(rowIndex, column);
    const draft = state.drafts.get(sheet.id) || '';
    const textarea = document.createElement('textarea');
    textarea.className = 's1s-reply-input';
    textarea.setAttribute('aria-label', '回复内容');
    textarea.rows = 1;
    textarea.spellcheck = false;
    textarea.value = initial ? initial : draft;
    const send = el('button', 's1s-reply-send', '发送');
    send.type = 'button';
    send.setAttribute('aria-label', '发送回复');
    send.title = '发表（Ctrl+Enter / ⌘+Enter）';
    send.addEventListener('click', (e) => {
      e.preventDefault();
      submitReply();
    });
    const box = el('div', 's1s-reply-box');
    box.append(textarea, send);
    td.replaceChildren(box);
    td.classList.add('s1s-editing');
    state.reply = { sheetId: sheet.id, rowIndex, td, textarea, button: send, sending: false };
    if (textarea.value) state.drafts.set(sheet.id, textarea.value);
    growReplyBox(textarea);
    textarea.addEventListener('input', onReplyInput);
    textarea.addEventListener('keydown', onReplyKeyDown);
    textarea.focus();
    textarea.setSelectionRange(textarea.value.length, textarea.value.length);
    updateFormulaBar();
    setBaseStatus('输入');
    ensureVisible(rowIndex, column);
  }

  function endReply(keep) {
    const reply = state.reply;
    if (!reply) return;
    const text = reply.textarea.value;
    if (keep) {
      if (text.trim()) state.drafts.set(reply.sheetId, text);
      else state.drafts.delete(reply.sheetId);
    }
    state.reply = null;
    if (reply.td.isConnected) {
      const sheet = state.workbook.sheets.find((s) => s.id === reply.sheetId);
      reply.td.classList.remove('s1s-editing', 's1s-reply-sending');
      if (sheet) paintReplyCell(reply.td, sheet);
      else reply.td.replaceChildren();
    }
    if (state.fxAuto) setFormulaExpanded(false, false);
    setBaseStatus('就绪');
    updateFormulaBar();
  }

  function onReplyInput() {
    const reply = state.reply;
    if (!reply) return;
    state.drafts.set(reply.sheetId, reply.textarea.value);
    growReplyBox(reply.textarea);
    updateFormulaBar();
    ensureVisible(reply.rowIndex, replyColumn(currentSheet()));
  }

  function onReplyKeyDown(e) {
    if (e.isComposing) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      endReply(true);
      flashStatus('已收起草稿', 1200);
      refs.scroll.focus({ preventScroll: true });
      return;
    }
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      submitReply();
    }
  }

  async function submitReply() {
    const reply = state.reply;
    if (!reply || reply.sending) return;
    const sheet = currentSheet();
    if (!sheet.thread) {
      flashStatus('当前页面没有可用的回复入口', 1800);
      return;
    }
    const message = reply.textarea.value.trim();
    if (!message) {
      flashStatus('回复内容不能为空', 1600);
      reply.textarea.focus();
      return;
    }

    reply.sending = true;
    reply.textarea.readOnly = true;
    reply.button.disabled = true;
    reply.td.classList.add('s1s-reply-sending');
    setBaseStatus('正在发表…');

    let target;
    try {
      target = await postReply(sheet, message);
    } catch (error) {
      reply.sending = false;
      reply.textarea.readOnly = false;
      reply.button.disabled = false;
      reply.td.classList.remove('s1s-reply-sending');
      setBaseStatus('就绪');
      flashStatus('回复失败：' + (error && error.message ? error.message : '网络错误'), 5000);
      if (state.reply) state.reply.textarea.focus();
      return;
    }

    state.drafts.delete(sheet.id);
    endReply(false);
    flashStatus('回复已发表', 2000);
    await refreshThreadSheet(sheet, target || sheet.thread.url, message);
  }

  async function postReply(sheet, message) {
    const info = sheet.thread;
    const body = new URLSearchParams();
    Object.entries(info.fields || {}).forEach(([key, value]) => body.set(key, value));
    if (!body.has('subject')) body.set('subject', '');
    body.set('message', message);

    const response = await fetch(info.action, {
      method: 'POST',
      credentials: 'include',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8' },
      body,
    });
    const html = await response.text();
    const doc = new DOMParser().parseFromString(html, 'text/html');
    if (isChallenge(doc)) {
      // A POST response cannot be shown as a document, and reloading the
      // workbook would discard the draft. Open the thread in a new tab so the
      // challenge renders there; the WAF cookie it sets also unblocks the
      // retry, which keeps this workbook and its cell draft. No noopener: the
      // returned handle is the only way to detect a blocked popup.
      if (!window.open(info.url, '_blank')) {
        throw new Error('站点要求人机验证，请先切回原论坛完成验证（草稿会丢失）');
      }
      throw new Error('站点要求人机验证，已在新标签页打开，验证后重新发表');
    }
    if (!response.ok) throw new Error('HTTP ' + response.status);
    const failure = postError(html);
    if (failure) throw new Error(failure);
    return replyTarget(html, response.redirected ? response.url : info.url);
  }

  function postError(html) {
    if (!html) return '';
    const body = html.trim();
    if (body.startsWith('{')) {
      try {
        const data = JSON.parse(body);
        if (data && (data.error || data.message)) return String(data.error || data.message).slice(0, 160);
      } catch {
        // Not a JSON response.
      }
    }
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const box = doc.querySelector('#messagetext.alert_error, .alert_error');
    return box ? textOf(box).slice(0, 160) : '';
  }

  // Discuz answers a successful reply with a redirect page (meta refresh or a
  // "点击这里返回" link); follow it so the sheet can show the new floor.
  function replyTarget(html, fallback) {
    if (!html) return fallback;
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const refresh = doc.querySelector('meta[http-equiv="refresh" i]');
    if (refresh) {
      const match = (refresh.getAttribute('content') || '').match(/url=([^;]+)/i);
      if (match) return absoluteUrl(match[1].trim().replace(/^['"]|['"]$/g, ''), fallback);
    }
    const link = doc.querySelector('#messagetext a[href], .alert_right a[href]');
    if (link) return absoluteUrl(link.getAttribute('href'), fallback);
    const source = doc.documentElement ? doc.documentElement.innerHTML : html;
    const script = source.match(/(?:location\.href|location\.replace)\s*(?:=|\()\s*['"]([^'"]*(?:viewthread|thread-)[^'"]*)['"]/i);
    return script ? absoluteUrl(script[1], fallback) : fallback;
  }

  async function refreshThreadSheet(sheet, url, message) {
    if (!url) return;
    let fresh;
    try {
      const doc = await fetchDoc(url);
      if (isChallenge(doc)) return;
      fresh = readThread(doc, url);
    } catch {
      return;
    }
    sheet.rows = fresh.rows;
    if (fresh.thread) sheet.thread = fresh.thread;
    if (currentSheet() !== sheet) return;

    const needle = message.replace(/\s+/g, ' ').trim().slice(0, 12);
    const found = needle && fresh.rows.some((row) => !row.reply && String(row.cells[3] || '').includes(needle));
    renderSheet(false);
    let gridRow = -1;
    if (found) {
      let last = fresh.rows.length - 1;
      while (last >= 0 && fresh.rows[last].reply) last -= 1;
      gridRow = last + 1;
    } else {
      const replyIndex = fresh.rows.findIndex((row) => row.reply);
      if (replyIndex !== -1) gridRow = replyIndex + 1;
    }
    if (gridRow > 0) setSelection(gridRow, replyColumn(sheet));
  }

  // ---------------------------------------------------------------------------
  // Grid events.
  // ---------------------------------------------------------------------------

  function cellFromEvent(e) {
    const target = e.target;
    if (!target || !target.closest) return null;
    const td = target.closest('td[data-r]');
    if (!td) return null;
    return { r: Number(td.dataset.r), c: Number(td.dataset.c) };
  }

  function onGridMouseDown(e) {
    if (e.button !== 0) return;
    if (e.target && e.target.closest && e.target.closest('textarea, input, button, .s1s-inline-img')) return;
    const pos = cellFromEvent(e);
    if (!pos) return;
    if (state.reply) {
      const td = e.target && e.target.closest ? e.target.closest('td') : null;
      if (td === state.reply.td) {
        e.preventDefault();
        state.reply.textarea.focus();
        return;
      }
      endReply(true);
    }
    e.preventDefault();

    const row = dataRow(pos.r);
    // The reply row is a form in disguise: one click opens its cell editor.
    if (row && row.reply) {
      beginReply(pos.r);
      return;
    }
    refs.scroll.focus({ preventScroll: true });

    if ((e.metaKey || e.ctrlKey) && row && row.href) {
      setSelection(pos.r, pos.c);
      follow(row);
      return;
    }

    state.dragging = true;
    setSelection(pos.r, pos.c);
    // Linked rows navigate on double-click; expanding here would move the
    // grid between the two clicks, so only inert cells open the reading pane.
    if (!row || !row.href) autoExpandFormula();
  }

  function onGridMouseMove(e) {
    if (!state.dragging) return;
    const pos = cellFromEvent(e);
    if (!pos) return;
    if (pos.r === state.sel.fr && pos.c === state.sel.fc) return;
    setSelection(pos.r, pos.c, false);
  }

  function onGridDblClick(e) {
    const pos = cellFromEvent(e);
    if (!pos) return;
    const row = dataRow(pos.r);
    if (row && row.reply) beginReply(pos.r);
    else if (row && row.href) follow(row);
  }

  function lastUsedColumn(row) {
    const sheet = currentSheet();
    for (let c = sheet.columns.length - 1; c >= 0; c -= 1) {
      if (rawCell(row, c) !== '') return c;
    }
    return 0;
  }

  function onAppKeyDown(e) {
    if (!e.target || !e.target.closest) return;
    if (e.target.closest('input, textarea, select, button, a')) return;

    const s = state.sel;
    let handled = true;

    // Typing on a selected reply cell starts the in-cell editor with that
    // character, the way a spreadsheet replaces a cell's content.
    const activeRow = dataRow(s.fr);
    if (activeRow && activeRow.reply && e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      beginReply(s.fr, e.key);
      return;
    }

    switch (e.key) {
      case 'ArrowUp':
        setSelection(s.fr - 1, s.fc);
        break;
      case 'ArrowDown':
        setSelection(s.fr + 1, s.fc);
        break;
      case 'ArrowLeft':
        setSelection(s.fr, s.fc - 1);
        break;
      case 'ArrowRight':
        setSelection(s.fr, s.fc + 1);
        break;
      case 'Tab':
        setSelection(s.fr, s.fc + (e.shiftKey ? -1 : 1));
        break;
      case 'Home':
        setSelection(e.metaKey || e.ctrlKey ? 0 : s.fr, 0);
        break;
      case 'End':
        setSelection(s.fr, lastUsedColumn(s.fr));
        break;
      case 'PageDown':
        setSelection(s.fr + 10, s.fc);
        break;
      case 'PageUp':
        setSelection(s.fr - 10, s.fc);
        break;
      case 'Enter': {
        const row = dataRow(s.fr);
        if (row && row.href) follow(row);
        else if (row && row.reply) beginReply(s.fr);
        else setSelection(s.fr + 1, s.fc);
        break;
      }
      case 'c':
      case 'C':
        if (!(e.metaKey || e.ctrlKey)) {
          handled = false;
          break;
        }
        copySelection();
        break;
      case 'Escape':
        if (!state.fxExpanded) {
          handled = false;
          break;
        }
        setFormulaExpanded(false, false);
        break;
      default:
        handled = false;
    }

    if (handled) e.preventDefault();
  }

  function bindGridEvents() {
    refs.scroll.addEventListener('mousedown', onGridMouseDown);
    refs.scroll.addEventListener('mousemove', onGridMouseMove);
    refs.scroll.addEventListener('dblclick', onGridDblClick);
    window.addEventListener('mouseup', () => {
      state.dragging = false;
    }, true);
    app.addEventListener('keydown', onAppKeyDown);
  }

  // ---------------------------------------------------------------------------
  // Mount.
  // ---------------------------------------------------------------------------

  app.append(
    buildTitleBar(),
    buildRibbon(),
    buildFormulaBar(),
    buildGridArea(),
    buildSheetBar(),
    buildStatusBar()
  );

  const entry = readEntry(document);
  const sheets = [summarySheet(), detailSheet(), supplierSheet(), entry].map(padSheet);
  if (document.querySelector('#postlist')) {
    const directTid = threadIdFromUrl(location.href);
    const direct = padSheet(readThread(document, location.href));
    direct.id = directTid ? 'thread-' + directTid : 'thread-direct';
    direct.name = directTid ? '#' + directTid : '帖子';
    const forumIndex = sheets.findIndex((s) => s.id === 'forum');
    sheets.splice(forumIndex === -1 ? sheets.length : forumIndex + 1, 0, direct);
  }
  state.workbook = {
    file: FILE_NAME,
    sheets,
    active: 0,
  };

  document.title = DOC_TITLE;
  document.head.querySelectorAll('link[rel~="icon"]').forEach((link) => link.remove());
  document.head.appendChild(Object.assign(document.createElement('link'), { rel: 'icon', type: 'image/svg+xml', href: FAVICON }));

  const style = el('style');
  style.id = 's1s-style';
  style.textContent = CSS;
  document.head.appendChild(style);

  const hidden = el('div');
  hidden.id = 's1s-original';
  hidden.hidden = true;
  hidden.replaceChildren(...document.body.childNodes);
  document.body.replaceChildren(hidden, app);

  bindGridEvents();
  renderTabs();
  renderSheet();
  if (entry.id !== 'boards') loadBoardIndex(entry).catch(() => {});
  setBaseStatus('就绪');

  window.addEventListener('keydown', onEscapeKey, true);
})();
