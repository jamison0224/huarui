/* 华瑞对账单工作台 —— 纯前端实现
 * 数据保存在浏览器 localStorage，可离线录入；
 * 导出使用 exporter.js 直接改写 Excel 模板，无需任何后端服务。
 */
(function () {
  'use strict';

  // 客户演示资料；商品下拉选项只读取用户建立的商品档案。
  var PRESET_CUSTOMERS = ['示例客户有限公司'];
  var SPECS = [25, 50, 100];
  // 清理旧版本首次启动时写入的演示商品，避免它们继续作为固定选项出现。
  var LEGACY_PRESET_PRODUCTS = [
    { name: '合成型光亮剂', code: 'HR318', spec: 50, price: 0 },
    { name: '合成型除蜡剂', code: 'HR308', spec: 25, price: 0 },
    { name: '合成型除油剂', code: 'HR302', spec: 50, price: 0 }
  ];
  var KEY = { customers: 'hr.customers', products: 'hr.products', bills: 'hr.bills', draft: 'hr.draft', productMigration: 'hr.products.catalog-only-v1' };

  var $ = function (s) { return document.querySelector(s); };
  var today = new Date().toISOString().slice(0, 10);

  // ---------------- 存储 ----------------
  function read(key, fallback) {
    try {
      var v = JSON.parse(localStorage.getItem(key));
      return v === null || v === undefined ? fallback : v;
    } catch (e) { return fallback; }
  }
  function write(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); }
    catch (e) { toast('本机存储写入失败：' + e.message); }
  }

  var customers = read(KEY.customers, PRESET_CUSTOMERS.map(function (n) { return { name: n, address: '' }; }));
  var products = read(KEY.products, []);
  var bills = read(KEY.bills, []);
  var editingCustomerIndex = -1;
  write(KEY.customers, customers);
  if (localStorage.getItem(KEY.productMigration) !== '1') {
    products = products.filter(function (p) {
      return !LEGACY_PRESET_PRODUCTS.some(function (seed) {
        return p.name === seed.name && p.code === seed.code && Number(p.spec) === seed.spec && Number(p.price || 0) === seed.price;
      });
    });
    localStorage.setItem(KEY.productMigration, '1');
  }
  write(KEY.products, products);
  var editingProductIndex = -1;

  // ---------------- 工具 ----------------
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function money(n) {
    return Number(n || 0).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function toast(msg) {
    var el = $('#toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(el._t);
    el._t = setTimeout(function () { el.classList.remove('show'); }, 2800);
  }
  function b64ToBytes(b64) {
    var bin = atob(b64);
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }
  function downloadBlob(blob, filename) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 400);
  }

  // ---------------- 明细行 ----------------
  function specText(row) {
    var choice = row.querySelector('.field-spec-choice').value;
    var n = choice === 'custom' ? row.querySelector('.field-spec-manual').value : choice;
    return '桶装/' + (n === '' ? '' : n) + '/公斤';
  }
  function specNumber(row) {
    var choice = row.querySelector('.field-spec-choice').value;
    return Number(choice === 'custom' ? row.querySelector('.field-spec-manual').value : choice) || 0;
  }
  function setSpecChoice(row, spec) {
    var n = Number(spec) || 0;
    var el = row.querySelector('.field-spec-choice');
    var manual = row.querySelector('.field-spec-manual');
    if (SPECS.indexOf(n) >= 0) { el.value = String(n); manual.value = ''; manual.hidden = true; }
    else if (n) { el.value = 'custom'; manual.value = String(n); manual.hidden = false; }
    else { el.value = '50'; manual.hidden = true; }
  }
  function setCodeChoice(row, code) {
    var v = (code == null ? '' : String(code)).trim();
    var el = row.querySelector('.field-code');
    var manual = row.querySelector('.field-code-manual');
    if (productCodes().indexOf(v) >= 0) { el.value = v; manual.value = ''; manual.hidden = true; }
    else if (v) { el.value = '__manual'; manual.value = v; manual.hidden = false; }
    else { el.value = ''; manual.value = ''; manual.hidden = true; }
  }
  function findProductByName(name) {
    for (var i = 0; i < products.length; i++) if (products[i].name === name) return products[i];
    return null;
  }
  function findProductByCode(code) {
    for (var i = 0; i < products.length; i++) if (products[i].code === code) return products[i];
    return null;
  }

  // 从已建档商品中提取去重后的名称和货号
  function productNames() {
    var seen = {}; var list = [];
    products.forEach(function (p) { if (p.name && !seen[p.name]) { seen[p.name] = true; list.push(p.name); } });
    return list;
  }
  function productCodes() {
    var seen = {}; var list = [];
    products.forEach(function (p) { if (p.code && !seen[p.code]) { seen[p.code] = true; list.push(p.code); } });
    return list;
  }

  function newRow(item) {
    item = item || {};
    var body = $('#itemsBody');
    var tr = document.createElement('tr');

    var nameOptions = '<option value="">选择商品名称</option>' + productNames().map(function (n) {
      return '<option>' + esc(n) + '</option>';
    }).join('') + '<option value="__manual">手动输入</option>';
    var codeOptions = '<option value="">选择货号</option>' + productCodes().map(function (c) {
      return '<option>' + esc(c) + '</option>';
    }).join('') + '<option value="__manual">手动输入</option>';
    var specOptions = SPECS.map(function (s) {
      return '<option value="' + s + '">桶装/' + s + '/公斤</option>';
    }).join('') + '<option value="custom">手动输入</option>';

    tr.innerHTML =
      '<td data-label="日期"><input class="date-input field-date" type="date" value="' + esc(item.date || $('#billDate').value || today) + '"></td>' +
      '<td data-label="商品名称"><select class="field-name-choice">' + nameOptions + '</select>' +
        '<input class="field-name-manual" placeholder="手动填写商品名称" value="' + esc(item.name || '') + '" hidden></td>' +
      '<td data-label="货号"><select class="field-code">' + codeOptions + '</select>' +
        '<input class="field-code-manual" placeholder="手动填写货号" value="' + esc(item.code || '') + '" hidden></td>' +
      '<td data-label="规格"><select class="field-spec-choice">' + specOptions + '</select>' +
        '<input class="field-spec-manual" type="number" min="0" step="0.01" placeholder="输入公斤数" hidden></td>' +
      '<td data-label="件数"><input class="field-qty" type="number" min="0" step="1" placeholder="0" value="' + esc(item.qty == null ? '' : item.qty) + '"></td>' +
      '<td data-label="重量 KG"><input class="field-weight" placeholder="自动计算" readonly></td>' +
      '<td data-label="单价"><input class="field-price" type="number" min="0" step="0.01" placeholder="0.00" value="' + esc(item.price == null ? '' : item.price) + '"></td>' +
      '<td class="line-amount" data-label="金额">¥0.00</td>' +
      '<td data-label="采购单号"><input class="field-order" placeholder="采购单号" value="' + esc(item.order || '') + '"></td>' +
      '<td data-label="操作"><button class="delete-row" title="删除">× 删除</button></td>';

    body.appendChild(tr);

    // 回填已保存的选项
    var nameChoice = tr.querySelector('.field-name-choice');
    if (item.name) {
      if (findProductByName(item.name)) nameChoice.value = item.name;
      else { nameChoice.value = '__manual'; tr.querySelector('.field-name-manual').hidden = false; }
    }
    if (item.code) setCodeChoice(tr, item.code);
    setSpecChoice(tr, item.spec);

    nameChoice.addEventListener('change', function () {
      var manual = nameChoice.value === '__manual';
      tr.querySelector('.field-name-manual').hidden = !manual;
      if (manual) { tr.querySelector('.field-name-manual').value = ''; tr.querySelector('.field-name-manual').focus(); }
      else {
        tr.querySelector('.field-name-manual').value = '';
        var p = findProductByName(nameChoice.value);
        if (p) autofill(tr, p);
      }
      calc();
    });
    tr.querySelector('.field-code').addEventListener('change', function (e) {
      var manual = e.target.value === '__manual';
      var input = tr.querySelector('.field-code-manual');
      input.hidden = !manual;
      if (manual) { input.value = ''; input.focus(); }
      else {
        var p = findProductByCode(e.target.value);
        if (p) autofill(tr, p);
      }
      calc();
    });
    tr.querySelector('.field-spec-choice').addEventListener('change', function (e) {
      var manual = e.target.value === 'custom';
      var input = tr.querySelector('.field-spec-manual');
      input.hidden = !manual;
      if (manual) input.focus();
      calc();
    });
    tr.querySelectorAll('input').forEach(function (i) { i.addEventListener('input', calc); });
    tr.querySelector('.delete-row').addEventListener('click', function () {
      if (body.children.length === 1) { toast('至少保留一行商品'); return; }
      tr.remove(); calc();
    });
    calc();
  }

  // 用已建档资料补全字段（选择商品名称/货号后自动带出货号、规格、单价）
  function autofill(tr, product) {
    var nameChoice = tr.querySelector('.field-name-choice');
    if (product.name && findProductByName(product.name) && !nameChoice.value) nameChoice.value = product.name;
    if (product.code) setCodeChoice(tr, product.code);
    if (product.spec) setSpecChoice(tr, product.spec);
    if (product.price !== undefined && product.price !== null && product.price !== '') {
      tr.querySelector('.field-price').value = product.price;
    }
  }

  function readRow(tr) {
    var nameChoice = tr.querySelector('.field-name-choice').value;
    var name = nameChoice === '__manual' ? tr.querySelector('.field-name-manual').value.trim() : nameChoice;
    var codeChoice = tr.querySelector('.field-code').value;
    var code = codeChoice === '__manual' ? tr.querySelector('.field-code-manual').value.trim() : codeChoice;
    var spec = specText(tr);
    var weight = Number(specNumber(tr)) * (Number(tr.querySelector('.field-qty').value) || 0);
    var price = Number(tr.querySelector('.field-price').value) || 0;
    return {
      date: tr.querySelector('.field-date').value,
      name: name,
      code: code,
      spec: spec,
      qty: tr.querySelector('.field-qty').value,
      weight: weight,
      price: tr.querySelector('.field-price').value,
      amount: weight * price,
      order: tr.querySelector('.field-order').value
    };
  }
  function allRows() { return Array.prototype.slice.call($('#itemsBody').children); }

  function calc() {
    var total = 0;
    allRows().forEach(function (tr) {
      var weight = specNumber(tr) * (Number(tr.querySelector('.field-qty').value) || 0);
      tr.querySelector('.field-weight').value = weight ? String(weight) : '';
      var amount = weight * (Number(tr.querySelector('.field-price').value) || 0);
      tr.querySelector('.line-amount').textContent = '¥' + money(amount);
      total += amount;
    });
    $('#totalAmount').textContent = money(total);
    $('#upperAmount').textContent = '人民币' + HRExport.amountUpper(total);
    $('#itemCount').textContent = allRows().length + ' 行';
    $('#sumCustomer').textContent = selectedCustomer() || '—';
    $('#sumDate').textContent = $('#billDate').value || '—';
    saveDraft();
  }

  // ---------------- 客户 ----------------
  function selectedCustomer() {
    return $('#customerSelect').value === '__manual'
      ? $('#manualCustomer').value.trim()
      : $('#customerSelect').value;
  }
  function renderCustomerSelect() {
    var el = $('#customerSelect');
    var old = el.value;
    var names = [];
    PRESET_CUSTOMERS.concat(customers.map(function (c) { return c.name; })).forEach(function (n) {
      if (n && names.indexOf(n) < 0) names.push(n);
    });
    el.innerHTML = '<option value="">选择客户</option>' + names.map(function (n) {
      return '<option value="' + esc(n) + '">' + esc(n) + '</option>';
    }).join('') + '<option value="__manual">手动输入</option>';
    if (old && Array.prototype.some.call(el.options, function (o) { return o.value === old; })) el.value = old;
  }
  function renderCustomerList() {
    var box = $('#customerList');
    box.innerHTML = customers.length ? customers.map(function (c, i) {
      return '<div class="list-item"><span class="li-main">' + esc(c.name) +
        (c.address ? '<span class="li-sub">' + esc(c.address) + '</span>' : '') +
        '</span><span class="list-actions"><button class="btn-mini" data-edit-customer="' + i + '">编辑</button>' +
        '<button class="btn-mini danger" data-del-customer="' + i + '">删除</button></span></div>';
    }).join('') : '<div class="list-item"><span class="li-main">暂无客户资料</span></div>';
  }
  function resetCustomerForm() {
    editingCustomerIndex = -1;
    $('#newCustomer').value = '';
    $('#newAddress').value = '';
    $('#saveCustomer').textContent = '保存客户';
    $('#cancelEditCustomer').hidden = true;
  }

  // ---------------- 商品 ----------------
  function renderProductList() {
    var box = $('#productList');
    box.innerHTML = products.length ? products.map(function (p, i) {
      return '<div class="list-item"><span class="li-main">' + esc(p.name) +
        '<span class="li-sub">货号 ' + esc(p.code || '—') + ' · 规格 ' + (p.spec ? '桶装/' + esc(p.spec) + '/公斤' : '—') +
        ' · 单价 ' + money(p.price) + '</span></span>' +
        '<span class="list-actions"><button class="btn-mini" data-edit-product="' + i + '">编辑</button>' +
        '<button class="btn-mini danger" data-del-product="' + i + '">删除</button></span></div>';
    }).join('') : '<div class="list-item"><span class="li-main">暂无商品资料</span></div>';
  }
  function resetProductForm() {
    editingProductIndex = -1;
    $('#newProductName').value = '';
    $('#newProductCode').value = '';
    $('#newProductSpec').value = '';
    $('#newProductPrice').value = '';
    $('#saveProduct').textContent = '保存商品';
    $('#cancelEditProduct').hidden = true;
  }
  function renderDatalists() {
    $('#productNameOptions').innerHTML = productNames().map(function (n) { return '<option value="' + esc(n) + '">'; }).join('');
    $('#codeOptions').innerHTML = productCodes().map(function (c) { return '<option value="' + esc(c) + '">'; }).join('');
  }

  // 商品资料变更后，刷新所有明细行的商品名称/货号下拉选项（保留当前已选值）
  function refreshItemOptions() {
    var rows = document.querySelectorAll('#itemsBody tr');
    rows.forEach(function (tr) {
      var nameSel = tr.querySelector('.field-name-choice');
      var nameManual = tr.querySelector('.field-name-manual');
      var codeSel = tr.querySelector('.field-code');
      var codeManual = tr.querySelector('.field-code-manual');
      // 记录当前值
      var curName = nameSel.value;
      var curNameManual = nameManual.value;
      var curCode = codeSel.value;
      var curCodeManual = codeManual.value;
      // 重建选项
      nameSel.innerHTML = '<option value="">选择商品名称</option>' + productNames().map(function (n) {
        return '<option>' + esc(n) + '</option>';
      }).join('') + '<option value="__manual">手动输入</option>';
      codeSel.innerHTML = '<option value="">选择货号</option>' + productCodes().map(function (c) {
        return '<option>' + esc(c) + '</option>';
      }).join('') + '<option value="__manual">手动输入</option>';
      // 恢复值：若原选项仍存在则保留，否则视为手动输入
      if (curName === '__manual') {
        nameSel.value = '__manual';
        nameManual.hidden = false;
        nameManual.value = curNameManual;
      } else if (!curName) {
        nameSel.value = '';
        nameManual.hidden = true;
        nameManual.value = '';
      } else if (!productNames().includes(curName)) {
        nameSel.value = '__manual';
        nameManual.hidden = false;
        nameManual.value = curName;
      } else {
        nameSel.value = curName;
        nameManual.hidden = true;
        nameManual.value = '';
      }
      if (curCode === '__manual') {
        codeSel.value = '__manual';
        codeManual.hidden = false;
        codeManual.value = curCodeManual;
      } else if (!curCode) {
        codeSel.value = '';
        codeManual.hidden = true;
        codeManual.value = '';
      } else if (!productCodes().includes(curCode)) {
        codeSel.value = '__manual';
        codeManual.hidden = false;
        codeManual.value = curCode;
      } else {
        codeSel.value = curCode;
        codeManual.hidden = true;
        codeManual.value = '';
      }
    });
  }

  // ---------------- 历史 ----------------
  function renderRecent() {
    var el = $('#recentList');
    var list = bills.slice(0, 4);
    el.innerHTML = list.length ? list.map(function (b) {
      return '<div class="recent-item" data-history="' + esc(b.id) + '"><div><div class="recent-name">' +
        esc(b.customer) + '</div><div class="recent-date">' + esc(b.billDate || b.createdAt) + '</div></div>' +
        '<div class="recent-price">¥' + money(b.total) + '</div></div>';
    }).join('') : '<div class="recent-empty">生成后的对账单会显示在这里</div>';
  }
  function renderHistory() {
    var box = $('#historyBody');
    if (!bills.length) { box.innerHTML = '<div class="recent-empty">还没有历史对账单</div>'; return; }
    box.innerHTML = bills.map(function (b) {
      var rows = (b.items || []).map(function (it) {
        return '<div class="history-row"><span>' + esc(it.name) + '</span><span>' + esc(it.code) +
          '</span><span>' + esc(it.spec) + '</span><span>' + esc(it.weight) + ' KG</span><span>¥' + money(it.amount) + '</span></div>';
      }).join('');
      return '<div class="history-card"><h4>' + esc(b.customer) + '</h4>' +
        '<div class="history-meta"><span>对账日期：' + esc(b.billDate || '—') + '</span>' +
        '<span>生成时间：' + esc(b.createdAt) + '</span><span>合计：¥' + money(b.total) + '</span></div>' +
        '<div class="history-items"><div class="history-row head"><span>商品名称</span><span>货号</span><span>规格</span><span>重量</span><span>金额</span></div>' + rows + '</div>' +
        '<div class="history-actions">' +
        '<button class="btn-mini" data-copy="' + esc(b.id) + '">复制为当前单据</button>' +
        '<button class="btn-mini" data-reexport="' + esc(b.id) + '">重新导出 Excel</button>' +
        '<button class="btn-mini danger" data-del-bill="' + esc(b.id) + '">删除</button>' +
        '</div></div>';
    }).join('');
  }

  // ---------------- 草稿 ----------------
  function saveDraft() {
    write(KEY.draft, {
      billDate: $('#billDate').value,
      customer: $('#customerSelect').value,
      customerManual: $('#manualCustomer').value,
      customerManualShown: !$('#manualCustomer').hidden,
      items: allRows().map(function (tr) {
        return {
          date: tr.querySelector('.field-date').value,
          nameChoice: tr.querySelector('.field-name-choice').value,
          nameManual: tr.querySelector('.field-name-manual').value,
          code: tr.querySelector('.field-code').value,
          codeManual: tr.querySelector('.field-code-manual').value,
          specChoice: tr.querySelector('.field-spec-choice').value,
          specManual: tr.querySelector('.field-spec-manual').value,
          qty: tr.querySelector('.field-qty').value,
          price: tr.querySelector('.field-price').value,
          order: tr.querySelector('.field-order').value
        };
      })
    });
  }
  function rowFromDraft(d) {
    var name = d.nameChoice === '__manual' ? d.nameManual : d.nameChoice;
    var code = d.code === '__manual' ? (d.codeManual || '') : d.code;
    var spec = d.specChoice === 'custom' ? d.specManual : d.specChoice;
    return { date: d.date, name: name, code: code, spec: spec, qty: d.qty, price: d.price, order: d.order };
  }
  function loadDraft() {
    var d = read(KEY.draft, null);
    $('#billDate').value = (d && d.billDate) || today;
    if (!d) return false;
    renderCustomerSelect();
    $('#customerSelect').value = d.customer || '';
    if (d.customerManualShown || d.customer === '__manual') {
      $('#customerSelect').value = '__manual';
      $('#manualCustomer').hidden = false;
      $('#manualCustomer').value = d.customerManual || '';
    }
    (d.items || []).forEach(function (it) { newRow(rowFromDraft(it)); });
    return (d.items || []).length > 0;
  }

  // ---------------- 导出 ----------------
  function collectItems() { return allRows().map(readRow); }

  function validate(items, customer) {
    if (!customer) return $('#customerSelect').value === '__manual' ? '请填写客户名称' : '请选择客户';
    if (items.some(function (i) { return !i.date; })) return '请填写每行商品的日期';
    if (items.some(function (i) { return !i.name; })) return '请为每行商品选择或填写商品名称';
    if (items.some(function (i) { return !i.code; })) return '请为每行商品选择货号';
    return '';
  }

  function buildAndDownload(data) {
    var bytes = b64ToBytes(window.HR_TEMPLATE_B64);
    return HRExport.buildReconciliationXlsx(bytes, JSZip, data).then(function (out) {
      var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var name = '对账单-' + data.customerName + '-' + (data.billDate || today) + '.xlsx';
      downloadBlob(blob, name.replace(/[\\/:*?"<>|]/g, '-'));
    });
  }

  function recordBill(data, total) {
    bills.unshift({
      id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
      createdAt: new Date().toISOString().slice(0, 10),
      billDate: data.billDate,
      customer: data.customerName,
      total: total,
      items: data.items.map(function (it) {
        return { name: it.name, code: it.code, spec: it.spec, weight: it.weight, price: it.price, amount: it.amount, order: it.order, date: it.date };
      })
    });
    write(KEY.bills, bills);
    renderRecent();
    renderHistory();
  }

  $('#exportBtn').addEventListener('click', function () {
    var items = collectItems();
    var customer = selectedCustomer();
    var err = validate(items, customer);
    if (err) { toast(err); return; }
    var btn = $('#exportBtn');
    btn.disabled = true;
    var total = items.reduce(function (a, i) { return a + i.amount; }, 0);
    var data = { customerName: customer, billDate: $('#billDate').value, items: items };
    buildAndDownload(data).then(function () {
      recordBill(data, total);
      toast('Excel 对账单已生成并下载');
    }).catch(function (e) {
      toast('导出失败：' + e.message);
    }).then(function () { btn.disabled = false; });
  });

  // ---------------- 事件绑定 ----------------
  $('#customerSelect').addEventListener('change', function () {
    var manual = $('#customerSelect').value === '__manual';
    $('#manualCustomer').hidden = !manual;
    if (manual) { $('#manualCustomer').value = ''; $('#manualCustomer').focus(); }
    calc();
  });
  $('#manualCustomer').addEventListener('input', calc);
  $('#billDate').addEventListener('input', function () {
    allRows().forEach(function (tr) {
      if (!tr.querySelector('.field-date').value) tr.querySelector('.field-date').value = $('#billDate').value;
    });
    calc();
  });
  $('#addRow').addEventListener('click', function () { newRow(); saveDraft(); });
  $('#clearBtn').addEventListener('click', function () {
    if (!confirm('清空当前明细并重新填写？')) return;
    $('#itemsBody').innerHTML = '';
    $('#billDate').value = today;
    newRow();
  });
  $('#recentList').addEventListener('click', function (e) {
    if (e.target.closest('[data-history]')) $('#historyDialog').showModal();
  });
  var openHistory = function () { renderHistory(); $('#historyDialog').showModal(); };
  $('#allHistory').addEventListener('click', openHistory);
  $('#railHistory').addEventListener('click', openHistory);
  $('#manageCustomerBtn').addEventListener('click', function () { renderCustomerList(); $('#customerDialog').showModal(); });
  $('#railManage').addEventListener('click', function () { renderCustomerList(); $('#customerDialog').showModal(); });
  $('#manageProductBtn').addEventListener('click', function () { renderDatalists(); renderProductList(); $('#productDialog').showModal(); });
  $('#backupBtn').addEventListener('click', function () { $('#backupDialog').showModal(); });
  document.querySelectorAll('[data-close]').forEach(function (b) {
    b.addEventListener('click', function () { b.closest('dialog').close(); });
  });

  $('#saveCustomer').addEventListener('click', function () {
    var name = $('#newCustomer').value.trim();
    if (!name) { $('#customerToast').textContent = '请填写客户名称'; return; }
    var address = $('#newAddress').value.trim();
    var duplicate = customers.some(function (c, i) { return i !== editingCustomerIndex && c.name === name; });
    if (duplicate) { $('#customerToast').textContent = '这个客户名称已经建档'; return; }
    var oldName = editingCustomerIndex >= 0 ? customers[editingCustomerIndex].name : '';
    var wasSelected = oldName && $('#customerSelect').value === oldName;
    var isEditing = editingCustomerIndex >= 0;
    if (isEditing) customers[editingCustomerIndex] = { name: name, address: address };
    else customers.push({ name: name, address: address });
    write(KEY.customers, customers);
    resetCustomerForm();
    $('#customerToast').textContent = isEditing ? '客户资料已更新' : '客户资料已保存';
    renderCustomerSelect(); renderCustomerList();
    if (!isEditing || wasSelected) {
      $('#customerSelect').value = name;
      $('#manualCustomer').hidden = true; $('#manualCustomer').value = '';
    }
    calc();
  });
  $('#cancelEditCustomer').addEventListener('click', resetCustomerForm);
  $('#customerList').addEventListener('click', function (e) {
    var editIndex = e.target.getAttribute && e.target.getAttribute('data-edit-customer');
    if (editIndex !== null && editIndex !== undefined) {
      editingCustomerIndex = Number(editIndex);
      var customer = customers[editingCustomerIndex];
      if (!customer) { resetCustomerForm(); return; }
      $('#newCustomer').value = customer.name || '';
      $('#newAddress').value = customer.address || '';
      $('#saveCustomer').textContent = '保存修改';
      $('#cancelEditCustomer').hidden = false;
      $('#customerToast').textContent = '正在编辑客户资料';
      $('#newCustomer').focus();
      return;
    }
    var i = e.target.getAttribute && e.target.getAttribute('data-del-customer');
    if (i === null || i === undefined) return;
    var name = customers[Number(i)] && customers[Number(i)].name;
    if (!confirm('确定删除客户「' + (name || '') + '」？删除后不可恢复。')) return;
    customers.splice(Number(i), 1);
    if (editingCustomerIndex === Number(i)) resetCustomerForm();
    else if (editingCustomerIndex > Number(i)) editingCustomerIndex--;
    write(KEY.customers, customers);
    renderCustomerList(); renderCustomerSelect(); calc();
  });

  $('#saveProduct').addEventListener('click', function () {
    var name = $('#newProductName').value.trim();
    var code = $('#newProductCode').value.trim();
    if (!name || !code) { $('#productToast').textContent = '请填写商品名称和货号'; return; }
    var p = {
      name: name, code: code,
      spec: $('#newProductSpec').value ? Number($('#newProductSpec').value) : null,
      price: Number($('#newProductPrice').value) || 0
    };
    var duplicate = products.some(function (x, i) {
      return i !== editingProductIndex && x.name === name && x.code === code;
    });
    if (duplicate) { $('#productToast').textContent = '这个商品名称和货号组合已经建档'; return; }
    if (editingProductIndex >= 0) products[editingProductIndex] = p;
    else products.push(p);
    write(KEY.products, products);
    $('#productToast').textContent = editingProductIndex >= 0 ? '商品资料已更新' : '商品资料已保存';
    resetProductForm();
    renderDatalists(); renderProductList(); refreshItemOptions();
  });
  $('#cancelEditProduct').addEventListener('click', resetProductForm);
  $('#productList').addEventListener('click', function (e) {
    var editIndex = e.target.getAttribute && e.target.getAttribute('data-edit-product');
    if (editIndex !== null && editIndex !== undefined) {
      editingProductIndex = Number(editIndex);
      var product = products[editingProductIndex];
      if (!product) { resetProductForm(); return; }
      $('#newProductName').value = product.name || '';
      $('#newProductCode').value = product.code || '';
      $('#newProductSpec').value = product.spec == null ? '' : product.spec;
      $('#newProductPrice').value = product.price == null ? '' : product.price;
      $('#saveProduct').textContent = '保存修改';
      $('#cancelEditProduct').hidden = false;
      $('#productToast').textContent = '正在编辑商品资料';
      $('#newProductName').focus();
      return;
    }
    var i = e.target.getAttribute && e.target.getAttribute('data-del-product');
    if (i === null || i === undefined) return;
    var p = products[Number(i)];
    var label = (p && (p.name + (p.code ? ' / ' + p.code : ''))) || '';
    if (!confirm('确定删除商品「' + label + '」？删除后不可恢复。')) return;
    products.splice(Number(i), 1);
    if (editingProductIndex === Number(i)) resetProductForm();
    else if (editingProductIndex > Number(i)) editingProductIndex--;
    write(KEY.products, products);
    renderDatalists(); renderProductList(); refreshItemOptions();
  });

  $('#historyBody').addEventListener('click', function (e) {
    var t = e.target;
    var copyId = t.getAttribute('data-copy');
    var reId = t.getAttribute('data-reexport');
    var delId = t.getAttribute('data-del-bill');
    if (copyId) {
      var b = bills.filter(function (x) { return x.id === copyId; })[0];
      if (!b) return;
      $('#itemsBody').innerHTML = '';
      $('#billDate').value = b.billDate || today;
      renderCustomerSelect();
      $('#customerSelect').value = b.customer;
      $('#manualCustomer').hidden = true;
      b.items.forEach(function (it) { newRow(it); });
      $('#historyDialog').close();
      calc();
      toast('已复制到当前单据');
    } else if (reId) {
      var c = bills.filter(function (x) { return x.id === reId; })[0];
      if (!c) return;
      buildAndDownload({ customerName: c.customer, billDate: c.billDate, items: c.items })
        .then(function () { toast('已重新导出'); })
        .catch(function (err) { toast('导出失败：' + err.message); });
    } else if (delId) {
      if (!confirm('删除这条历史对账单？')) return;
      bills = bills.filter(function (x) { return x.id !== delId; });
      write(KEY.bills, bills);
      renderRecent(); renderHistory();
    }
  });

  // 备份 / 恢复
  $('#downloadBackup').addEventListener('click', function () {
    var payload = { version: 1, exportedAt: new Date().toISOString(), customers: customers, products: products, bills: bills, draft: read(KEY.draft, null) };
    downloadBlob(new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' }), '华瑞对账单-备份-' + today + '.json');
    $('#backupToast').textContent = '备份文件已导出';
  });
  $('#restoreFile').addEventListener('change', function (e) {
    var file = e.target.files[0];
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function () {
      try {
        var data = JSON.parse(reader.result);
        if (!confirm('恢复将覆盖当前浏览器中的客户、商品与历史对账单，继续？')) return;
        if (Array.isArray(data.customers)) { customers = data.customers; write(KEY.customers, customers); }
        if (Array.isArray(data.products)) { products = data.products; write(KEY.products, products); }
        if (Array.isArray(data.bills)) { bills = data.bills; write(KEY.bills, bills); }
        if (data.draft) write(KEY.draft, data.draft);
        $('#backupToast').textContent = '数据已恢复，正在刷新…';
        setTimeout(function () { location.reload(); }, 700);
      } catch (err) {
        $('#backupToast').textContent = '备份文件无法解析：' + err.message;
      }
    };
    reader.readAsText(file);
  });

  // ---------------- 初始化 ----------------
  $('#todayLabel').textContent = new Intl.DateTimeFormat('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' }).format(new Date());
  $('#billDate').value = today;
  renderCustomerSelect();
  renderDatalists();
  renderRecent();
  if (!loadDraft()) newRow({ date: today });
  calc();

  if ('serviceWorker' in navigator) {
    window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); });
  }
})();
