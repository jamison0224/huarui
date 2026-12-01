/*
 * 对账单导出引擎
 * ------------------------------------------------------------------
 * 直接改写 templates/reconciliation-template.xlsx 内部的 OOXML，
 * 保留原模板的：单元格样式、字体/边框、合并单元格、公式、页边距、
 * 纸张方向、公司 Logo（drawing1.xml / media 图片）等全部版式。
 *
 * 明细行为模板的第 5~7 行（3 行）。当商品行数 N != 3 时，会按 N 动态
 * 增删明细行，并同步平移下方的「合计」「盖章」「日期」行与其合并区域。
 *
 * 该文件同时可用于浏览器 (window.HRExport) 与 Node.js (module.exports)，
 * 便于自动化测试。
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.HRExport = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- 中文大写金额 ----------
  function amountUpper(value) {
    var digits = '零壹贰叁肆伍陆柒捌玖';
    var units = ['', '拾', '佰', '仟'];
    var sections = ['', '万', '亿', '万亿'];
    var cents = Math.round(Math.abs(Number(value) || 0) * 100);
    var integer = Math.floor(cents / 100);
    cents = cents % 100;
    var result;
    if (integer === 0) {
      result = '零';
    } else {
      result = '';
      var secIndex = 0;
      while (integer > 0) {
        var section = integer % 10000;
        integer = Math.floor(integer / 10000);
        var part = '';
        var zero = false;
        for (var i = 0; i < 4; i++) {
          var n = Math.floor(section / Math.pow(10, i)) % 10;
          if (n) {
            if (zero) {
              part = '零' + part;
              zero = false;
            }
            part = digits.charAt(n) + units[i] + part;
          } else if (part) {
            zero = true;
          }
        }
        if (section) {
          result = part + sections[secIndex] + result;
        }
        secIndex++;
      }
      result = result.replace(/零零/g, '零').replace(/零+$/, '');
    }
    if (cents === 0) return result + '元整';
    var jiao = Math.floor(cents / 10);
    var fen = cents % 10;
    var tail = (jiao ? digits.charAt(jiao) + '角' : '') + (fen ? digits.charAt(fen) + '分' : '');
    return result + '元' + ((jiao === 0 && fen ? '零' : '') + tail);
  }

  // ---------- 小工具 ----------
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function num(v) {
    if (v === '' || v === null || v === undefined) return null;
    var n = Number(v);
    return isNaN(n) ? null : n;
  }

  // 'YYYY-MM-DD' -> Excel 序列号（1900 日期系统）
  function excelSerial(iso) {
    if (!iso) return null;
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso));
    if (!m) return null;
    var utc = Date.UTC(+m[1], +m[2] - 1, +m[3]);
    return Math.floor((utc - Date.UTC(1899, 11, 30)) / 86400000);
  }

  // ---------- 共享字符串表 ----------
  function makeSst(xml) {
    var list = [];
    var re = /<si>[\s\S]*?<\/si>/g;
    var m;
    while ((m = re.exec(xml)) !== null) list.push(m[0]);
    var map = {};
    list.forEach(function (si, i) { map[si] = i; });
    return {
      index: function (text) {
        var si = '<si><t xml:space="preserve">' + esc(text) + '</t></si>';
        if (map[si] !== undefined) return map[si];
        list.push(si);
        map[si] = list.length - 1;
        return list.length - 1;
      },
      serialize: function () {
        return xml.replace(/<sst([^>]*)>[\s\S]*<\/sst>/, function (_all, attrs) {
          attrs = attrs
            .replace(/\scount="\d+"/, '')
            .replace(/\suniqueCount="\d+"/, '');
          return '<sst' + attrs + ' count="' + list.length +
            '" uniqueCount="' + list.length + '">' + list.join('') + '</sst>';
        });
      }
    };
  }

  // ---------- 单元格读写 ----------
  function cellInner(ref, type, value) {
    if (value === null || value === undefined || value === '') return '';
    if (type === 's') return ' t="s"><v>' + value + '</v></c>';
    if (type === 'n') return '><v>' + value + '</v></c>';
    if (type === 'f') return '><f>' + value.f + '</f><v>' + value.v + '</v></c>';
    return '><v>' + value + '</v></c>';
  }

  // 保留原单元格的 s="..." 样式，仅替换取值与 t 属性
  function setCell(xml, ref, type, value) {
    var re = new RegExp('(<c r="' + ref + '"[^>]*?)(\\/>|>[\\s\\S]*?<\\/c>)');
    if (!re.test(xml)) return xml;
    return xml.replace(re, function (_m, attrs) {
      var a = attrs.replace(/\st="[^"]*"/, '');
      if (value === null || value === undefined || value === '') return a + '/>';
      return a + cellInner(ref, type, value);
    });
  }

  function shiftRows(xml, delta) {
    if (!delta) return xml;
    return xml
      .replace(/(<row\b[^>]*\br=")(\d+)(")/, function (_m, a, r, b) {
        return a + (parseInt(r, 10) + delta) + b;
      })
      .replace(/(<c r=")([A-Z]+)(\d+)(")/g, function (_m, a, col, r, b) {
        return a + col + (parseInt(r, 10) + delta) + b;
      });
  }

  function shiftMerges(xml, delta) {
    if (!delta) return xml;
    return xml.replace(/(<mergeCell ref=")([A-Z]+)(\d+):([A-Z]+)(\d+)(")/g, function (_m, a, c1, r1, c2, r2, b) {
      var n1 = parseInt(r1, 10);
      if (n1 < 8) return _m; // 抬头/表头/标题区域（1~4 行）不移动
      return a + c1 + (n1 + delta) + ':' + c2 + (parseInt(r2, 10) + delta) + b;
    });
  }

  // 平移 drawing 锚点（公章等图片），使其与下方签章区域随行数同步下移
  function shiftDrawingAnchors(xml, delta) {
    if (!delta) return xml;
    // drawing 锚点行号为 0-indexed；模板公章 from.row=8（即第 9 行起），
    // 与下方签章区一致，整体平移即可
    return xml.replace(/(<xdr:(?:from|to)>[\s\S]*?<xdr:row>)(\d+)(<\/xdr:row>)/g, function (_m, pre, row, post) {
      var r = parseInt(row, 10);
      return pre + (r + delta) + post;
    });
  }

  // 明细行样式：A 日期 / B 名称 / C 货号 / D 规格 / E 件数 / F 重量 / G 单价 / H 金额 / I 采购单号
  var DETAIL_STYLE = { A: 6, B: 7, C: 5, D: 5, E: 5, F: 5, G: 8, H: 8, I: 9 };

  function buildDetailRow(r, item, sst) {
    var defs = [
      ['A', 'n', excelSerial(item.date)],
      ['B', 's', item.name ? sst.index(item.name) : null],
      ['C', 's', item.code ? sst.index(item.code) : null],
      ['D', 's', item.spec ? sst.index(item.spec) : null],
      ['E', 'n', num(item.qty)],
      ['F', 'n', num(item.weight)],
      ['G', 'n', num(item.price)],
      ['H', 'f', { f: 'G' + r + '*F' + r, v: (num(item.weight) || 0) * (num(item.price) || 0) }],
      ['I', 's', item.order ? sst.index(item.order) : null]
    ];
    var cells = defs.map(function (d) {
      var head = '<c r="' + d[0] + r + '" s="' + DETAIL_STYLE[d[0]] + '"';
      if (d[2] === null || d[2] === undefined) return head + '/>';
      return head + cellInner(d[0] + r, d[1], d[2]);
    }).join('');
    return '<row r="' + r + '" ht="27" customHeight="1" spans="1:9">' + cells + '</row>';
  }

  function colSum(items, weightKey) {
    return items.reduce(function (acc, it) {
      return acc + (num(it[weightKey]) || 0) * (num(it.price) || 0);
    }, 0);
  }

  // ---------- 主流程 ----------
  async function buildReconciliationXlsx(templateBytes, JSZip, data) {
    var items = (data.items || []).filter(function (it) {
      return it && (it.name || it.code || num(it.qty) || num(it.weight));
    });
    if (!items.length) throw new Error('请至少填写一行有效的商品明细');

    var zip = await JSZip.loadAsync(templateBytes);
    var sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    var sstXml = await zip.file('xl/sharedStrings.xml').async('string');
    var sst = makeSst(sstXml);

    // 1) 拆出 <sheetData> 内的所有行
    var rows = [];
    var rowsRe = /<row\b[^>]*>[\s\S]*?<\/row>/g;
    var m;
    while ((m = rowsRe.exec(sheetXml)) !== null) {
      var rn = parseInt(/<row\b[^>]*\br="(\d+)"/.exec(m[0])[1], 10);
      rows.push({ n: rn, xml: m[0] });
    }
    var head = rows.filter(function (r) { return r.n <= 4; });
    var tail = rows.filter(function (r) { return r.n >= 8; });

    // 2) 明细行数 N，计算下方区域平移量
    var N = items.length;
    var delta = N - 3;               // 模板固定 3 行明细
    var totalRow = 5 + N;            // 合计行位置

    var detailRows = items.map(function (it, i) {
      return buildDetailRow(5 + i, it, sst);
    });
    var shiftedTail = tail.map(function (r) {
      return { n: r.n + delta, xml: shiftRows(r.xml, delta) };
    });

    var inner = head.map(function (r) { return r.xml; }).join('')
      + detailRows.join('')
      + shiftedTail.map(function (r) { return r.xml; }).join('');

    // 3) 写回 sheetData
    sheetXml = sheetXml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,
      '<sheetData>' + inner + '</sheetData>');

    // 4) 客户名称（A3，合并 A3:F3）
    var customer = data.customerName || '';
    sheetXml = setCell(sheetXml, 'A3', 's', sst.index('客户名称：' + customer));

    // 5) 合计（大写 / 小写）
    var total = colSum(items, 'weight');
    sheetXml = setCell(sheetXml, 'B' + totalRow, 's', sst.index('人民币' + amountUpper(total)));
    sheetXml = setCell(sheetXml, 'F' + totalRow, 's', sst.index('小写：' + total.toLocaleString('en-US', {
      minimumFractionDigits: 2, maximumFractionDigits: 2
    })));

    // 6) 落款日期（第 14 行平移后的 B / G 单元格）
    var serial = excelSerial(data.billDate);
    if (serial !== null) {
      var dateRow = 14 + delta;
      sheetXml = setCell(sheetXml, 'B' + dateRow, 'n', serial);
      sheetXml = setCell(sheetXml, 'G' + dateRow, 'n', serial);
    }

    // 7) 合并单元格与使用范围同步平移
    sheetXml = shiftMerges(sheetXml, delta);
    var lastRow = 14 + delta;
    sheetXml = sheetXml.replace(/<dimension ref="A1:I\d+"\s*\/>/,
      '<dimension ref="A1:I' + lastRow + '"/>');

    // 7.5) 公章图片锚点随行数同步平移，保持与复核/日期的相对位置
    var drawingPath = 'xl/drawings/drawing1.xml';
    if (zip.file(drawingPath)) {
      var drawingXml = await zip.file(drawingPath).async('string');
      drawingXml = shiftDrawingAnchors(drawingXml, delta);
      zip.file(drawingPath, drawingXml);
    }

    // 8) 回写文件
    zip.file('xl/worksheets/sheet1.xml', sheetXml);
    zip.file('xl/sharedStrings.xml', sst.serialize());

    return zip.generateAsync({
      type: 'uint8array',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE'
    });
  }

  return {
    buildReconciliationXlsx: buildReconciliationXlsx,
    amountUpper: amountUpper
  };
});
