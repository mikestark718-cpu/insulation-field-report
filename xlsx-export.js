/* Zero-dependency offline multi-sheet .xlsx generator (OOXML + uncompressed ZIP). */
(function (root) {
  'use strict';

  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    var c = 0xffffffff;
    for (var i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function strToUtf8(str) {
    if (typeof TextEncoder !== 'undefined') {
      return new TextEncoder().encode(str);
    }
    var out = [];
    for (var i = 0; i < str.length; i++) {
      var code = str.charCodeAt(i);
      if (code < 0x80) out.push(code);
      else if (code < 0x800) out.push(0xc0 | (code >> 6), 0x80 | (code & 0x3f));
      else out.push(0xe0 | (code >> 12), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
    }
    return new Uint8Array(out);
  }

  function xmlEsc(v) {
    return String(v == null ? '' : v)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function colLetter(idx) {
    var s = '';
    var n = idx + 1;
    while (n > 0) {
      var rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function safeSheetName(name, fallbackIdx) {
    var clean = String(name || ('Sheet' + fallbackIdx))
      .replace(/[\\/*?:[\]]/g, ' ')
      .trim()
      .slice(0, 31);
    return clean || ('Sheet' + fallbackIdx);
  }

  function buildSheetXml(rows) {
    var widths = [];
    var rXml = [];
    for (var r = 0; r < rows.length; r++) {
      var row = rows[r] || [];
      var cells = [];
      for (var c = 0; c < row.length; c++) {
        var raw = row[c];
        var val = raw;
        var style = 0;
        if (raw && typeof raw === 'object' && !Array.isArray(raw)) {
          val = raw.v;
          style = raw.s || 0;
        }
        var isNum = typeof val === 'number' && isFinite(val);
        var strVal = (val == null || val === '' || isNum) ? '' : String(val).replace(/\r\n?/g, '\n');
        var textLen = isNum
          ? String(val).length
          : strVal.split('\n').reduce(function (m, l) { return Math.max(m, l.length); }, 0);
        if (!widths[c] || textLen > widths[c]) widths[c] = textLen;

        if (val == null || val === '') {
          if (style) {
            cells.push('<c r="' + colLetter(c) + (r + 1) + '" s="' + style + '"/>');
          }
          continue;
        }
        var ref = colLetter(c) + (r + 1);
        if (isNum) {
          var numAttr = style ? ' s="' + style + '"' : '';
          cells.push('<c r="' + ref + '"' + numAttr + '><v>' + val + '</v></c>');
        } else {
          if (!style && (strVal.indexOf('\n') >= 0 || strVal.length > 44)) style = 4;
          var sAttr = style ? ' s="' + style + '"' : '';
          cells.push('<c r="' + ref + '" t="inlineStr"' + sAttr + '><is><t xml:space="preserve">' + xmlEsc(strVal) + '</t></is></c>');
        }
      }
      rXml.push('<row r="' + (r + 1) + '">' + cells.join('') + '</row>');
    }

    var colsXml = '';
    if (widths.length) {
      var cols = [];
      for (var i = 0; i < widths.length; i++) {
        var w = Math.min(Math.max((widths[i] || 8) + 4, 10), 48);
        cols.push('<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>');
      }
      colsXml = '<cols>' + cols.join('') + '</cols>';
    }

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      colsXml +
      '<sheetData>' + rXml.join('') + '</sheetData>' +
      '</worksheet>';
  }

  function buildZip(entries) {
    var localParts = [];
    var centralParts = [];
    var offset = 0;

    function u16(v) { return [v & 0xff, (v >>> 8) & 0xff]; }
    function u32(v) { return [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff]; }

    for (var i = 0; i < entries.length; i++) {
      var nameBytes = strToUtf8(entries[i].name);
      var dataBytes = strToUtf8(entries[i].content);
      var crc = crc32(dataBytes);
      var size = dataBytes.length;

      var lh = new Uint8Array([
        0x50, 0x4b, 0x03, 0x04, // local file header sig
        20, 0,                  // version needed
        0x00, 0x08,             // UTF-8 flag
        0, 0,                   // compression: STORE
        0, 0, 0, 0              // mod time/date
      ].concat(u32(crc), u32(size), u32(size), u16(nameBytes.length), u16(0)));

      localParts.push(lh, nameBytes, dataBytes);

      var ch = new Uint8Array([
        0x50, 0x4b, 0x01, 0x02, // central dir sig
        20, 0, 20, 0,
        0x00, 0x08,
        0, 0,
        0, 0, 0, 0
      ].concat(
        u32(crc), u32(size), u32(size),
        u16(nameBytes.length), u16(0), u16(0),
        u16(0), u16(0), u32(0), u32(offset)
      ));
      centralParts.push(ch, nameBytes);

      offset += lh.length + nameBytes.length + dataBytes.length;
    }

    var centralSize = 0;
    for (var j = 0; j < centralParts.length; j++) centralSize += centralParts[j].length;

    var eocd = new Uint8Array([
      0x50, 0x4b, 0x05, 0x06,
      0, 0, 0, 0
    ].concat(
      u16(entries.length), u16(entries.length),
      u32(centralSize), u32(offset), u16(0)
    ));

    var totalLen = offset + centralSize + eocd.length;
    var out = new Uint8Array(totalLen);
    var pos = 0;
    localParts.forEach(function (p) { out.set(p, pos); pos += p.length; });
    centralParts.forEach(function (p) { out.set(p, pos); pos += p.length; });
    out.set(eocd, pos);
    return out;
  }

  function createWorkbookBlob(sheets) {
    var safeSheets = (sheets || []).map(function (sh, idx) {
      return { name: safeSheetName(sh.name, idx + 1), rows: sh.rows || [] };
    });
    if (!safeSheets.length) safeSheets.push({ name: 'Summary', rows: [] });

    var overrides = safeSheets.map(function (_, i) {
      return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
    }).join('');

    var contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      overrides +
      '</Types>';

    var rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    var sheetTags = safeSheets.map(function (sh, i) {
      return '<sheet name="' + xmlEsc(sh.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
    }).join('');

    var workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets>' + sheetTags + '</sheets>' +
      '</workbook>';

    var wbRelsItems = safeSheets.map(function (_, i) {
      return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
    }).join('') +
      '<Relationship Id="rId' + (safeSheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';

    var wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      wbRelsItems +
      '</Relationships>';

    /* Styles: 0=normal, 1=bold dark header, 2=bold section banner, 3=bold total row, 4=wrapped multi-line text */
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="3">' +
        '<font><sz val="11"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF1B242C"/><name val="Calibri"/></font>' +
      '</fonts>' +
      '<fills count="4">' +
        '<fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FF2F4858"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF3"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="5">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
        '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>' +
      '</cellXfs>' +
      '</styleSheet>';

    var entries = [
      { name: '[Content_Types].xml', content: contentTypes },
      { name: '_rels/.rels', content: rootRels },
      { name: 'xl/workbook.xml', content: workbook },
      { name: 'xl/_rels/workbook.xml.rels', content: wbRels },
      { name: 'xl/styles.xml', content: styles }
    ];

    safeSheets.forEach(function (sh, i) {
      entries.push({
        name: 'xl/worksheets/sheet' + (i + 1) + '.xml',
        content: buildSheetXml(sh.rows)
      });
    });

    var zipBytes = buildZip(entries);
    return new Blob([zipBytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
  }

  function downloadWorkbook(filename, sheets) {
    var blob = createWorkbookBlob(sheets);
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename.endsWith('.xlsx') ? filename : (filename + '.xlsx');
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }

  root.XlsxExport = {
    createWorkbookBlob: createWorkbookBlob,
    downloadWorkbook: downloadWorkbook
  };
})(window);
