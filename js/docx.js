// tool-c V10 docx 模块：无外部依赖。写：stored-ZIP + Word XML（说话人名加粗，连续同人合并为一段，段后 6pt 间距）；
// 读：ZIP 中央目录解析 + DecompressionStream 解 DEFLATE + word/document.xml 取段落。
// decompress 由调用方注入：浏览器用 DecompressionStream，Node 测试用 zlib。
(function (root) {
  'use strict';

  function strToBytes(s) { return new TextEncoder().encode(s); }
  function bytesToStr(b) { try { return new TextDecoder('utf-8').decode(b); } catch (e) { return ''; } }
  function xmlEscape(s) {
    return (s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function xmlUnescape(s) {
    return (s || '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(parseInt(n, 10)); })
      .replace(/&amp;/g, '&');
  }

  // ---- CRC32 ----
  var CRC_TABLE = (function () {
    var t = [], c, n, k;
    for (n = 0; n < 256; n++) {
      c = n;
      for (k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(bytes) {
    var crc = 0xFFFFFFFF, i;
    for (i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  // ---- ZIP 写（stored，不压缩） ----
  function dosDateTime(d) {
    d = d || new Date();
    var time = ((d.getHours() & 31) << 11) | ((d.getMinutes() & 63) << 5) | ((d.getSeconds() >> 1) & 31);
    var date = (((d.getFullYear() - 1980) & 127) << 9) | (((d.getMonth() + 1) & 15) << 5) | (d.getDate() & 31);
    return { time: time, date: date };
  }
  function u16(n) { return [n & 0xFF, (n >> 8) & 0xFF]; }
  function u32(n) { return [n & 0xFF, (n >> 8) & 0xFF, (n >> 16) & 0xFF, (n >> 24) & 0xFF]; }
  function buildZip(files) {
    var dt = dosDateTime(new Date());
    var chunks = [], central = [], offset = 0;
    files.forEach(function (f) {
      var name = strToBytes(f.name);
      var data = (typeof f.data === 'string') ? strToBytes(f.data) : f.data;
      var crc = crc32(data);
      var local = [];
      local.push(0x50, 0x4b, 0x03, 0x04);
      local.push.apply(local, u16(20)); local.push.apply(local, u16(0x0800)); local.push.apply(local, u16(0));
      local.push.apply(local, u16(dt.time)); local.push.apply(local, u16(dt.date));
      local.push.apply(local, u32(crc)); local.push.apply(local, u32(data.length)); local.push.apply(local, u32(data.length));
      local.push.apply(local, u16(name.length)); local.push.apply(local, u16(0));
      var localHeader = new Uint8Array(local.concat(Array.prototype.slice.call(name)));
      chunks.push(localHeader, data);
      var cen = [];
      cen.push(0x50, 0x4b, 0x01, 0x02);
      cen.push.apply(cen, u16(20)); cen.push.apply(cen, u16(20)); cen.push.apply(cen, u16(0x0800)); cen.push.apply(cen, u16(0));
      cen.push.apply(cen, u16(dt.time)); cen.push.apply(cen, u16(dt.date));
      cen.push.apply(cen, u32(crc)); cen.push.apply(cen, u32(data.length)); cen.push.apply(cen, u32(data.length));
      cen.push.apply(cen, u16(name.length));
      cen.push.apply(cen, u16(0)); cen.push.apply(cen, u16(0)); cen.push.apply(cen, u16(0)); cen.push.apply(cen, u16(0)); cen.push.apply(cen, u32(0));
      cen.push.apply(cen, u32(offset));
      central.push(new Uint8Array(cen.concat(Array.prototype.slice.call(name))));
      offset += localHeader.length + data.length;
    });
    var cdStart = offset, cdSize = 0;
    central.forEach(function (c) { chunks.push(c); cdSize += c.length; });
    var end = [];
    end.push(0x50, 0x4b, 0x05, 0x06);
    end.push.apply(end, u16(0)); end.push.apply(end, u16(0));
    end.push.apply(end, u16(files.length)); end.push.apply(end, u16(files.length));
    end.push.apply(end, u32(cdSize)); end.push.apply(end, u32(cdStart)); end.push.apply(end, u16(0));
    chunks.push(new Uint8Array(end));
    var total = 0;
    chunks.forEach(function (c) { total += c.length; });
    var out = new Uint8Array(total), pos = 0;
    chunks.forEach(function (c) { out.set(c, pos); pos += c.length; });
    return out;
  }

  // ---- Word XML（整理稿：说话人名加粗，宋体 12pt，1.15 倍行距，段后 6pt；连续同人合并） ----
  function runXml(text, bold) {
    return '<w:r><w:rPr>' + (bold ? '<w:b/>' : '') +
      '<w:rFonts w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"/><w:sz w:val="24"/>' +
      '</w:rPr><w:t xml:space="preserve">' + xmlEscape(text) + '</w:t></w:r>';
  }
  // 连续同人合并：连续行说话人相同则并为一段；空行与无标注行打断合并（各成一段）
  function joinTurnContent(prev, next) {
    if (!prev) return next;
    if (!next) return prev;
    var a = prev.charAt(prev.length - 1), b = next.charAt(0);
    if (/[A-Za-z0-9]/.test(a) && /[A-Za-z0-9]/.test(b)) return prev + ' ' + next;
    return prev + next;
  }
  function mergeTurns(lines) {
    var blocks = [], cur = null;
    (lines || []).forEach(function (line) {
      if (!line) { cur = null; blocks.push({ blank: true }); return; }
      var m = line.match(/^([^：:]+)[：:](.*)$/);
      if (!m) { cur = null; blocks.push({ text: line }); return; }
      if (cur && cur.speaker === m[1]) {
        cur.content = joinTurnContent(cur.content, m[2]);
      } else {
        cur = { speaker: m[1], content: m[2] };
        blocks.push(cur);
      }
    });
    return blocks;
  }

  function buildDocxBytes(resultText) {
    var paras = mergeTurns((resultText || '').split(/\r\n|\r|\n/)).map(function (b) {
      if (b.blank) return '<w:p/>';
      var runs = b.speaker !== undefined ? runXml(b.speaker + '：', true) + runXml(b.content, false) : runXml(b.text, false);
      return '<w:p><w:pPr><w:spacing w:line="276" w:lineRule="auto" w:after="120"/></w:pPr>' + runs + '</w:p>';
    }).join('');
    var documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' + paras +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>' +
      '</w:body></w:document>';
    var contentTypes =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '</Types>';
    var rels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>';
    var docRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';
    var styles =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      '</w:styles>';
    return buildZip([
      { name: '[Content_Types].xml', data: contentTypes },
      { name: '_rels/.rels', data: rels },
      { name: 'word/document.xml', data: documentXml },
      { name: 'word/styles.xml', data: styles },
      { name: 'word/_rels/document.xml.rels', data: docRels }
    ]);
  }

  // ---- ZIP 读 ----
  function readU16(buf, off) { return buf[off] | (buf[off + 1] << 8); }
  function readU32(buf, off) { return (buf[off] | (buf[off + 1] << 8) | (buf[off + 2] << 16) | (buf[off + 3] << 24)) >>> 0; }
  // decompressFn: async (Uint8Array) => Uint8Array（浏览器 DecompressionStream，Node zlib）
  async function readZipEntry(arrayBuffer, targetName, decompressFn) {
    var buf = new Uint8Array(arrayBuffer);
    var eocd = -1;
    var start = Math.max(0, buf.length - 65557);
    for (var i = buf.length - 22; i >= start; i--) {
      if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('不是有效的 ZIP/docx 文件（找不到结束记录）。');
    var count = readU16(buf, eocd + 10);
    var cdOff = readU32(buf, eocd + 16);
    var p = cdOff;
    for (var n = 0; n < count; n++) {
      if (readU32(buf, p) !== 0x02014b50) throw new Error('中央目录损坏。');
      var method = readU16(buf, p + 10);
      var compSize = readU32(buf, p + 20);
      var nameLen = readU16(buf, p + 28);
      var extraLen = readU16(buf, p + 30);
      var commentLen = readU16(buf, p + 32);
      var localOff = readU32(buf, p + 42);
      var name = bytesToStr(buf.subarray(p + 46, p + 46 + nameLen));
      if (name === targetName) {
        var lp = localOff;
        if (readU32(buf, lp) !== 0x04034b50) throw new Error('本地文件头损坏。');
        var lNameLen = readU16(buf, lp + 26);
        var lExtraLen = readU16(buf, lp + 28);
        var dataStart = lp + 30 + lNameLen + lExtraLen;
        var comp = buf.subarray(dataStart, dataStart + compSize);
        if (method === 0) return comp;
        if (method === 8) {
          if (!decompressFn) throw new Error('该文件使用了压缩，当前浏览器不支持解压（请用现代浏览器或先转存为 .txt）。');
          return await decompressFn(comp);
        }
        throw new Error('不支持的压缩方式（method=' + method + '）。');
      }
      p += 46 + nameLen + extraLen + commentLen;
    }
    throw new Error('在 docx 中找不到 ' + targetName + '。');
  }

  // docx -> 纯文本：每段一行，跳过空段；w:tab -> 制表符，w:br/w:cr -> 换行
  async function extractDocxText(arrayBuffer, decompressFn) {
    var xmlBytes = await readZipEntry(arrayBuffer, 'word/document.xml', decompressFn);
    var xml = bytesToStr(xmlBytes);
    var paras = [];
    var re = /<w:p[\s>][\s\S]*?<\/w:p>|<w:p\s*\/>/g, m;
    while ((m = re.exec(xml)) !== null) {
      var pXml = m[0];
      var text = '';
      var re2 = /<w:t[^>]*>([^<]*)<\/w:t>|<w:tab\s*\/>|<w:br\s*\/>|<w:br[\s>][\s\S]*?<\/w:br>|<w:cr\s*\/>/g, m2;
      while ((m2 = re2.exec(pXml)) !== null) {
        if (m2[1] !== undefined) text += xmlUnescape(m2[1]);
        else if (m2[0].indexOf('w:tab') >= 0) text += '\t';
        else text += '\n';
      }
      if (text.trim()) paras.push(text);
    }
    if (!paras.length) throw new Error('该 docx 中没有可读取的正文段落。');
    return paras.join('\n');
  }

  // 浏览器默认解压：DecompressionStream('deflate-raw')
  async function browserDecompress(comp) {
    var stream = new Blob([comp]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    var ab = await new Response(stream).arrayBuffer();
    return new Uint8Array(ab);
  }

  var api = {
    crc32: crc32, buildZip: buildZip, buildDocxBytes: buildDocxBytes,
    mergeTurns: mergeTurns,
    readZipEntry: readZipEntry, extractDocxText: extractDocxText,
    browserDecompress: browserDecompress, xmlEscape: xmlEscape, xmlUnescape: xmlUnescape
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ToolCDocx = api;
})(typeof window !== 'undefined' ? window : globalThis);
