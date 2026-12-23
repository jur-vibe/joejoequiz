// Vercel serverless function: maakt een xlsx van de antwoorden en mailt die via Resend.
// Geen npm-dependencies nodig.
const zlib = require('zlib');

const MAIL_TO = process.env.MAIL_TO || 'jurjenijsseldijk@gmail.com';
const MAIL_TO_2 = process.env.MAIL_TO_2 || 'rubenijsseldijk32@gmail.com';
const MAIL_FROM = process.env.MAIL_FROM || 'JoeJoe-quiz <onboarding@resend.dev>';

/* ---------- minimale xlsx-schrijver ---------- */
const CRC_TABLE = (function () {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}
function zip(files) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  files.forEach(function (f) {
    const name = Buffer.from(f.name, 'utf8');
    const raw = Buffer.from(f.data, 'utf8');
    const comp = zlib.deflateRawSync(raw);
    const crc = crc32(raw);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(0, 10);
    lh.writeUInt16LE(0x21, 12);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18);
    lh.writeUInt32LE(raw.length, 22);
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(0, 28);
    const local = Buffer.concat([lh, name, comp]);
    locals.push(local);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0);
    ch.writeUInt16LE(20, 4);
    ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(0x0800, 8);
    ch.writeUInt16LE(8, 10);
    ch.writeUInt16LE(0, 12);
    ch.writeUInt16LE(0x21, 14);
    ch.writeUInt32LE(crc, 16);
    ch.writeUInt32LE(comp.length, 20);
    ch.writeUInt32LE(raw.length, 24);
    ch.writeUInt16LE(name.length, 28);
    ch.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([ch, name]));
    offset += local.length;
  });
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(cd.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat(locals.concat([cd, end]));
}
function xesc(s) {
  return String(s == null ? '' : s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}
function cell(ref, text, style) {
  return '<c r="' + ref + '" t="inlineStr" s="' + style + '"><is><t xml:space="preserve">' + xesc(text) + '</t></is></c>';
}
function buildXlsx(name, when, rows) {
  const lines = [];
  lines.push('<row r="1">' + cell('A1', 'JoeJoe-quiz 2027', 3) + '</row>');
  lines.push('<row r="2">' + cell('A2', 'Naam', 2) + cell('B2', name, 1) + '</row>');
  lines.push('<row r="3">' + cell('A3', 'Ingevuld op', 2) + cell('B3', when, 1) + '</row>');
  lines.push('<row r="5">' + cell('A5', 'Nr', 4) + cell('B5', 'Vraag', 4) + cell('C5', 'Antwoord', 4) + '</row>');
  rows.forEach(function (r, i) {
    const n = 6 + i;
    if (r.kop) {
      lines.push('<row r="' + n + '">' + cell('A' + n, '', 4) + cell('B' + n, r.kop, 4) + cell('C' + n, '', 4) + '</row>');
    } else {
      lines.push('<row r="' + n + '">' + cell('A' + n, r.nr, 1) + cell('B' + n, r.vraag, 1) + cell('C' + n, r.antwoord, 1) + '</row>');
    }
  });
  const sheet =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetViews><sheetView workbookViewId="0"><pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
    '<cols><col min="1" max="1" width="7" customWidth="1"/><col min="2" max="2" width="60" customWidth="1"/><col min="3" max="3" width="90" customWidth="1"/></cols>' +
    '<sheetData>' + lines.join('') + '</sheetData></worksheet>';
  const styles =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="16"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFD23F"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="5">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="49" fontId="1" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '<xf numFmtId="49" fontId="2" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="49" fontId="1" fillId="2" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  return zip([
    { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' },
    { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
    { name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Antwoorden" sheetId="1" r:id="rId1"/></sheets></workbook>' },
    { name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
    { name: 'xl/styles.xml', data: styles },
    { name: 'xl/worksheets/sheet1.xml', data: sheet }
  ]);
}

/* ---------- handler ---------- */
function clean(v, max) {
  return String(v == null ? '' : v).replace(/\r/g, '').slice(0, max);
}
module.exports = async function handler(req, res) {
  if (req.method !== 'POST') {
    res.status(405).json({ ok: false, error: 'Alleen POST' });
    return;
  }
  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    if (!body || typeof body.name !== 'string' || !Array.isArray(body.rows) || body.rows.length > 60) {
      res.status(400).json({ ok: false, error: 'Ongeldige inzending' });
      return;
    }
    const name = clean(body.name, 80).trim();
    if (name.length < 2) {
      res.status(400).json({ ok: false, error: 'Naam ontbreekt' });
      return;
    }
    const targets = [{ key: process.env.RESEND_API_KEY, to: MAIL_TO }];
    if (process.env.RESEND_API_KEY_2) targets.push({ key: process.env.RESEND_API_KEY_2, to: MAIL_TO_2 });
    if (!targets[0].key) {
      res.status(500).json({ ok: false, error: 'RESEND_API_KEY ontbreekt op de server' });
      return;
    }
    const rows = body.rows.map(function (r) {
      if (r && r.kop) return { kop: clean(r.kop, 100) };
      return { nr: clean(r && r.nr, 4), vraag: clean(r && r.vraag, 500), antwoord: clean(r && r.antwoord, 5000) };
    });
    const now = new Date();
    const when = now.toLocaleString('nl-NL', { timeZone: 'Europe/Amsterdam', dateStyle: 'long', timeStyle: 'short' });
    const stamp = now.toLocaleString('sv-SE', { timeZone: 'Europe/Amsterdam' }).replace(/[: ]/g, '.');
    const safeName = name.replace(/[\\\/:*?"<>|\n]/g, ' ');
    const xlsx = buildXlsx(name, when, rows);
    const filename = 'JoeJoe-quiz 2027 - ' + safeName + ' (' + stamp + ').xlsx';
    const content = xlsx.toString('base64');

    const results = await Promise.allSettled(
      targets.map(async function (t) {
        const r = await fetch('https://api.resend.com/emails', {
          method: 'POST',
          headers: { Authorization: 'Bearer ' + t.key, 'Content-Type': 'application/json' },
          body: JSON.stringify({
            from: MAIL_FROM,
            to: [t.to],
            subject: 'JoeJoe-quiz 2027 - antwoorden van ' + safeName,
            text: 'Antwoorden van ' + name + ' zijn binnen (' + when + ').\n\nHet xlsx-bestand zit als bijlage. Upload het in Google Drive en open met Google Spreadsheets als je er een Google Spreadsheet van wilt maken.',
            attachments: [{ filename: filename, content: content }]
          })
        });
        if (!r.ok) throw new Error('Resend ' + r.status + ': ' + (await r.text()));
        return true;
      })
    );
    results.forEach(function (r, i) {
      if (r.status === 'rejected') console.error('Mail ' + (i + 1) + ' mislukt', String(r.reason));
    });
    if (results.every(function (r) { return r.status === 'rejected'; })) {
      res.status(502).json({ ok: false, error: 'Mail versturen mislukt' });
      return;
    }
    res.status(200).json({ ok: true });
  } catch (e) {
    console.error(e);
    res.status(500).json({ ok: false, error: 'Serverfout' });
  }
};
module.exports.buildXlsx = buildXlsx;
