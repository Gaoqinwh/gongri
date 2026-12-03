// 生成 Word 文档（.docx）。不依赖任何库：手写 OOXML，打进一个 stored ZIP。
const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const FONT = '微软雅黑';
const INK = '1C1C1E';
const MUTED = '7A7A7A';
const GREEN = '1F7A52';
const OT = '9A5B00';
const PAY = '2F6F8F';
const LINE = 'C9D3CD';
const HEAD_FILL = 'EAF2EC';
const DETAIL_FILL = 'F6F8F6';
const BALANCE_FILL = 'EAF2EC';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const encoder = new TextEncoder();

function escapeXml(text) {
  return String(text)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function run(text, options = {}) {
  const { bold = false, size = 18, color = INK } = options;
  return (
    '<w:r><w:rPr>' +
    `<w:rFonts w:ascii="${FONT}" w:eastAsia="${FONT}" w:hAnsi="${FONT}"/>` +
    (bold ? '<w:b/>' : '') +
    (color ? `<w:color w:val="${color}"/>` : '') +
    `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>` +
    '</w:rPr>' +
    `<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`
  );
}

function paragraph(content, options = {}) {
  const {
    align = 'left',
    before = 0,
    after = 0,
    line = 240,
    keepNext = false,
    shade,
    indent,
  } = options;
  const runs = Array.isArray(content) ? content.join('') : content;
  return (
    '<w:p><w:pPr>' +
    (keepNext ? '<w:keepNext/>' : '') +
    (shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>` : '') +
    `<w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/>` +
    (indent ? `<w:ind w:left="${indent}" w:right="${indent}"/>` : '') +
    `<w:jc w:val="${align}"/></w:pPr>` +
    runs +
    '</w:p>'
  );
}

function cell(content, width, options = {}) {
  const { fill, span } = options;
  const paragraphs = Array.isArray(content) ? content.join('') : content;
  return (
    '<w:tc><w:tcPr>' +
    `<w:tcW w:w="${width}" w:type="dxa"/>` +
    (span ? `<w:gridSpan w:val="${span}"/>` : '') +
    (fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : '') +
    '<w:vAlign w:val="center"/>' +
    '</w:tcPr>' +
    paragraphs +
    '</w:tc>'
  );
}

function row(cells, options = {}) {
  const { header = false } = options;
  return (
    '<w:tr><w:trPr>' +
    '<w:cantSplit/>' +
    (header ? '<w:tblHeader/>' : '') +
    '</w:trPr>' +
    cells.join('') +
    '</w:tr>'
  );
}

function table(widths, rows) {
  const total = widths.reduce((sum, width) => sum + width, 0);
  const borders =
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="${LINE}"/>`;
  return (
    '<w:tbl><w:tblPr>' +
    `<w:tblW w:w="${total}" w:type="dxa"/>` +
    '<w:jc w:val="center"/>' +
    '<w:tblInd w:w="0" w:type="dxa"/>' +
    `<w:tblBorders>${borders}</w:tblBorders>` +
    '<w:tblLayout w:type="fixed"/>' +
    '<w:tblCellMar>' +
    '<w:top w:w="70" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>' +
    '<w:bottom w:w="70" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>' +
    '</w:tblCellMar>' +
    '</w:tblPr>' +
    `<w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
    rows.join('') +
    '</w:tbl>'
  );
}

const TABLE_WIDTH = 8600;

/// 一天的明细表：日期 / 状态 / 工日 / 加班 / 工资 / 备注。
/// 加班时间段写进「加班」格，备注（含生活费金额）写进「备注」格，不再单独占一行。
function rowsTable(rows, fields = {}, groups = null) {
  const show = {
    days: fields.days !== false,
    overtime: fields.overtime !== false,
    wage: fields.wage !== false,
    paid: fields.paid !== false,
    note: fields.note !== false,
  };
  const all = [
    { key: 'date', label: '日期', width: 2000, align: 'left' },
    { key: 'status', label: '状态', width: 1650, align: 'center' },
    { key: 'days', label: '工日', width: 1150, align: 'center' },
    { key: 'overtime', label: '加班', width: 2100, align: 'center' },
    { key: 'wage', label: '工资', width: 1800, align: 'right' },
    { key: 'paid', label: '支账', width: 1600, align: 'right' },
    { key: 'note', label: '备注', width: 1800, align: 'left' },
  ];
  const cols = all.filter((col) => col.key === 'date' || col.key === 'status' || show[col.key]);
  const totalBase = cols.reduce((sum, col) => sum + col.width, 0);
  const widths = cols.map((col) => Math.round((col.width / totalBase) * TABLE_WIDTH));
  const span = cols.length;

  const head = row(
    cols.map((col, index) =>
      cell(
        paragraph(run(col.label, { bold: true, size: 18, color: '1F3A2D' }), {
          align: 'center',
        }),
        widths[index],
        { fill: HEAD_FILL }
      )
    ),
    { header: true }
  );

  const body = [];
  const emitRow = (item) => {
    const isPayment = Boolean(item.paid);
    const cells = cols.map((col, index) => {
      const width = widths[index];
      if (col.key === 'date') {
        return cell(paragraph(run(item.date, { size: 18 }), { align: 'left' }), width);
      }
      if (col.key === 'status') {
        return cell(
          paragraph(
            run(item.status, {
              size: 18,
              bold: item.status === '上班',
              color: item.status === '上班' ? GREEN : item.status === '离场' ? OT : MUTED,
            }),
            { align: 'center' }
          ),
          width
        );
      }
      if (col.key === 'days') {
        return cell(
          paragraph(run(item.days, { size: 18, bold: true }), { align: 'center' }),
          width
        );
      }
      if (col.key === 'overtime') {
        const paras = [
          paragraph(
            run(item.hours ? `${item.hours} 小时` : '—', {
              size: 18,
              bold: Boolean(item.hours),
              color: item.hours ? OT : 'A8A8A8',
            }),
            { align: 'center', after: item.overtime ? 30 : 0 }
          ),
        ];
        if (item.overtime) {
          paras.push(
            paragraph(run(item.overtime, { size: 15, color: MUTED }), { align: 'center' })
          );
        }
        return cell(paras, width);
      }
      if (col.key === 'wage') {
        return cell(
          paragraph(run(item.wage, { size: 18, bold: true }), { align: 'right' }),
          width
        );
      }
      if (col.key === 'paid') {
        return cell(
          paragraph(run(item.paid || '—', {
            size: 17,
            bold: Boolean(item.paid),
            color: item.paid ? PAY : 'A8A8A8',
          }), { align: 'right' }),
          width
        );
      }
      // 备注列只放备注文字，金额在单独的「支账」列里
      const parts = [];
      if (item.note && item.note !== '无') {
        parts.push(run(item.note, { size: 17, color: MUTED }));
      }
      return cell(
        paragraph(parts.length ? parts : run('—', { size: 17, color: 'A8A8A8' }), {
          align: 'left',
        }),
        width
      );
    });
    body.push(row(cells));
  };

  if (groups && groups.length > 0) {
    groups.forEach((group) => {
      body.push(
        row([
          cell(
            paragraph(run(group.label, { bold: true, size: 20, color: GREEN }), {
              align: 'left',
              before: 120,
            }),
            TABLE_WIDTH,
            { span, fill: 'EDF4EF' }
          ),
        ])
      );
      group.rows.forEach(emitRow);
      // 月合计也要跟着「内容」开关走，不然只想要工时的表会漏出金额
      const raw = group.summary.raw || {};
      const bits = [];
      if (show.days && raw.days) bits.push(`${group.summary.days} 个工日`);
      if (show.overtime && raw.hours) bits.push(`加班 ${group.summary.hours} 小时`);
      if (show.wage) bits.push(`工资 ${group.summary.wage}`);
      if (show.paid && raw.paid) bits.push(`支账 ${group.summary.paid}`);
      body.push(
        row([
          cell(
            paragraph(run(`本月合计：${bits.join('  ·  ')}`, { size: 17, bold: true, color: INK }), {
              align: 'right',
            }),
            TABLE_WIDTH,
            { span, fill: 'F7FAF8' }
          ),
        ])
      );
    });
  } else {
    rows.forEach(emitRow);
  }

  const tableNote = row([
    cell(
      paragraph(
        run(
          fields.wage !== false || fields.paid !== false
            ? '工资 = 工日 × 日薪 + 加班小时 × 加班时薪　·　余额 = 项目累计工资 − 项目累计支账　·　支账含生活费 / 借支 / 罚款扣款 / 结清工资。'
            : '工日按 0.5 / 1 天记，加班按小时记，只统计工时。',
          { size: 15, color: MUTED }
        ),
        { align: 'left' }
      ),
      TABLE_WIDTH,
      { span, fill: 'FBFCFB' }
    ),
  ]);

  return table(widths, [head, ...body, tableNote]);
}

function divider() {
  return (
    '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="31785A"/></w:pBdr>' +
    '<w:spacing w:before="260" w:after="100"/></w:pPr></w:p>'
  );
}

function pageBreak() {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

/// 每个项目的「总结」：本期工日/加班/出勤、工资与支账、项目累计与余额。
function summaryXml(section, periodWord, fields = {}) {
  const month = section.month;
  const totals = section.totals;
  const show = {
    days: fields.days !== false,
    overtime: fields.overtime !== false,
    wage: fields.wage !== false,
    paid: fields.paid !== false,
  };
  const headParts = [];
  if (show.days) headParts.push(run(`${periodWord} ${month.days} 个工日`, { size: 19, bold: true }));
  const tail = [];
  if (show.overtime) tail.push(`加班 ${month.hours} 小时`);
  tail.push(`上班 ${month.worked} 天 · 休息 ${month.rested} 天`);
  if (month.leaves > 0) tail.push(`离场 ${month.leaves} 天`);
  headParts.push(run(`${show.days ? ' · ' : ''}${tail.join(' · ')}`, { size: 19, color: INK }));

  const moneyParts = [];
  if (show.wage) {
    moneyParts.push(run(`${periodWord}工资 `, { size: 20, color: MUTED }));
    moneyParts.push(run(month.wage, { size: 20, bold: true }));
  }
  if (show.paid) {
    moneyParts.push(run(`${moneyParts.length ? '　　' : ''}${periodWord}支账 `, { size: 20, color: MUTED }));
    moneyParts.push(run(month.paid, { size: 20, bold: true }));
  }

  const totalParts = [];
  if (show.wage) {
    totalParts.push(run('项目累计工资 ', { size: 20, color: MUTED }));
    totalParts.push(run(totals.wage, { size: 20, bold: true }));
  }
  if (show.paid) {
    totalParts.push(run(`${totalParts.length ? '　　' : ''}累计支账 `, { size: 20, color: MUTED }));
    totalParts.push(run(totals.paid, { size: 20, bold: true }));
  }

  return (
    paragraph(run('总结', { bold: true, size: 27, color: '1F3A2D' }), {
      after: 90,
      keepNext: true,
    }) +
    paragraph(headParts, { after: 70 }) +
    (moneyParts.length
      ? paragraph(moneyParts, { after: 40 })
      : '') +
    (totalParts.length
      ? paragraph(totalParts, { after: 60 })
      : '') +
    (section.opening && show.balance !== false
      ? paragraph(
          [
            run(`期初余额 ${section.opening.balance}`, { size: 18, color: MUTED }),
            run(`　→　本期净增 ${section.periodDelta}`, { size: 18, color: MUTED }),
            run(`　→　期末余额 ${totals.balance}`, { size: 18, color: MUTED }),
          ],
          { after: 110 }
        )
      : '') +
    (fields.balance !== false
      ? paragraph(
          [
            run(`${totals.balanceLabel} `, { size: 24, bold: true, color: '1F3A2D' }),
            run(totals.balance, {
              size: 30,
              bold: true,
              color: totals.negative ? OT : GREEN,
            }),
          ],
          { shade: BALANCE_FILL, indent: 120, before: 60, after: 140 }
        )
      : '')
  );
}

/// 多个项目时每节开头的项目名和这段时间。
function sectionHead(section) {
  const rate = section.rate || {};
  const rateText = rate.daily
    ? `日薪 ${rate.daily} · 时薪 ${rate.hourly} · 加班时薪 ${rate.otHourly}`
    : '';
  return (
    paragraph(run(section.project, { bold: true, size: 30, color: '1F3A2D' }), {
      after: 40,
      keepNext: true,
    }) +
    paragraph(run(`${section.periodLabel} 记工明细`, { size: 20, color: MUTED }), {
      after: rateText ? 40 : 160,
      keepNext: true,
    }) +
    (rateText
      ? paragraph(run(rateText, { size: 18, color: MUTED }), { after: 160, keepNext: true })
      : '')
  );
}

/// 多项目导出最后的合计：这段时间的和、项目累计的，都列出来。
function grandXml(grand, count, periodWord, fields = {}) {
  const show = {
    wage: fields.wage !== false,
    paid: fields.paid !== false,
  };
  const periodParts = [];
  if (show.wage) {
    periodParts.push(run(`${periodWord}工资 `, { size: 20, color: MUTED }));
    periodParts.push(run(grand.periodWage, { size: 20, bold: true }));
  }
  if (show.paid) {
    periodParts.push(run(`${periodParts.length ? '　　' : ''}${periodWord}支账 `, { size: 20, color: MUTED }));
    periodParts.push(run(grand.periodPaid, { size: 20, bold: true }));
  }
  const totalParts = [];
  if (show.wage) {
    totalParts.push(run('项目累计工资 ', { size: 20, color: MUTED }));
    totalParts.push(run(grand.wage, { size: 20, bold: true }));
  }
  if (show.paid) {
    totalParts.push(run(`${totalParts.length ? '　　' : ''}累计支账 `, { size: 20, color: MUTED }));
    totalParts.push(run(grand.paid, { size: 20, bold: true }));
  }

  return (
    divider() +
    paragraph(run(`合计（${count} 个项目）`, { bold: true, size: 26, color: '1F3A2D' }), {
      after: 100,
      keepNext: true,
    }) +
    (periodParts.length ? paragraph(periodParts, { after: 60 }) : '') +
    (totalParts.length ? paragraph(totalParts, { after: 90 }) : '') +
    (fields.balance !== false
      ? paragraph(
          [
            run(`${grand.balanceLabel} `, { size: 24, bold: true, color: '1F3A2D' }),
            run(grand.balance, { size: 30, bold: true, color: grand.negative ? OT : GREEN }),
          ],
          { shade: BALANCE_FILL, indent: 120, before: 60, after: 140 }
        )
      : '')
  );
}

function documentXml(data) {
  const sections = data.sections || [];
  const multi = sections.length > 1;
  const periodWord = data.periodWord || '本月';

  const head =
    paragraph(run(data.title || '记工表', { bold: true, size: 36, color: '1F3A2D' }), {
      align: 'center',
      after: 80,
    }) +
    paragraph(run(data.subtitle || '', { size: 22, color: MUTED }), {
      align: 'center',
      after: 40,
    }) +
    paragraph(run(`导出时间：${data.generatedAt}`, { size: 17, color: '9A9A9A' }), {
      align: 'center',
      after: 200,
    });

  // 单项目导出时，标题下面也标一下单价，老板核对时不用再问
  const onlySection = sections[0];
  const onlyRate = !multi && onlySection && onlySection.rate ? onlySection.rate : null;
  const rateLine =
    onlyRate && onlyRate.daily
      ? paragraph(
          run(
            `日薪 ${onlyRate.daily}　·　时薪 ${onlyRate.hourly}　·　加班时薪 ${onlyRate.otHourly}`,
            { size: 18, color: MUTED }
          ),
          { align: 'center', after: 180 }
        )
      : '';

  const parts = [rateLine];
  sections.forEach((section, index) => {
    if (index > 0) parts.push(pageBreak());
    if (multi) parts.push(sectionHead(section));
    parts.push(rowsTable(section.rows, data.fields, section.months || null));
    parts.push(divider());
    parts.push(summaryXml(section, periodWord, data.fields));
  });
  if (multi && data.grand) parts.push(grandXml(data.grand, sections.length, periodWord, data.fields));

  const signLine = paragraph(
    [
      run('工人签字：', { size: 18, color: INK }),
      run('＿＿＿＿＿＿＿＿', { size: 18, color: INK }),
      run('　　老板签字：', { size: 18, color: INK }),
      run('＿＿＿＿＿＿＿＿', { size: 18, color: INK }),
    ],
    { before: 360, after: 80 }
  );
  const dateLine = paragraph(
    [
      run('日期：', { size: 18, color: INK }),
      run('＿＿＿＿年＿＿月＿＿日', { size: 18, color: INK }),
      run('　　核对无误后双方各留一份', { size: 15, color: '9A9A9A' }),
    ],
    { after: 120 }
  );

  const footer = paragraph(run('由「记工」导出', { size: 15, color: '9A9A9A' }), {
    align: 'right',
    before: 120,
  });

  return (
    XML_HEAD +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:body>' +
    head +
    parts.join('') +
    signLine +
    dateLine +
    footer +
    '<w:sectPr>' +
    '<w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="851" w:footer="992" w:gutter="0"/>' +
    '</w:sectPr>' +
    '</w:body></w:document>'
  );
}

function stylesXml() {
  return (
    XML_HEAD +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults><w:rPrDefault><w:rPr>' +
    `<w:rFonts w:ascii="${FONT}" w:eastAsia="${FONT}" w:hAnsi="${FONT}"/>` +
    '<w:sz w:val="21"/><w:szCs w:val="21"/>' +
    '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>' +
    '</w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
    '</w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '</w:styles>'
  );
}

function contentTypesXml() {
  return (
    XML_HEAD +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>'
  );
}

function rootRelsXml() {
  return (
    XML_HEAD +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    '</Relationships>'
  );
}

function documentRelsXml() {
  return (
    XML_HEAD +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>'
  );
}

function coreXml(data) {
  return (
    XML_HEAD +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${escapeXml(data.title || '记工表')}</dc:title>` +
    '<dc:creator>记工</dc:creator><cp:lastModifiedBy>记工</cp:lastModifiedBy>' +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${data.iso}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${data.iso}</dcterms:modified>` +
    '</cp:coreProperties>'
  );
}

function appXml() {
  return (
    XML_HEAD +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>记工</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
    '</Properties>'
  );
}

const crcTable = (() => {
  const table = new Uint32Array(256);
  for (let index = 0; index < 256; index += 1) {
    let value = index;
    for (let bit = 0; bit < 8; bit += 1) {
      value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    }
    table[index] = value >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let index = 0; index < bytes.length; index += 1) {
    crc = crcTable[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

const u16 = (value) => [value & 0xff, (value >>> 8) & 0xff];
const u32 = (value) => [
  value & 0xff,
  (value >>> 8) & 0xff,
  (value >>> 16) & 0xff,
  (value >>> 24) & 0xff,
];

function zip(files) {
  const chunks = [];
  const directory = [];
  let offset = 0;

  for (const file of files) {
    const name = encoder.encode(file.name);
    const bytes = encoder.encode(file.content);
    const crc = crc32(bytes);
    const local = [
      ...u32(0x04034b50),
      ...u16(20),
      ...u16(0x0800),
      ...u16(0),
      ...u16(0),
      ...u16(0),
      ...u32(crc),
      ...u32(bytes.length),
      ...u32(bytes.length),
      ...u16(name.length),
      ...u16(0),
    ];
    chunks.push(new Uint8Array(local), name, bytes);
    directory.push({ name, crc, size: bytes.length, offset });
    offset += local.length + name.length + bytes.length;
  }

  const directoryStart = offset;
  for (const item of directory) {
    const header = [
      ...u32(0x02014b50),
      ...u16(20),
      ...u16(20),
      ...u16(0x0800),
      ...u16(0),
      ...u16(0),
      ...u16(0),
      ...u32(item.crc),
      ...u32(item.size),
      ...u32(item.size),
      ...u16(item.name.length),
      ...u16(0),
      ...u16(0),
      ...u16(0),
      ...u16(0),
      ...u32(0),
      ...u32(item.offset),
    ];
    chunks.push(new Uint8Array(header), item.name);
    offset += header.length + item.name.length;
  }

  const directorySize = offset - directoryStart;
  chunks.push(
    new Uint8Array([
      ...u32(0x06054b50),
      ...u16(0),
      ...u16(0),
      ...u16(directory.length),
      ...u16(directory.length),
      ...u32(directorySize),
      ...u32(directoryStart),
      ...u16(0),
    ])
  );

  return new Blob(chunks, { type: DOCX_MIME });
}

export function buildWorkDocx(data) {
  return zip([
    { name: '[Content_Types].xml', content: contentTypesXml() },
    { name: '_rels/.rels', content: rootRelsXml() },
    { name: 'docProps/core.xml', content: coreXml(data) },
    { name: 'docProps/app.xml', content: appXml() },
    { name: 'word/document.xml', content: documentXml(data) },
    { name: 'word/_rels/document.xml.rels', content: documentRelsXml() },
    { name: 'word/styles.xml', content: stylesXml() },
  ]);
}

export function safeFileName(text) {
  return String(text || '')
    .replace(/[\\/:*?"<>|]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export async function saveFile(blob, filename, mime) {
  if (typeof File === 'function' && navigator.canShare) {
    const file = new File([blob], filename, { type: mime || blob.type });
    try {
      if (navigator.canShare({ files: [file] })) {
        await navigator.share({ files: [file], title: filename });
        return 'shared';
      }
    } catch (error) {
      if (error && error.name === 'AbortError') return 'cancelled';
    }
  }

  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  link.rel = 'noopener';
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 8000);
  return 'downloaded';
}

export async function saveDocx(blob, filename) {
  return saveFile(blob, filename, DOCX_MIME);
}
