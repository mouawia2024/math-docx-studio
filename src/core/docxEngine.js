// Surgical OOXML Engine for .docx / .dotx template preservation & injection
// NEVER rebuilds a blank document: strictly preserves headers, footers, media,
// drawings, badges, styles, fonts, relationships, and sectPr XML parts!

import JSZip from 'jszip';
import { parseWorksheet, computeWorksheetStats, normalizeDigits } from './formatter.js';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

function xmlEscape(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function stripTags(xml) {
  return String(xml || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
}

function extractTextFromXmlPart(xml) {
  const matches = [];
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
  let m;
  while ((m = re.exec(xml)) !== null) {
    matches.push(m[1]);
  }
  return matches.join(' ').replace(/\s+/g, ' ').trim();
}

export async function inspectTemplate(arrayBuffer, fileName = 'modele_2025.docx') {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch {
    throw new Error('الملف المختار ليس قالب Word صالحًا (.dotx / .docx). تأكّد من صيغة الملف.');
  }
  const files = Object.keys(zip.files).filter((f) => !zip.files[f].dir);

  const hasDocumentXml = files.includes('word/document.xml');
  if (!hasDocumentXml) {
    throw new Error('الملف المرفوع ليس قالب Word صالحًا (يفتقد إلى word/document.xml).');
  }

  const headerFiles = files.filter((f) => /^word\/header\d*\.xml$/i.test(f)).sort();
  const footerFiles = files.filter((f) => /^word\/footer\d*\.xml$/i.test(f)).sort();
  const mediaFiles = files.filter((f) => /^word\/media\//i.test(f)).sort();
  const isDotx = /\.dotx$/i.test(fileName);
  const isDotm = /\.dotm$/i.test(fileName);

  const headerTexts = [];
  for (const hf of headerFiles) {
    const content = await zip.file(hf).async('string');
    const txt = extractTextFromXmlPart(content);
    if (txt) headerTexts.push(txt);
  }

  const footerTexts = [];
  for (const ff of footerFiles) {
    const content = await zip.file(ff).async('string');
    const txt = extractTextFromXmlPart(content);
    if (txt) footerTexts.push(txt);
  }

  const docXml = await zip.file('word/document.xml').async('string');
  const hasSectPr = /<w:sectPr[\s>]/.test(docXml);
  const hasHeaderRef = /<w:headerReference[\s>]/.test(docXml);
  const hasFooterRef = /<w:footerReference[\s>]/.test(docXml);

  // Detect printable page width in twips from sectPr (default A4 11906 - 2*850 = 10206)
  let pageWidthTwips = 11906;
  let marginLeftTwips = 850;
  let marginRightTwips = 850;
  const pgSzMatch = docXml.match(/<w:pgSz[^>]*w:w="(\d+)"/);
  if (pgSzMatch) pageWidthTwips = Number(pgSzMatch[1]);
  const pgMarMatch = docXml.match(/<w:pgMar[^>]*>/);
  if (pgMarMatch) {
    const ml = pgMarMatch[0].match(/w:left="(\d+)"/);
    const mr = pgMarMatch[0].match(/w:right="(\d+)"/);
    if (ml) marginLeftTwips = Number(ml[1]);
    if (mr) marginRightTwips = Number(mr[1]);
  }
  const printableWidthTwips = Math.max(5000, pageWidthTwips - marginLeftTwips - marginRightTwips);

  // Detect known visual badges in header/footer text
  const combinedMeta = `${headerTexts.join(' ')} ${footerTexts.join(' ')}`;
  const detectedBadges = [];
  if (combinedMeta.includes('رياضيات')) detectedBadges.push('رياضيات');
  if (combinedMeta.includes('الخامسة')) detectedBadges.push('الخامسة ج - د');
  if (combinedMeta.includes('معاوية')) detectedBadges.push('معاوية المجيد');

  return {
    fileName,
    isDotx,
    isDotm,
    headerCount: headerFiles.length,
    footerCount: footerFiles.length,
    mediaCount: mediaFiles.length,
    hasSectPr,
    hasHeaderRef,
    hasFooterRef,
    printableWidthTwips,
    headerTexts,
    footerTexts,
    detectedBadges,
    mediaNames: mediaFiles.map((f) => f.replace(/^word\/media\//i, '')),
    totalParts: files.length,
  };
}

// Extract text, tables, and math fractions from an input .docx file
export async function extractFromDocx(arrayBuffer, options = {}) {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch {
    throw new Error('الملف المختار ليس ملف Word صالحًا (.docx). تأكّد من صيغة الملف.');
  }
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error('ملف Word غير صالح (لا يحتوي على word/document.xml).');
  }

  const xmlStr = await docFile.async('string');
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
  const parseErr = xmlDoc.querySelector('parsererror');
  if (parseErr) {
    throw new Error('تعذّر قراءة بنية XML داخل ملف Word.');
  }

  const body = xmlDoc.getElementsByTagNameNS(W_NS, 'body')[0] || xmlDoc.getElementsByTagName('w:body')[0];
  if (!body) {
    throw new Error('لا يحتوي ملف Word على جسم مستند (w:body).');
  }

  function readMathNode(node) {
    const local = node.localName;
    if (local === 'f') {
      const numNode = Array.from(node.childNodes).find((n) => n.localName === 'num');
      const denNode = Array.from(node.childNodes).find((n) => n.localName === 'den');
      const num = numNode ? readMathNode(numNode).trim() : '';
      const den = denNode ? readMathNode(denNode).trim() : '';
      if (num && den) return `${num}/${den}`;
    }
    if (local === 't') {
      return node.textContent || '';
    }
    let out = '';
    for (const child of node.childNodes) {
      if (child.nodeType === 1) {
        out += readMathNode(child);
      }
    }
    return out;
  }

  function readParagraphText(pNode) {
    let out = '';
    const walk = (el) => {
      for (const child of el.childNodes) {
        if (child.nodeType !== 1) continue;
        const ln = child.localName;
        const ns = child.namespaceURI;
        if (ns === M_NS && (ln === 'oMath' || ln === 'oMathPara')) {
          out += readMathNode(child);
        } else if (ln === 't' && ns === W_NS) {
          out += child.textContent || '';
        } else if (ln === 'tab' && ns === W_NS) {
          out += ' ';
        } else if ((ln === 'br' || ln === 'cr') && ns === W_NS) {
          out += '\n';
        } else if (ln === 'noBreakHyphen') {
          out += '-';
        } else if (ln === 'r' || ln === 'hyperlink' || ln === 'smartTag' || ln === 'ins' || ln === 'sdt' || ln === 'sdtContent') {
          walk(child);
        }
      }
    };
    walk(pNode);
    return options.normalizeEasternDigits !== false ? normalizeDigits(out) : out;
  }

  const lines = [];
  let tableCount = 0;

  for (const child of body.childNodes) {
    if (child.nodeType !== 1) continue;
    const ln = child.localName;
    if (ln === 'p') {
      const text = readParagraphText(child).replace(/\u00A0/g, ' ').trimEnd();
      if (text.trim() !== '') {
        lines.push(text.trim());
      } else if (lines.length > 0 && lines[lines.length - 1] !== '') {
        lines.push('');
      }
    } else if (ln === 'tbl') {
      tableCount++;
      const rows = Array.from(child.childNodes).filter((n) => n.nodeType === 1 && n.localName === 'tr');
      const mdRows = [];
      for (const tr of rows) {
        const cells = Array.from(tr.childNodes).filter((n) => n.nodeType === 1 && n.localName === 'tc');
        const cellTexts = cells.map((tc) => {
          const paras = Array.from(tc.childNodes).filter((n) => n.nodeType === 1 && n.localName === 'p');
          return paras
            .map((p) => readParagraphText(p).replace(/\u00A0/g, ' ').trim())
            .filter(Boolean)
            .join(' ')
            .replace(/\|/g, ' / ');
        });
        mdRows.push(`| ${cellTexts.join(' | ')} |`);
      }
      if (mdRows.length > 0) {
        if (lines.length > 0 && lines[lines.length - 1] !== '') lines.push('');
        lines.push(...mdRows);
        lines.push('');
      }
    }
  }

  // Trim trailing empty lines
  while (lines.length > 0 && lines[lines.length - 1] === '') lines.pop();

  // Suggest title if the first line is short and not a table or exercise label
  let suggestedTitle = '';
  let contentLines = lines;
  if (
    lines.length > 1 &&
    !lines[0].startsWith('|') &&
    lines[0].length <= 80 &&
    !/(التمرين|التّمرين|الوضعية|الوضعيّة|تمرين|وضعية)\s*(\d|الأو|عدد|:)/.test(lines[0])
  ) {
    suggestedTitle = lines[0];
    contentLines = lines.slice(1);
    while (contentLines.length > 0 && contentLines[0] === '') contentLines.shift();
  }

  return {
    title: suggestedTitle,
    content: contentLines.join('\n'),
    tableCount,
    rawParagraphCount: lines.filter(Boolean).length,
  };
}

// Build <w:rPr> with mandatory IRANSharp font, rFonts, sz & szCs
function buildRunPropsXml({
  fontFamily = 'IRANSharp',
  sizePt = 14,
  bold = false,
  color = null,
  highlight = null,
  rtl = true,
} = {}) {
  const halfPts = Math.round(sizePt * 2);
  let xml = '<w:rPr>';
  xml += `<w:rFonts w:ascii="${xmlEscape(fontFamily)}" w:hAnsi="${xmlEscape(fontFamily)}" w:cs="${xmlEscape(fontFamily)}" w:eastAsia="${xmlEscape(fontFamily)}"/>`;
  if (bold) xml += '<w:b/><w:bCs/>';
  if (color) xml += `<w:color w:val="${xmlEscape(color)}"/>`;
  xml += `<w:sz w:val="${halfPts}"/>`;
  xml += `<w:szCs w:val="${halfPts}"/>`;
  if (highlight) xml += `<w:highlight w:val="${xmlEscape(highlight)}"/>`;
  if (rtl === true) {
    xml += '<w:rtl/>';
  } else if (rtl === false) {
    xml += '<w:rtl w:val="0"/>';
  }
  xml += '</w:rPr>';
  return xml;
}

// Build stacked horizontal bar fraction in OOXML Office Math (m:oMath / m:f bar)
function buildFractionMathXml(num, den, options = {}, sizePt = 14) {
  const fontFamily = options.fontFamily || 'IRANSharp';
  const color = options.colorNumbersRed !== false ? 'FF0000' : null;
  const rPr = buildRunPropsXml({
    fontFamily,
    sizePt,
    bold: false,
    color,
    rtl: false,
  });

  const makeRun = (text) =>
    `<m:r><m:rPr><m:nor/></m:rPr>${rPr}<m:t>${xmlEscape(text)}</m:t></m:r>`;

  return (
    `<m:oMath>` +
    `<m:f>` +
    `<m:fPr><m:type m:val="bar"/></m:fPr>` +
    `<m:num>${makeRun(num)}</m:num>` +
    `<m:den>${makeRun(den)}</m:den>` +
    `</m:f>` +
    `</m:oMath>`
  );
}

// Build paragraph inner runs from tokens
function buildTokensOOXML(tokens, options = {}, { sizePt = 14, baseBold = false, baseColor = null } = {}) {
  const fontFamily = options.fontFamily || 'IRANSharp';
  const colorNumbersRed = options.colorNumbersRed !== false;
  const isolateNumbersLTR = options.isolateNumbersLTR !== false;

  return tokens
    .map((tk) => {
      if (tk.type === 'badge') {
        const rPr = buildRunPropsXml({
          fontFamily,
          sizePt,
          bold: true,
          color: 'FF0000',
          highlight: 'yellow',
          rtl: true,
        });
        return `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(tk.value)}</w:t></w:r>`;
      }
      if (tk.type === 'fraction') {
        return buildFractionMathXml(tk.num, tk.den, options, sizePt);
      }
      if (tk.type === 'number') {
        const rPr = buildRunPropsXml({
          fontFamily,
          sizePt,
          bold: baseBold,
          color: colorNumbersRed ? 'FF0000' : baseColor,
          rtl: isolateNumbersLTR ? false : true,
        });
        return `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(tk.value)}</w:t></w:r>`;
      }
      const rPr = buildRunPropsXml({
        fontFamily,
        sizePt,
        bold: baseBold,
        color: baseColor,
        rtl: true,
      });
      return `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(tk.value)}</w:t></w:r>`;
    })
    .join('');
}

function buildParagraphXml(block, options = {}) {
  const bodySize = Number(options.bodyFontSizePt) || 14;
  const titleSize = Number(options.titleFontSizePt) || 15;

  if (block.type === 'spacer') {
    return `<w:p><w:pPr><w:bidi/><w:spacing w:before="0" w:after="80" w:line="240" w:lineRule="auto"/></w:pPr></w:p>`;
  }

  if (block.type === 'title') {
    const runs = buildTokensOOXML(block.tokens, options, {
      sizePt: titleSize,
      baseBold: true,
      baseColor: '0F4C81',
    });
    return (
      `<w:p>` +
      `<w:pPr>` +
      `<w:bidi/>` +
      `<w:jc w:val="center"/>` +
      `<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="6" w:color="0D9488"/></w:pBdr>` +
      `<w:spacing w:before="80" w:after="180" w:line="320" w:lineRule="auto"/>` +
      `<w:rPr><w:rFonts w:ascii="${xmlEscape(options.fontFamily || 'IRANSharp')}" w:hAnsi="${xmlEscape(options.fontFamily || 'IRANSharp')}" w:cs="${xmlEscape(options.fontFamily || 'IRANSharp')}"/><w:b/><w:bCs/><w:sz w:val="${Math.round(titleSize * 2)}"/><w:szCs w:val="${Math.round(titleSize * 2)}"/></w:rPr>` +
      `</w:pPr>` +
      runs +
      `</w:p>`
    );
  }

  const jcVal = block.align === 'center' ? 'center' : 'right';
  const hasBadge = block.tokens.some((t) => t.type === 'badge');
  const spaceBefore = hasBadge ? '120' : '40';
  const spaceAfter = '100';
  const runs = buildTokensOOXML(block.tokens, options, {
    sizePt: bodySize,
    baseBold: false,
    baseColor: '0F172A',
  });

  return (
    `<w:p>` +
    `<w:pPr>` +
    `<w:bidi/>` +
    `<w:jc w:val="${jcVal}"/>` +
    `<w:spacing w:before="${spaceBefore}" w:after="${spaceAfter}" w:line="340" w:lineRule="auto"/>` +
    `</w:pPr>` +
    runs +
    `</w:p>`
  );
}

function buildTableXml(tableBlock, options = {}, printableWidthTwips = 10206) {
  const bodySize = Number(options.bodyFontSizePt) || 14;
  const fontFamily = options.fontFamily || 'IRANSharp';
  const borderColor = (options.tableBorderColor || '334155').replace('#', '');
  const headerFill = (options.tableHeaderFill || 'E6F2F8').replace('#', '');

  const colCount = Math.max(1, tableBlock.colCount || 1);
  // Fit nicely inside printable width (98% to avoid clipping page borders)
  const tableWidth = Math.min(printableWidthTwips, 10206);
  const colWidth = Math.floor(tableWidth / colCount);
  const lastColWidth = tableWidth - colWidth * (colCount - 1);

  const gridCols = Array.from({ length: colCount }, (_, idx) => {
    const w = idx === colCount - 1 ? lastColWidth : colWidth;
    return `<w:gridCol w:w="${w}"/>`;
  }).join('');

  const rowsXml = tableBlock.rows
    .map((row, rIdx) => {
      const isHeader = rIdx === 0;
      const trPr = `<w:trPr><w:cantSplit/>${isHeader ? '<w:tblHeader/>' : ''}</w:trPr>`;
      const cellsXml = row
        .map((cell, cIdx) => {
          const w = cIdx === colCount - 1 ? lastColWidth : colWidth;
          const shd = isHeader
            ? `<w:shd w:val="clear" w:color="auto" w:fill="${xmlEscape(headerFill)}"/>`
            : '';
          const runs = buildTokensOOXML(cell.tokens, options, {
            sizePt: bodySize,
            baseBold: isHeader,
            baseColor: isHeader ? '0F4C81' : '0F172A',
          });
          return (
            `<w:tc>` +
            `<w:tcPr>` +
            `<w:tcW w:w="${w}" w:type="dxa"/>` +
            shd +
            `<w:vAlign w:val="center"/>` +
            `</w:tcPr>` +
            `<w:p>` +
            `<w:pPr>` +
            `<w:bidi/>` +
            `<w:jc w:val="center"/>` +
            `<w:spacing w:before="40" w:after="40" w:line="280" w:lineRule="auto"/>` +
            `<w:rPr><w:rFonts w:ascii="${xmlEscape(fontFamily)}" w:hAnsi="${xmlEscape(fontFamily)}" w:cs="${xmlEscape(fontFamily)}"/><w:sz w:val="${Math.round(bodySize * 2)}"/><w:szCs w:val="${Math.round(bodySize * 2)}"/></w:rPr>` +
            `</w:pPr>` +
            runs +
            `</w:p>` +
            `</w:tc>`
          );
        })
        .join('');
      return `<w:tr>${trPr}${cellsXml}</w:tr>`;
    })
    .join('');

  return (
    `<w:tbl>` +
    `<w:tblPr>` +
    `<w:bidiVisual/>` +
    `<w:tblW w:w="${tableWidth}" w:type="dxa"/>` +
    `<w:jc w:val="center"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="8" w:space="0" w:color="${xmlEscape(borderColor)}"/>` +
    `<w:left w:val="single" w:sz="8" w:space="0" w:color="${xmlEscape(borderColor)}"/>` +
    `<w:bottom w:val="single" w:sz="8" w:space="0" w:color="${xmlEscape(borderColor)}"/>` +
    `<w:right w:val="single" w:sz="8" w:space="0" w:color="${xmlEscape(borderColor)}"/>` +
    `<w:insideH w:val="single" w:sz="6" w:space="0" w:color="${xmlEscape(borderColor)}"/>` +
    `<w:insideV w:val="single" w:sz="6" w:space="0" w:color="${xmlEscape(borderColor)}"/>` +
    `</w:tblBorders>` +
    `<w:tblCellMar>` +
    `<w:top w:w="90" w:type="dxa"/>` +
    `<w:left w:w="100" w:type="dxa"/>` +
    `<w:bottom w:w="90" w:type="dxa"/>` +
    `<w:right w:w="100" w:type="dxa"/>` +
    `</w:tblCellMar>` +
    `<w:tblLayout w:type="fixed"/>` +
    `</w:tblPr>` +
    `<w:tblGrid>${gridCols}</w:tblGrid>` +
    rowsXml +
    `</w:tbl>` +
    `<w:p><w:pPr><w:bidi/><w:spacing w:before="0" w:after="100"/></w:pPr></w:p>`
  );
}

// Surgically inject new body OOXML inside the ORIGINAL template's word/document.xml
// preserving ALL namespaces, headers, footers, media, drawings, styles, and sectPr!
export async function generateDocxFromTemplate(templateArrayBuffer, { title, content }, options = {}) {
  const zip = await JSZip.loadAsync(templateArrayBuffer);
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error('القالب المرجعي لا يحتوي على word/document.xml');
  }

  let docXml = await docFile.async('string');

  // 1. Ensure xmlns:m is declared on <w:document ...>
  if (!/xmlns:m=/.test(docXml)) {
    docXml = docXml.replace(
      /<w:document(\s)/,
      `<w:document xmlns:m="${M_NS}"$1`
    );
  }

  // 2. Locate <w:body> ... </w:body> precisely using string indices
  // This preserves every single namespace, mc:Ignorable, drawing, and prefix on the root element!
  const bodyOpenMatch = docXml.match(/<w:body(?:\s[^>]*)?>/);
  if (!bodyOpenMatch) {
    throw new Error('تعذّر العثور على وسم <w:body> داخل القالب المرجعي.');
  }
  const bodyStart = bodyOpenMatch.index + bodyOpenMatch[0].length;
  const bodyEnd = docXml.lastIndexOf('</w:body>');
  if (bodyEnd === -1 || bodyEnd < bodyStart) {
    throw new Error('بنية <w:body> داخل القالب المرجعي غير مكتملة.');
  }

  const originalBodyInner = docXml.slice(bodyStart, bodyEnd);

  // 3. Preserve the FINAL <w:sectPr>...</w:sectPr> verbatim (keeps headerReference, footerReference, pgSz, pgMar, pgBorders, etc.)
  let sectPrXml = '';
  const lastSectStart = originalBodyInner.lastIndexOf('<w:sectPr');
  if (lastSectStart !== -1) {
    const sectEndTag = '</w:sectPr>';
    const sectEndIdx = originalBodyInner.indexOf(sectEndTag, lastSectStart);
    if (sectEndIdx !== -1) {
      sectPrXml = originalBodyInner.slice(lastSectStart, sectEndIdx + sectEndTag.length);
    } else {
      // Self-closing <w:sectPr ... />
      const selfCloseIdx = originalBodyInner.indexOf('/>', lastSectStart);
      if (selfCloseIdx !== -1) {
        sectPrXml = originalBodyInner.slice(lastSectStart, selfCloseIdx + 2);
      }
    }
  }

  if (!sectPrXml) {
    sectPrXml = `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1300" w:right="850" w:bottom="1100" w:left="850" w:header="400" w:footer="400" w:gutter="0"/><w:bidi/></w:sectPr>`;
  } else if (!/<w:bidi[\s/>]/.test(sectPrXml)) {
    // Ensure RTL section direction without deleting any existing reference or margin
    if (sectPrXml.endsWith('/>')) {
      sectPrXml = sectPrXml.slice(0, -2) + '><w:bidi/></w:sectPr>';
    } else {
      sectPrXml = sectPrXml.replace('</w:sectPr>', '<w:bidi/></w:sectPr>');
    }
  }

  // Compute printable width from sectPr
  let pageWidthTwips = 11906;
  let marginLeftTwips = 850;
  let marginRightTwips = 850;
  const pgSzMatch = sectPrXml.match(/<w:pgSz[^>]*w:w="(\d+)"/);
  if (pgSzMatch) pageWidthTwips = Number(pgSzMatch[1]);
  const pgMarMatch = sectPrXml.match(/<w:pgMar[^>]*>/);
  if (pgMarMatch) {
    const ml = pgMarMatch[0].match(/w:left="(\d+)"/);
    const mr = pgMarMatch[0].match(/w:right="(\d+)"/);
    if (ml) marginLeftTwips = Number(ml[1]);
    if (mr) marginRightTwips = Number(mr[1]);
  }
  const printableWidthTwips = Math.max(5000, pageWidthTwips - marginLeftTwips - marginRightTwips);

  // 4. Parse worksheet and generate mandatory OOXML body nodes
  const blocks = parseWorksheet(title, content, options);
  const stats = computeWorksheetStats(blocks);

  const injectedBodyXml = blocks
    .map((block) => {
      if (block.type === 'table') {
        return buildTableXml(block, options, printableWidthTwips);
      }
      return buildParagraphXml(block, options);
    })
    .join('');

  // Ensure document body ends cleanly with at least one paragraph if empty
  const safeBodyContent =
    injectedBodyXml ||
    `<w:p><w:pPr><w:bidi/></w:pPr></w:p>`;

  // 5. Splice surgically back into the original word/document.xml
  const updatedDocXml = docXml.slice(0, bodyStart) + safeBodyContent + sectPrXml + docXml.slice(bodyEnd);
  zip.file('word/document.xml', updatedDocXml);

  // 6. If the template was a .dotx / .dotm, convert its main ContentType in [Content_Types].xml to .docx
  const ctFile = zip.file('[Content_Types].xml');
  if (ctFile) {
    let ctXml = await ctFile.async('string');
    const converted = ctXml
      .replace(
        /application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.template\.main\+xml/g,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
      )
      .replace(
        /application\/vnd\.ms-word\.template\.macroEnabledTemplate\.main\+xml/g,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
      )
      .replace(
        /application\/vnd\.ms-word\.document\.macroEnabled\.main\+xml/g,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
      );
    if (converted !== ctXml) {
      zip.file('[Content_Types].xml', converted);
    }
  }

  // 7. Quick sanity validation of updated XML via DOMParser
  const checkDoc = new DOMParser().parseFromString(updatedDocXml, 'application/xml');
  const errNode = checkDoc.querySelector('parsererror');
  if (errNode) {
    throw new Error(`خطأ داخلي في سلامة XML الناتج: ${stripTags(errNode.textContent).slice(0, 140)}`);
  }

  // 8. Generate final .docx Blob (preserving ALL other zip entries untouched!)
  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return { blob, stats, blocks };
}
