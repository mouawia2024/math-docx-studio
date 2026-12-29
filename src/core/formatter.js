// Arabic Grade 5 Math Formatter & Structured Parser
// Preserves full Arabic diacritics (tashkeel), handles RTL/LTR number isolation,
// non-breaking thousands grouping, yellow-highlighted red bold exercise markers,
// stacked OOXML fractions, and structured RTL tables.

const EASTERN_TO_WESTERN_MAP = {
  '٠': '0', '١': '1', '٢': '2', '٣': '3', '٤': '4',
  '٥': '5', '٦': '6', '٧': '7', '٨': '8', '٩': '9',
  '۰': '0', '۱': '1', '۲': '2', '۳': '3', '۴': '4',
  '۵': '5', '۶': '6', '۷': '7', '۸': '8', '۹': '9',
};

const TASHKEEL_RE = /[\u064B-\u065F\u0670\u06D6-\u06ED]/g;
const NBSP = '\u00A0';

export function normalizeDigits(str) {
  return String(str || '').replace(/[٠-٩۰-۹]/g, (ch) => EASTERN_TO_WESTERN_MAP[ch] ?? ch);
}

// Strip tashkeel ONLY for pattern matching (never mutate the original text!)
function stripTashkeelForMatch(str) {
  return str.replace(TASHKEEL_RE, '');
}

// Format an integer part with NBSP thousands separator: 63000 -> 63\u00A0000
export function formatThousands(numStr, { groupThousandsNBSP = true, protectYears = true, prevContext = '' } = {}) {
  // First normalize any internal spaces/NBSP inside digit groups
  const cleaned = numStr.replace(/[\s\u00A0\u202F]+/g, ' ').trim();
  const hasExistingSpaces = /\d \d/.test(cleaned);

  // Split decimal part if present (comma or dot)
  const decMatch = cleaned.match(/^([\d ]+)([.,])(\d+)$/);
  let intRaw = cleaned;
  let decPart = '';
  if (decMatch) {
    intRaw = decMatch[1];
    decPart = decMatch[2] + decMatch[3];
  }

  const pureDigits = intRaw.replace(/\s+/g, '');

  if (hasExistingSpaces) {
    // Always convert spaces separating thousand groups to NBSP
    return intRaw.replace(/\s+/g, NBSP) + decPart;
  }

  if (!groupThousandsNBSP || pureDigits.length < 4) {
    return pureDigits + decPart;
  }

  if (protectYears && pureDigits.length === 4 && !decPart) {
    const numVal = Number(pureDigits);
    const ctxPlain = stripTashkeelForMatch(prevContext).slice(-24);
    if (
      numVal >= 1900 &&
      numVal <= 2100 &&
      /(سنة|عام|دورة|موسم|تاريخ|بتاريخ|أكتوبر|نوفمبر|ديسمبر|جانفي|فيفري|مارس|أفريل|ماي|جوان|جويلية|أوت|سبتمبر)\s*$/.test(ctxPlain)
    ) {
      return pureDigits;
    }
  }

  // Group digits from right in threes using NBSP
  const grouped = pureDigits.replace(/\B(?=(\d{3})+(?!\d))/g, NBSP);
  return grouped + decPart;
}

// Detect whether a line starts with an exercise / problem / instruction label
// Preserves original tashkeel by matching start index carefully
const LABEL_PATTERNS = [
  // التمرين الأول / التمرين 1 / التّمرين عدد 2 :
  /^((?:ال)?ت[\u064B-\u065F]*م[\u064B-\u065F]*ر[\u064B-\u065F]*ي[\u064B-\u065F]*ن[\u064B-\u065F]*(?:\s+(?:ع[\u064B-\u065F]*د[\u064B-\u065F]*د[\u064B-\u065F]*|الأ[\u064B-\u065F]*و[\u064B-\u065F]*ل[\u064B-\u065F]*|الا[\u064B-\u065F]*و[\u064B-\u065F]*ل[\u064B-\u065F]*|الث[\u064B-\u065F]*ا[\u064B-\u065F]*ن[\u064B-\u065F]*ي[\u064B-\u065F]*|الث[\u064B-\u065F]*ا[\u064B-\u065F]*ل[\u064B-\u065F]*ث[\u064B-\u065F]*|الر[\u064B-\u065F]*ا[\u064B-\u065F]*ب[\u064B-\u065F]*ع[\u064B-\u065F]*|الخ[\u064B-\u065F]*ا[\u064B-\u065F]*م[\u064B-\u065F]*س[\u064B-\u065F]*|\d+|[IVX]+))*[\s]*[:：\-–.]?)/u,
  // الوضعية الإدماجية / الوضعيّة 1 :
  /^((?:ال)?و[\u064B-\u065F]*ض[\u064B-\u065F]*ع[\u064B-\u065F]*ي[\u064B-\u065F]*[ةه][\u064B-\u065F]*(?:\s+(?:ال)?إ[\u064B-\u065F]*د[\u064B-\u065F]*م[\u064B-\u065F]*ا[\u064B-\u065F]*ج[\u064B-\u065F]*ي[\u064B-\u065F]*[ةه][\u064B-\u065F]*|\s+ع[\u064B-\u065F]*د[\u064B-\u065F]*د[\u064B-\u065F]*|\s+(?:الأ[\u064B-\u065F]*و[\u064B-\u065F]*ل[\u064B-\u065F]*ى|الث[\u064B-\u065F]*ا[\u064B-\u065F]*ن[\u064B-\u065F]*ي[\u064B-\u065F]*ة|الث[\u064B-\u065F]*ا[\u064B-\u065F]*ل[\u064B-\u065F]*ث[\u064B-\u065F]*ة)|\s+\d+)*[\s]*[:：\-–.]?)/u,
  // المسألة / السؤال / النشاط / الجزء / السند / التعليمة / التقييم
  /^((?:ال)?(?:م[\u064B-\u065F]*س[\u064B-\u065F]*أ[\u064B-\u065F]*ل[\u064B-\u065F]*[ةه]|س[\u064B-\u065F]*ؤ[\u064B-\u065F]*ا[\u064B-\u065F]*ل|ن[\u064B-\u065F]*ش[\u064B-\u065F]*ا[\u064B-\u065F]*ط|ج[\u064B-\u065F]*ز[\u064B-\u065F]*ء|س[\u064B-\u065F]*ن[\u064B-\u065F]*د|ت[\u064B-\u065F]*ع[\u064B-\u065F]*ل[\u064B-\u065F]*ي[\u064B-\u065F]*م[\u064B-\u065F]*[ةه]|ت[\u064B-\u065F]*ط[\u064B-\u065F]*ب[\u064B-\u065F]*ي[\u064B-\u065F]*ق|ت[\u064B-\u065F]*م[\u064B-\u065F]*ه[\u064B-\u065F]*ي[\u064B-\u065F]*د|خ[\u064B-\u065F]*ل[\u064B-\u065F]*ا[\u064B-\u065F]*ص[\u064B-\u065F]*[ةه]|م[\u064B-\u065F]*ع[\u064B-\u065F]*ا[\u064B-\u065F]*ي[\u064B-\u065F]*ي[\u064B-\u065F]*ر)[\u064B-\u065F]*(?:\s+ع[\u064B-\u065F]*د[\u064B-\u065F]*د[\u064B-\u065F]*|\s+\d+)*[\s]*[:：\-–])/u,
  // Leading exercise number like 1) or 2) or 1- or 1. (with whitespace after)
  /^(\d{1,2}\s*[)\-–.:])(?=\s)/,
];

function matchLeadingLabel(line) {
  const trimmed = line.trimStart();
  const leadingSpaces = line.slice(0, line.length - trimmed.length);
  // Require at least word boundary / colon or number for first two patterns
  for (const re of LABEL_PATTERNS) {
    const m = trimmed.match(re);
    if (m && m[1]) {
      const labelText = m[1];
      const plainLabel = stripTashkeelForMatch(labelText).trim();
      // Skip bare "التمرين" inside a full sentence unless followed by number/ordinal/colon/dash
      const isGeneric = /^(التمرين|تمرين|الوضعية|وضعية)$/.test(plainLabel);
      const rest = trimmed.slice(labelText.length);
      if (isGeneric && rest.trim().length > 0 && !/^[:：\-–]/.test(rest.trim())) {
        continue;
      }
      return {
        leadingSpaces,
        label: labelText,
        rest,
      };
    }
  }
  return null;
}

// Inline tokenization: fractions, numbers, explicit [[badge]] markup, plain text
export function tokenizeInline(text, options = {}, { allowLeadingLabel = false } = {}) {
  const {
    normalizeEasternDigits = true,
    convertFractionsToMath = true,
    highlightExerciseLabels = true,
    groupThousandsNBSP = true,
    protectYears = true,
  } = options;

  let input = String(text ?? '');
  if (normalizeEasternDigits) {
    input = normalizeDigits(input);
  }

  const tokens = [];

  if (allowLeadingLabel && highlightExerciseLabels) {
    const lead = matchLeadingLabel(input);
    if (lead) {
      if (lead.leadingSpaces) {
        tokens.push({ type: 'text', value: lead.leadingSpaces });
      }
      // Inside a leading label, ensure any digits also have NBSP if large
      const labelValue = lead.label.replace(/\s+/g, ' ').trim();
      tokens.push({ type: 'badge', value: labelValue });
      input = lead.rest;
    }
  }

  // Combined inline regex:
  // 1) Explicit highlight markup: [[...]]
  // 2) Full dates like 29/12/2026 (keep as red LTR date, do NOT turn into stacked fraction!)
  // 3) Math fraction: a / b (digits only, optional spaces around /, not part of a triple slash date)
  // 4) Numbers (with optional spaced thousands like "2 800" or "63 000" or decimals "12,5" / "12.5")
  const INLINE_RE =
    /(\[\[([^\]]+)\]\])|(\b\d{1,2}\/\d{1,2}\/\d{2,4}\b)|((?<![\d\/.,])(\d{1,5})\s*\/\s*(\d{1,5})(?![\d\/.,]))|((?<!\d)(?:\d{1,3}(?:[\s\u00A0\u202F]\d{3})+|\d+)(?:[.,]\d+)?(?!\d))/g;

  let lastIndex = 0;
  let match;
  while ((match = INLINE_RE.exec(input)) !== null) {
    if (match.index > lastIndex) {
      tokens.push({ type: 'text', value: input.slice(lastIndex, match.index) });
    }

    if (match[1]) {
      // Explicit [[label]]
      tokens.push({ type: highlightExerciseLabels ? 'badge' : 'text', value: match[2] });
    } else if (match[3]) {
      // Full date dd/mm/yyyy
      tokens.push({ type: 'number', value: match[3], raw: match[3], isDate: true });
    } else if (match[4]) {
      // Potential math fraction a/b
      const numRaw = match[5];
      const denRaw = match[6];
      const prevCtx = stripTashkeelForMatch(input.slice(Math.max(0, match.index - 20), match.index));
      const looksLikeDate = /(يوم|تاريخ|بتاريخ|ليوم|إلى|من|أجل|الموافق)\s*$/.test(prevCtx) && Number(denRaw) <= 12 && denRaw.length === 2;
      if (convertFractionsToMath && !looksLikeDate && Number(denRaw) !== 0) {
        tokens.push({
          type: 'fraction',
          num: formatThousands(numRaw, { groupThousandsNBSP, protectYears: false }),
          den: formatThousands(denRaw, { groupThousandsNBSP, protectYears: false }),
        });
      } else if (looksLikeDate) {
        tokens.push({ type: 'number', value: `${numRaw}/${denRaw}`, raw: match[4], isDate: true });
      } else {
        tokens.push({ type: 'number', value: `${numRaw}/${denRaw}`, raw: match[4] });
      }
    } else if (match[7]) {
      const rawNum = match[7];
      const prevCtx = input.slice(Math.max(0, match.index - 24), match.index);
      const formatted = formatThousands(rawNum, {
        groupThousandsNBSP,
        protectYears,
        prevContext: prevCtx,
      });
      tokens.push({ type: 'number', value: formatted, raw: rawNum });
    }

    lastIndex = INLINE_RE.lastIndex;
  }

  if (lastIndex < input.length) {
    tokens.push({ type: 'text', value: input.slice(lastIndex) });
  }

  return tokens;
}

function isPipeTableLine(line) {
  const t = line.trim();
  return t.includes('|') && t.replace(/[^|]/g, '').length >= 2;
}

function isMarkdownSeparatorLine(line) {
  const t = line.trim();
  return /^\|?[\s:\-–—]+(\|[\s:\-–—]+)+\|?$/.test(t);
}

function splitPipeRow(line) {
  let t = line.trim();
  if (t.startsWith('|')) t = t.slice(1);
  if (t.endsWith('|')) t = t.slice(0, -1);
  return t.split('|').map((c) => c.trim());
}

function isTabTableLine(line) {
  return line.includes('\t') && line.split('\t').length >= 2;
}

// Parse raw worksheet content into blocks: title, paragraph, table, spacer
export function parseWorksheet(title, rawContent, options = {}) {
  const blocks = [];
  const cleanTitle = (title || '').trim();
  if (cleanTitle) {
    blocks.push({
      type: 'title',
      text: cleanTitle,
      tokens: tokenizeInline(cleanTitle, options, { allowLeadingLabel: false }),
    });
  }

  const normalized = String(rawContent || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const lines = normalized.split('\n');

  let i = 0;
  while (i < lines.length) {
    const line = lines[i];

    // Blank line -> spacer (collapse consecutive blank lines to max 1)
    if (line.trim() === '') {
      if (blocks.length > 0 && blocks[blocks.length - 1].type !== 'spacer') {
        blocks.push({ type: 'spacer' });
      }
      i++;
      continue;
    }

    // Markdown pipe table detection
    if (isPipeTableLine(line)) {
      const tableLines = [];
      while (i < lines.length && isPipeTableLine(lines[i])) {
        if (!isMarkdownSeparatorLine(lines[i])) {
          tableLines.push(lines[i]);
        }
        i++;
      }
      if (tableLines.length > 0) {
        const rows = tableLines.map(splitPipeRow);
        const colCount = Math.max(...rows.map((r) => r.length));
        const normalizedRows = rows.map((r) => {
          const padded = [...r];
          while (padded.length < colCount) padded.push('');
          return padded.map((cell) => ({
            text: cell,
            tokens: tokenizeInline(cell, options, { allowLeadingLabel: false }),
          }));
        });
        blocks.push({ type: 'table', colCount, rows: normalizedRows });
      }
      continue;
    }

    // Tab-separated table detection (2+ consecutive tab lines)
    if (isTabTableLine(line) && i + 1 < lines.length && isTabTableLine(lines[i + 1])) {
      const tabRows = [];
      while (i < lines.length && isTabTableLine(lines[i])) {
        tabRows.push(lines[i].split('\t').map((c) => c.trim()));
        i++;
      }
      const colCount = Math.max(...tabRows.map((r) => r.length));
      const normalizedRows = tabRows.map((r) => {
        const padded = [...r];
        while (padded.length < colCount) padded.push('');
        return padded.map((cell) => ({
          text: cell,
          tokens: tokenizeInline(cell, options, { allowLeadingLabel: false }),
        }));
      });
      blocks.push({ type: 'table', colCount, rows: normalizedRows });
      continue;
    }

    // Regular paragraph (check if centered via [[وسط]] prefix)
    let paraText = line;
    let align = 'right';
    if (/^\s*\[وسط\]\s*/.test(paraText)) {
      paraText = paraText.replace(/^\s*\[وسط\]\s*/, '');
      align = 'center';
    }

    blocks.push({
      type: 'paragraph',
      align,
      text: paraText,
      tokens: tokenizeInline(paraText, options, { allowLeadingLabel: true }),
    });
    i++;
  }

  return blocks;
}

export function computeWorksheetStats(blocks) {
  let paragraphs = 0;
  let tables = 0;
  let numbers = 0;
  let fractions = 0;
  let badges = 0;

  const countTokens = (tokens) => {
    for (const tk of tokens) {
      if (tk.type === 'number') numbers++;
      else if (tk.type === 'fraction') fractions++;
      else if (tk.type === 'badge') badges++;
    }
  };

  for (const b of blocks) {
    if (b.type === 'paragraph' || b.type === 'title') {
      paragraphs++;
      countTokens(b.tokens);
    } else if (b.type === 'table') {
      tables++;
      for (const row of b.rows) {
        for (const cell of row) {
          countTokens(cell.tokens);
        }
      }
    }
  }

  return { paragraphs, tables, numbers, fractions, badges };
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function renderTokensToHtml(tokens, options = {}) {
  const { colorNumbersRed = true, isolateNumbersLTR = true } = options;
  return tokens
    .map((tk) => {
      if (tk.type === 'badge') {
        return `<span class="doc-badge">${escapeHtml(tk.value)}</span>`;
      }
      if (tk.type === 'fraction') {
        const cls = colorNumbersRed ? 'doc-fraction doc-num-red' : 'doc-fraction';
        return `<span class="${cls}" dir="ltr" aria-label="${escapeHtml(tk.num)} على ${escapeHtml(tk.den)}"><span class="frac-num">${escapeHtml(tk.num)}</span><span class="frac-den">${escapeHtml(tk.den)}</span></span>`;
      }
      if (tk.type === 'number') {
        const cls = colorNumbersRed ? 'doc-num doc-num-red' : 'doc-num';
        const dirAttr = isolateNumbersLTR ? ' dir="ltr"' : '';
        return `<span class="${cls}"${dirAttr}>${escapeHtml(tk.value)}</span>`;
      }
      return escapeHtml(tk.value);
    })
    .join('');
}

export function renderBlocksToPreviewHtml(blocks, options = {}) {
  if (!blocks || blocks.length === 0) {
    return `<p class="preview-empty">أضف نصًا أو ارفع صورة / ملف Word لمعاينة الورقة هنا.</p>`;
  }

  return blocks
    .map((b) => {
      if (b.type === 'spacer') {
        return `<div class="doc-spacer"></div>`;
      }
      if (b.type === 'title') {
        return `<h2 class="doc-title" dir="rtl">${renderTokensToHtml(b.tokens, options)}</h2>`;
      }
      if (b.type === 'table') {
        const rowsHtml = b.rows
          .map((row, rIdx) => {
            const tag = rIdx === 0 ? 'th' : 'td';
            const cellsHtml = row
              .map((cell) => `<${tag}>${renderTokensToHtml(cell.tokens, options)}</${tag}>`)
              .join('');
            return `<tr>${cellsHtml}</tr>`;
          })
          .join('');
        return `<div class="doc-table-wrap"><table class="doc-table" dir="rtl">${rowsHtml}</table></div>`;
      }
      const alignCls = b.align === 'center' ? ' doc-center' : '';
      return `<p class="doc-para${alignCls}" dir="rtl">${renderTokensToHtml(b.tokens, options)}</p>`;
    })
    .join('');
}

export function makeSafeArabicFilename(title, fallback = 'ورقة_رياضيات_الخامسة_ج_د') {
  const base = (title || fallback)
    .replace(TASHKEEL_RE, '')
    .trim()
    .replace(/[\\/:*?"<>|]+/g, ' ')
    .replace(/\s+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 60);
  const dateStr = new Date().toISOString().slice(0, 10);
  return `${base || fallback}_${dateStr}.docx`;
}
