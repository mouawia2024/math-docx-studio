import './styles/main.css';
import {
  savePinnedTemplate,
  loadPinnedTemplate,
  clearPinnedTemplate,
  loadSettings,
  saveSettings,
  loadHistory,
  addHistoryEntry,
  deleteHistoryEntry,
  clearHistory,
} from './core/storage.js';
import {
  parseWorksheet,
  computeWorksheetStats,
  renderBlocksToPreviewHtml,
  makeSafeArabicFilename,
} from './core/formatter.js';
import {
  inspectTemplate,
  extractFromDocx,
  generateDocxFromTemplate,
} from './core/docxEngine.js';
import { extractTextFromImage } from './core/ocrEngine.js';
import { SAMPLE_WORKSHEET } from './core/sampleData.js';

// Crisp inline SVG icons (zero external dependency, instant offline rendering)
const ICONS = {
  doc: `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>`,
  template: `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="16" x2="21" y2="16"/></svg>`,
  history: `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 15 14"/></svg>`,
  settings: `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9c.26.604.852.997 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>`,
  uploadImg: `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>`,
  camera: `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/></svg>`,
  download: `<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>`,
  trash: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/></svg>`,
  spark: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg>`,
  check: `<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>`,
};

// Reactive Application State
const state = {
  activeTab: 'workspace', // 'workspace' | 'template' | 'history' | 'settings'
  mobilePane: 'edit', // 'edit' | 'preview'
  step: 1, // 1 = Input, 2 = Preview/Edit, 3 = Exported
  title: SAMPLE_WORKSHEET.title,
  content: SAMPLE_WORKSHEET.content,
  sourceType: 'sample', // 'image' | 'docx' | 'text' | 'sample' | 'history'
  sourceName: 'نموذج جاهز — الخامسة ج - د',
  sourceImageUrl: null,
  showFullSourceImage: false,
  processing: false,
  progressStatus: '',
  progressPct: 0,
  exporting: false,
  lastExportFilename: '',
  settings: loadSettings(),
  history: loadHistory(),
  template: {
    isCustom: false,
    name: 'modele_2025.docx',
    buffer: null,
    summary: null,
    size: 0,
  },
  toastTimer: null,
};

function escapeAttr(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function escapeText(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function formatBytes(bytes) {
  if (!bytes) return '0 KB';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatArabicDate(iso) {
  try {
    return new Intl.DateTimeFormat('ar-TN', {
      day: '2-digit',
      month: 'short',
      hour: '2-digit',
      minute: '2-digit',
    }).format(new Date(iso));
  } catch {
    return String(iso || '').slice(0, 16);
  }
}

function showToast(msg, type = 'info') {
  let el = document.getElementById('app-toast');
  if (!el) {
    el = document.createElement('div');
    el.id = 'app-toast';
    el.className = 'toast';
    document.body.appendChild(el);
  }
  el.textContent = msg;
  el.className = `toast show ${type === 'error' ? 'error' : type === 'success' ? 'success' : ''}`;
  clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => {
    el.classList.remove('show');
  }, 3200);
}

async function initTemplate() {
  // 1) Try loading pinned user template from IndexedDB
  const pinned = await loadPinnedTemplate();
  if (pinned && pinned.buffer) {
    try {
      const summary = pinned.summary || (await inspectTemplate(pinned.buffer, pinned.name));
      state.template = {
        isCustom: true,
        name: pinned.name,
        size: pinned.size || pinned.buffer.byteLength,
        buffer: pinned.buffer,
        summary,
      };
      render();
      return;
    } catch {
      // Fallback to default if corrupted
    }
  }

  // 2) Load built-in reference template (modele_2025.docx)
  try {
    const resp = await fetch('./templates/modele_2025.docx');
    if (resp.ok) {
      const buf = await resp.arrayBuffer();
      const summary = await inspectTemplate(buf, 'modele_2025.docx');
      state.template = {
        isCustom: false,
        name: 'modele_2025.docx',
        size: buf.byteLength,
        buffer: buf,
        summary,
      };
      render();
    }
  } catch {
    showToast('تعذّر تحميل القالب الافتراضي. يمكنك رفع قالب .dotx يدويًا.', 'error');
  }
}

function computePreviewData() {
  const blocks = parseWorksheet(state.title, state.content, state.settings);
  const stats = computeWorksheetStats(blocks);
  const previewHtml = renderBlocksToPreviewHtml(blocks, state.settings);
  const filename = makeSafeArabicFilename(state.title);
  return { blocks, stats, previewHtml, filename };
}

// Fast live-preview updater without destroying textarea cursor focus!
function updateLivePreviewOnly() {
  const { stats, previewHtml, filename } = computePreviewData();
  const bodyEl = document.getElementById('a4-body-live');
  if (bodyEl) bodyEl.innerHTML = previewHtml;

  const statsEl = document.getElementById('stats-strip-live');
  if (statsEl) statsEl.innerHTML = renderStatsPills(stats);

  const fnameEl = document.getElementById('export-filename-live');
  if (fnameEl) fnameEl.textContent = filename;
}

function renderStatsPills(stats) {
  return `
    <span class="stat-pill red">${stats.numbers} أرقام حمراء LTR</span>
    <span class="stat-pill red">${stats.fractions} كسور مكدّسة</span>
    <span class="stat-pill yellow">${stats.badges} ترقيم مميّز</span>
    <span class="stat-pill teal">${stats.tables} جداول RTL</span>
  `;
}

function renderTemplateHeaderInPreview() {
  if (!state.template.isCustom) {
    return `
      <div class="tpl-header-preview" dir="rtl">
        <div class="tpl-cell right">
          <img src="./assets/bird.png" alt="العصفور" />
          <span class="tpl-badge-blue">رياضيات</span>
        </div>
        <div class="tpl-cell center">
          <span class="tpl-grade-title">السّنة الخامسة أساسي</span>
          <span class="tpl-badge-amber">الخامسة ج - د</span>
        </div>
        <div class="tpl-cell left">
          <img src="./assets/butterfly.png" alt="الفراشة" />
          <span class="tpl-teacher">معاوية المجيد</span>
        </div>
      </div>
    `;
  }
  const s = state.template.summary;
  const partsInfo = s
    ? `ترويسة (${s.headerCount}) • تذييل (${s.footerCount}) • صور/رسوم (${s.mediaCount})`
    : 'قالب مثبّت محفوظ بالكامل';
  return `
    <div class="custom-tpl-banner" dir="rtl">
      📌 يُحقن المحتوى داخل القالب المثبّت: <strong>${escapeText(state.template.name)}</strong>
      <div style="font-size:0.7rem;font-weight:600;margin-top:2px;opacity:0.88;">${partsInfo} — محفوظة دون تعديل</div>
    </div>
  `;
}

function renderTemplateFooterInPreview() {
  if (!state.template.isCustom) {
    return `
      <div class="tpl-footer-preview" dir="rtl">
        <span>الأستاذ معاوية المجيد — الخامسة ج - د</span>
        <img src="./assets/butterfly.png" alt="" />
        <span class="ftr-left">الصفحة <span class="ftr-page-num">1</span> من <span class="ftr-page-num">1</span></span>
      </div>
    `;
  }
  return `
    <div class="tpl-footer-preview" dir="rtl">
      <span>تذييل القالب الأصلي محفوظ</span>
      <span></span>
      <span class="ftr-left">XML أصلي 100%</span>
    </div>
  `;
}

function renderWorkspaceTab() {
  const { stats, previewHtml, filename } = computePreviewData();
  const hasContent = Boolean((state.title || '').trim() || (state.content || '').trim());

  const step1Cls = state.step === 1 ? 'active' : 'done';
  const step2Cls = state.step === 2 ? 'active' : state.step > 2 ? 'done' : '';
  const step3Cls = state.step === 3 ? 'active done' : '';

  return `
    <nav class="stepper" aria-label="خطوات إنشاء الورقة">
      <button class="step-btn ${step1Cls}" data-step="1">
        <span class="step-num">${state.step > 1 ? '✓' : '1'}</span>
        <span>رفع / إدخال</span>
      </button>
      <span class="step-sep">‹</span>
      <button class="step-btn ${step2Cls}" data-step="2">
        <span class="step-num">${state.step > 2 ? '✓' : '2'}</span>
        <span>معاينة سريعة</span>
      </button>
      <span class="step-sep">‹</span>
      <button class="step-btn ${step3Cls}" id="btn-step-export">
        <span class="step-num">3</span>
        <span>تحميل Word</span>
      </button>
    </nav>

    <!-- Step 1: Compact Upload / OCR Card -->
    <section class="card" id="upload-card">
      <div class="upload-zone" id="drop-zone">
        <div class="upload-mascots">
          <img src="./assets/bird.png" alt="شارة العصفور" />
          <img src="./assets/butterfly.png" alt="شارة الفراشة" />
        </div>
        <h1 class="upload-heading">ارفع صورة تمرين أو ملف Word</h1>
        <p class="upload-desc">
          استخراج النص العربي والأرقام والجداول مع الحفاظ على التشكيل، ثم حقنه مباشرة في قالب
          <strong>${escapeText(state.template.name)}</strong> دون مساس بالترويسة والتذييل والزينة.
        </p>

        <div class="action-grid">
          <label class="btn btn-primary file-btn" for="input-image" id="btn-pick-image">
            ${ICONS.uploadImg}
            <span>رفع صورة تمرين</span>
            <input type="file" id="input-image" class="file-overlay-input" accept="image/*" />
          </label>
          <label class="btn btn-accent file-btn" for="input-camera" id="btn-capture-camera">
            ${ICONS.camera}
            <span>تصوير بالكاميرا</span>
            <input type="file" id="input-camera" class="file-overlay-input" accept="image/*" capture="environment" />
          </label>
          <label class="btn btn-soft span-2 file-btn" for="input-docx" id="btn-pick-docx">
            ${ICONS.doc}
            <span>رفع ملف Word (.docx)</span>
            <input type="file" id="input-docx" class="file-overlay-input" />
          </label>
        </div>

        <div class="quick-links">
          <button class="text-link-btn" id="btn-load-sample">
            ${ICONS.spark}
            <span>تجربة نموذج جاهز</span>
          </button>
          <button class="text-link-btn" id="btn-paste-clipboard">
            <span>لصق نص من الحافظة</span>
          </button>
          <button class="text-link-btn" id="btn-clear-worksheet">
            <span>ورقة فارغة جديدة</span>
          </button>
        </div>

        ${
          state.processing
            ? `
          <div class="progress-card" role="status" aria-live="polite">
            <div class="progress-head">
              <span>${escapeText(state.progressStatus || 'جارٍ المعالجة...')}</span>
              <span dir="ltr">${Math.round((state.progressPct || 0) * 100)}%</span>
            </div>
            <div class="progress-track">
              <div class="progress-fill" style="width:${Math.max(5, Math.round((state.progressPct || 0) * 100))}%"></div>
            </div>
          </div>
        `
            : ''
        }
      </div>
    </section>

    <!-- Mobile Pane Switcher -->
    <div class="view-switcher" role="tablist">
      <button class="view-tab ${state.mobilePane === 'edit' ? 'active' : ''}" data-pane="edit">
        تحرير النص وتصحيح الأرقام
      </button>
      <button class="view-tab ${state.mobilePane === 'preview' ? 'active' : ''}" data-pane="preview">
        معاينة الورقة (A4)
      </button>
    </div>

    <!-- Step 2: Editor + Live A4 Preview -->
    <div class="workspace-grid">
      <!-- Editor Column -->
      <section class="card ${state.mobilePane === 'preview' ? 'mobile-hidden' : ''}" id="editor-pane">
        <div class="card-header">
          <div>
            <h2 class="card-title">المراجعة والتصحيح السريع</h2>
            <p class="card-subtitle">المصدر: ${escapeText(state.sourceName)}</p>
          </div>
          ${
            state.sourceImageUrl
              ? `<button class="btn btn-soft btn-sm" id="btn-toggle-source-img">${state.showFullSourceImage ? 'إخفاء الصورة' : 'عرض الصورة'}</button>`
              : ''
          }
        </div>

        ${
          state.sourceImageUrl && state.showFullSourceImage
            ? `<div class="source-full-view"><img src="${state.sourceImageUrl}" alt="صورة التمرين الأصلية" /></div>`
            : state.sourceImageUrl
            ? `
          <div class="source-image-bar">
            <div class="source-thumb-info">
              <img src="${state.sourceImageUrl}" alt="" />
              <div class="source-meta">
                <strong>صورة التمرين مرفقة</strong>
                يمكنك عرضها لمطابقة الأرقام والتشكيل
              </div>
            </div>
            <button class="btn btn-soft btn-sm" id="btn-open-source-img">تكبير</button>
          </div>
        `
            : ''
        }

        <label class="field-label" for="input-title">عنوان الورقة الرئيسي (IRANSharp — 15 pt)</label>
        <input
          type="text"
          id="input-title"
          class="input-text"
          dir="rtl"
          placeholder="مثال: تَقييمٌ في الرّياضيّات — الكُسورُ"
          value="${escapeAttr(state.title)}"
          style="margin-bottom: 10px;"
        />

        <div class="snippet-bar" aria-label="إدراج سريع">
          <button class="snippet-chip" data-snippet="التّمرين 1: ">+ تمرين</button>
          <button class="snippet-chip" data-snippet="الوضعيّة الإدماجيّة:\n">+ وضعية</button>
          <button class="snippet-chip" data-snippet="التّعليمة 1: ">+ تعليمة</button>
          <button class="snippet-chip" data-snippet=" 3/4 ">+ كسر 3/4</button>
          <button class="snippet-chip" data-snippet="\n| البيان | القيمة | المجموع |\n| العنصر 1 | 2 800 | 3/5 |\n| العنصر 2 | 63 000 | 4/5 |\n">+ جدول</button>
          <button class="snippet-chip" data-snippet="[[ملاحظة مهمّة:]] ">+ تظليل أصفر</button>
        </div>

        <label class="field-label" for="input-content">محتوى التمارين والوضعيات والجداول (مع الإبقاء التام على التشكيل)</label>
        <textarea
          id="input-content"
          class="input-textarea"
          dir="rtl"
          placeholder="ألصق نص التمارين هنا أو ارفع صورة/ملف Word..."
        >${escapeText(state.content)}</textarea>

        <div class="stats-strip" id="stats-strip-live">
          ${renderStatsPills(stats)}
        </div>

        <div class="hint-box">
          <strong>رموز ذكية تلقائية:</strong>
          اكتب الكسر بصيغة <code>2/5</code> ليُحوّل إلى كسر مكدّس <code>m:oMath</code>،
          والجدول باستخدام <code>|</code> بين الأعمدة، وأي تسمية تمرين أو <code>[[...]]</code> تُلوَّن
          عريض + أحمر + تظليل أصفر.
        </div>
      </section>

      <!-- Live A4 Preview Column -->
      <section class="preview-shell ${state.mobilePane === 'edit' ? 'mobile-hidden' : ''}" id="preview-pane">
        <div class="preview-toolbar">
          <span>معاينة حيّة لهوية الورقة (A4 RTL)</span>
          <span>IRANSharp 14pt / 15pt</span>
        </div>

        <div class="a4-paper">
          <div class="a4-frame">
            ${renderTemplateHeaderInPreview()}
            <div class="a4-body" id="a4-body-live" dir="rtl">
              ${previewHtml}
            </div>
            ${renderTemplateFooterInPreview()}
          </div>
        </div>
      </section>
    </div>

    <!-- Step 3: Sticky Clear Export Action -->
    <section class="export-card">
      <h3>تصدير ملف Word جاهز للطباعة (.docx)</h3>
      <p>يُحقن المحتوى المنسّق داخل جسم القالب فقط مع الحفاظ التام على الترويسة والتذييل والرسوم والشارات الأصلية.</p>
      <div class="export-filename-box">
        <span>اسم الملف:</span>
        <strong id="export-filename-live">${escapeText(filename)}</strong>
      </div>
      <button class="btn btn-export-white" id="btn-export-docx" ${!hasContent || state.exporting ? 'disabled' : ''}>
        ${ICONS.download}
        <span>${state.exporting ? 'جارٍ توليد وحقن ملف Word...' : 'تحميل ملف .docx جاهز للطباعة'}</span>
      </button>
      <div class="export-secondary-row">
        <button class="btn btn-export-ghost" id="btn-switch-preview">
          ${state.mobilePane === 'preview' ? 'تعديل النص' : 'معاينة A4'}
        </button>
        <button class="btn btn-export-ghost" id="btn-go-template">
          فحص / تغيير القالب
        </button>
      </div>
    </section>
  `;
}

function renderTemplateTab() {
  const s = state.template.summary;
  return `
    <section class="card">
      <div class="card-header">
        <div>
          <h1 class="card-title">القالب المرجعي الثابت</h1>
          <p class="card-subtitle">ارفع ملف <code>modele 2025.dotx</code> أو ملف <code>.docx</code> المرجعي مرة واحدة ليُثبَّت على هاتفك (IndexedDB).</p>
        </div>
      </div>

      <div class="hint-box">
        <strong>حماية XML الأصلية:</strong>
        عند توليد أي ورقة، يفتح التطبيق ملف القالب الأصلي عبر <code>JSZip</code> ويستبدل فقط
        ما داخل <code>&lt;w:body&gt;</code> قبل <code>&lt;w:sectPr&gt;</code>. تبقى الترويسة والتذييل والصور
        (العصفور، الفراشة، «رياضيات»، «الخامسة ج - د»، «معاوية المجيد») محفوظة 100%.
      </div>

      <div class="tpl-summary-grid">
        <div class="tpl-metric">
          <div class="tpl-metric-label">القالب النشط</div>
          <div class="tpl-metric-val" style="font-size:0.9rem;word-break:break-all;">${escapeText(state.template.name)}</div>
        </div>
        <div class="tpl-metric">
          <div class="tpl-metric-label">الترويسات / التذييلات</div>
          <div class="tpl-metric-val">${s ? `${s.headerCount} / ${s.footerCount}` : '—'}</div>
        </div>
        <div class="tpl-metric">
          <div class="tpl-metric-label">الصور والزينة (media)</div>
          <div class="tpl-metric-val">${s ? s.mediaCount : '—'}</div>
        </div>
        <div class="tpl-metric">
          <div class="tpl-metric-label">الحجم / الأجزاء XML</div>
          <div class="tpl-metric-val" style="font-size:0.88rem;"><span dir="ltr" style="display:inline-block;unicode-bidi:isolate;">${formatBytes(state.template.size)}</span> • ${s ? `${s.totalParts} جزء` : '—'}</div>
        </div>
      </div>

      ${
        s && s.detectedBadges && s.detectedBadges.length > 0
          ? `
        <div style="margin-bottom:12px;">
          <span class="field-label">الشارات المكتشفة والمحفوظة داخل القالب:</span>
          <div class="badge-list">
            ${s.detectedBadges.map((b) => `<span class="verified-badge">${ICONS.check} ${escapeText(b)}</span>`).join('')}
          </div>
        </div>
      `
          : ''
      }

      ${
        s && s.mediaNames && s.mediaNames.length > 0
          ? `
        <div style="margin-bottom:12px;">
          <span class="field-label">ملفات الوسائط المحفوظة داخل <code>word/media/</code>:</span>
          <div class="badge-list">
            ${s.mediaNames.slice(0, 12).map((m) => `<span class="stat-pill teal">${escapeText(m)}</span>`).join('')}
          </div>
        </div>
      `
          : ''
      }

      <div class="action-grid" style="max-width:none;">
        <label class="btn btn-primary span-2 file-btn" for="input-template-file" id="btn-upload-template">
          ${ICONS.template}
          <span>رفع وتثبيت قالب مرجعي (.dotx / .docx)</span>
          <input type="file" id="input-template-file" class="file-overlay-input" />
        </label>
        <a class="btn btn-soft" href="./templates/modele_2025.docx" download="modele_2025.docx">
          ${ICONS.download}
          <span>تحميل القالب المدمج</span>
        </a>
        ${
          state.template.isCustom
            ? `<button class="btn btn-danger-soft" id="btn-reset-template">العودة للقالب المدمج</button>`
            : `<button class="btn btn-soft" disabled>القالب المدمج نشط</button>`
        }
      </div>
    </section>

    <section class="card">
      <h2 class="card-title" style="margin-bottom:10px;">معاينة رأس وتذييل القالب المدمج</h2>
      ${renderTemplateHeaderInPreview()}
      ${renderTemplateFooterInPreview()}
      <p class="hint-box warn">
        ملاحظة حول <code>.dotx</code>: عند تصدير النتيجة من قالب <code>.dotx</code>، يقوم المحرّك تلقائيًا بتحويل
        <code>ContentType</code> في <code>[Content_Types].xml</code> إلى مستند <code>.docx</code> عادي ليفتحه Word دون أي تحذير.
      </p>
    </section>
  `;
}

function renderHistoryTab() {
  return `
    <section class="card">
      <div class="card-header">
        <div>
          <h1 class="card-title">سجل الأوراق المولّدة</h1>
          <p class="card-subtitle">محفوظ محليًا على جهازك (LocalStorage) — يمكنك إعادة فتح أي ورقة وتعديلها فورًا.</p>
        </div>
        ${
          state.history.length > 0
            ? `<button class="btn btn-danger-soft btn-sm" id="btn-clear-history">مسح السجل</button>`
            : ''
        }
      </div>

      ${
        state.history.length === 0
          ? `
        <div class="empty-state">
          <img src="./assets/bird.png" alt="" />
          <p><strong>لا توجد أوراق محفوظة بعد</strong></p>
          <p style="font-size:0.82rem;margin-top:4px;">عند تحميل أول ملف <code>.docx</code> سيظهر هنا تلقائيًا لإعادة فتحه بضغطة واحدة.</p>
        </div>
      `
          : `
        <div class="history-list">
          ${state.history
            .map(
              (item) => `
            <article class="history-item">
              <div class="history-item-head">
                <div>
                  <div class="history-item-title">${escapeText(item.title)}</div>
                  <div class="history-item-meta">${formatArabicDate(item.createdAt)} • القالب: ${escapeText(item.templateName || 'modele_2025.docx')}</div>
                </div>
                <button class="btn btn-danger-soft btn-sm" data-del-history="${item.id}" aria-label="حذف">${ICONS.trash}</button>
              </div>
              <div class="history-item-snippet">${escapeText(item.content)}</div>
              ${
                item.stats
                  ? `<div class="stats-strip" style="margin-top:0;">${renderStatsPills(item.stats)}</div>`
                  : ''
              }
              <div class="history-item-actions">
                <button class="btn btn-primary btn-sm" data-open-history="${item.id}">فتح وتعديل</button>
                <button class="btn btn-accent btn-sm" data-redownload-history="${item.id}">تحميل .docx</button>
              </div>
            </article>
          `
            )
            .join('')}
        </div>
      `
      }
    </section>
  `;
}

function renderSettingsTab() {
  const s = state.settings;
  const toggleRow = (key, title, desc) => `
    <div class="setting-row">
      <div class="setting-info">
        <strong>${title}</strong>
        <span>${desc}</span>
      </div>
      <label class="switch">
        <input type="checkbox" data-setting-toggle="${key}" ${s[key] ? 'checked' : ''} />
        <span class="slider"></span>
      </label>
    </div>
  `;

  return `
    <section class="card">
      <h1 class="card-title" style="margin-bottom:4px;">قواعد التنسيق الإجبارية في ملف .docx</h1>
      <p class="card-subtitle" style="margin-bottom:12px;">جميع هذه القواعد مضبوطة مسبقًا لتطابق هوية أوراق الخامسة ج - د.</p>

      <div class="rules-grid" style="margin-bottom:12px;">
        <div class="rule-row"><span>الاتجاه RTL للفقرات والجداول</span><code>w:bidi / w:bidiVisual</code></div>
        <div class="rule-row"><span>الخط والحجم (نصوص وجداول / عنوان)</span><code>IRANSharp 14pt / 15pt + szCs</code></div>
        <div class="rule-row"><span>الكسور الأفقية المكدّسة</span><code>m:oMath / m:f bar</code></div>
        <div class="rule-row"><span>ترقيم التمارين والوضعيات</span><code>Bold + #FF0000 + #FFFF00</code></div>
        <div class="rule-row"><span>منع انقسام صفوف الجداول</span><code>w:cantSplit + tblHeader</code></div>
      </div>

      ${toggleRow('colorNumbersRed', 'تلوين الأعداد بالأحمر (#FF0000)', 'تلوين كل الأعداد والكسور باللون الأحمر تلقائيًا.')}
      ${toggleRow('isolateNumbersLTR', 'عزل الأرقام كـ LTR', 'منع انعكاس ترتيب الأرقام داخل النص العربي باستخدام w:rtl="0".')}
      ${toggleRow('groupThousandsNBSP', 'تجميع آلاف الأرقام بمسافة غير منقطعة', 'تحويل 2800 إلى 2 800 و 63000 إلى 63 000 عبر NBSP.')}
      ${toggleRow('protectYears', 'حماية السنوات من التقسيم', 'إبقاء سنوات مثل 2025 و 2026 متصلة بعد كلمة سنة/عام/تاريخ.')}
      ${toggleRow('highlightExerciseLabels', 'تمييز ترقيم التمارين والوضعيات', 'عريض + أحمر + تظليل أصفر لعناوين التمارين والتّعليمات.')}
      ${toggleRow('convertFractionsToMath', 'تحويل الكسور إلى معادلات OOXML', 'تحويل صيغ مثل 2/5 و 3/4 إلى كسور مكدّسة أفقية.')}
      ${toggleRow('normalizeEasternDigits', 'توحيد الأرقام إلى النظام التونسي (0-9)', 'تحويل الأرقام المشرقية ٠١٢٣ تلقائيًا إن وُجدت.')}
    </section>

    <section class="card">
      <h2 class="card-title" style="margin-bottom:8px;">إعدادات استخراج النص من الصور (OCR)</h2>
      <div class="setting-row">
        <div class="setting-info">
          <strong>لغة التعرّف المدمج (Tesseract.js)</strong>
          <span>يعمل مباشرة على المتصفح دون خادم خارجي.</span>
        </div>
        <select id="select-ocr-lang" class="select-box">
          <option value="ara+fra" ${s.ocrLanguage === 'ara+fra' ? 'selected' : ''}>عربي + فرنسي</option>
          <option value="ara" ${s.ocrLanguage === 'ara' ? 'selected' : ''}>عربي فقط</option>
        </select>
      </div>
      ${toggleRow('ocrPreprocess', 'تحسين وضوح الصور قبل القراءة', 'زيادة التباين وتكبير صور الهاتف الصغيرة تلقائيًا.')}

      <div style="margin-top:12px;">
        <label class="field-label" for="input-gemini-key">مفتاح Gemini Vision API (اختياري لدقة فائقة مع الخط اليدوي والجداول المعقّدة)</label>
        <input
          type="password"
          id="input-gemini-key"
          class="input-text input-ltr"
          placeholder="AIza... (اختياري — يُحفظ محليًا على هاتفك فقط)"
          value="${escapeAttr(s.geminiApiKey || '')}"
        />
        <p class="hint-box">
          إذا تُرك هذا الحقل فارغًا، يستخدم التطبيق محرّك <strong>Tesseract.js</strong> المجاني مباشرة على المتصفح.
          عند إدخال مفتاحك الشخصي، تُستخرج حتى الكتابة اليدوية والجداول المعقدة بدقة عالية جدًا.
        </p>
      </div>
    </section>
  `;
}

function render() {
  const app = document.getElementById('app');
  if (!app) return;

  let mainBody = '';
  if (state.activeTab === 'workspace') mainBody = renderWorkspaceTab();
  else if (state.activeTab === 'template') mainBody = renderTemplateTab();
  else if (state.activeTab === 'history') mainBody = renderHistoryTab();
  else if (state.activeTab === 'settings') mainBody = renderSettingsTab();

  app.innerHTML = `
    <div class="app-shell">
      <header class="topbar">
        <div class="topbar-inner">
          <div class="brand">
            <img src="./assets/icon-192.png" alt="شعار التطبيق" class="brand-icon" />
            <div class="brand-text">
              <div class="brand-title">محوّل أوراق الرياضيات</div>
              <div class="brand-subtitle">الخامسة ج - د • معاوية المجيد</div>
            </div>
          </div>

          <nav class="desktop-tabs" aria-label="التنقل الرئيسي">
            <button class="dtab ${state.activeTab === 'workspace' ? 'active' : ''}" data-tab="workspace">الورقة</button>
            <button class="dtab ${state.activeTab === 'template' ? 'active' : ''}" data-tab="template">القالب</button>
            <button class="dtab ${state.activeTab === 'history' ? 'active' : ''}" data-tab="history">السجل (${state.history.length})</button>
            <button class="dtab ${state.activeTab === 'settings' ? 'active' : ''}" data-tab="settings">الإعدادات</button>
          </nav>

          <button class="template-chip ${state.template.isCustom ? 'custom' : ''}" data-tab="template" title="إدارة القالب المرجعي">
            <span class="chip-dot"></span>
            <span>${escapeText(state.template.name)}</span>
          </button>
        </div>
      </header>

      <main class="main-content">
        ${mainBody}
      </main>

      <nav class="bottom-nav" aria-label="شريط التنقل السفلي">
        <button class="nav-item ${state.activeTab === 'workspace' ? 'active' : ''}" data-tab="workspace">
          ${ICONS.doc}
          <span>الورقة</span>
        </button>
        <button class="nav-item ${state.activeTab === 'template' ? 'active' : ''}" data-tab="template">
          ${ICONS.template}
          <span>القالب</span>
        </button>
        <button class="nav-item ${state.activeTab === 'history' ? 'active' : ''}" data-tab="history">
          ${ICONS.history}
          <span>السجل</span>
        </button>
        <button class="nav-item ${state.activeTab === 'settings' ? 'active' : ''}" data-tab="settings">
          ${ICONS.settings}
          <span>الإعدادات</span>
        </button>
      </nav>
    </div>
  `;

  bindEvents();
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 500);
}

async function handleExportDocx(customTitle = null, customContent = null, saveToHistory = true) {
  const title = customTitle !== null ? customTitle : state.title;
  const content = customContent !== null ? customContent : state.content;

  if (!state.template.buffer) {
    showToast('القالب المرجعي غير محمّل بعد. افتح تبويب القالب لرفعه.', 'error');
    return;
  }
  if (!title.trim() && !content.trim()) {
    showToast('أضف نصًا أو عنوانًا قبل التصدير.', 'error');
    return;
  }

  state.exporting = true;
  render();

  try {
    const filename = makeSafeArabicFilename(title);
    const { blob, stats } = await generateDocxFromTemplate(
      state.template.buffer,
      { title, content },
      state.settings
    );
    triggerDownload(blob, filename);

    if (saveToHistory) {
      addHistoryEntry({
        title: title || 'ورقة رياضيات — الخامسة ج - د',
        content,
        filename,
        templateName: state.template.name,
        sourceType: state.sourceType,
        stats,
      });
      state.history = loadHistory();
    }

    state.lastExportFilename = filename;
    state.step = 3;
    showToast(`تم تحميل الورقة: ${filename}`, 'success');
  } catch (err) {
    console.error(err);
    showToast(err?.message || 'حدث خطأ أثناء توليد ملف Word.', 'error');
  } finally {
    state.exporting = false;
    render();
  }
}

async function handleImageFile(file) {
  if (!file) {
    showToast('لم يتم اختيار أي صورة.', 'error');
    return;
  }
  const isImage = /^image\//.test(file.type || '') || /\.(png|jpe?g|webp|gif|bmp|heic|heif)$/i.test(file.name || '');
  if (!isImage) {
    showToast('الرجاء اختيار صورة صالحة (PNG / JPG / WEBP).', 'error');
    return;
  }

  if (state.sourceImageUrl) {
    URL.revokeObjectURL(state.sourceImageUrl);
  }
  state.sourceImageUrl = URL.createObjectURL(file);
  state.showFullSourceImage = false;
  state.processing = true;
  state.progressStatus = `جارٍ تجهيز الصورة «${file.name || 'صورة'}» للاستخراج...`;
  state.progressPct = 0.05;
  render();

  try {
    const res = await extractTextFromImage(file, state.settings, ({ status, progress }) => {
      state.progressStatus = status;
      state.progressPct = progress;
      const fill = document.querySelector('.progress-fill');
      const head = document.querySelector('.progress-head');
      if (fill && head) {
        fill.style.width = `${Math.max(5, Math.round(progress * 100))}%`;
        head.innerHTML = `<span>${escapeText(status)}</span><span dir="ltr">${Math.round(progress * 100)}%</span>`;
      } else {
        render();
      }
    });

    if (res.title) state.title = res.title;
    state.content = res.content;
    state.sourceType = 'image';
    state.sourceName = `${file.name || 'صورة التمرين'} (${res.engine === 'gemini' ? 'Gemini Vision' : 'Tesseract OCR'})`;
    state.step = 2;
    state.mobilePane = 'edit';
    showToast(
      res.confidence != null
        ? `تم استخراج النص (ثقة التعرّف ~${res.confidence}%). راجع الأرقام ثم حمّل الملف.`
        : 'تم استخراج النص بنجاح! راجعه سريعًا ثم حمّل ملف Word.',
      'success'
    );
  } catch (err) {
    console.error(err);
    showToast(err?.message || 'تعذّرت قراءة النص من الصورة.', 'error');
  } finally {
    state.processing = false;
    render();
  }
}

async function handleDocxInputFile(file) {
  if (!file) {
    showToast('لم يتم اختيار أي ملف Word.', 'error');
    return;
  }
  if (file.name && !/\.(docx|dotx|dotm)$/i.test(file.name) && /^image\//.test(file.type || '')) {
    showToast('يبدو أنك اخترت صورة. استخدم زر «رفع صورة تمرين» أو اختر ملف .docx.', 'error');
    return;
  }

  state.processing = true;
  state.progressStatus = `جارٍ قراءة الملف «${file.name || 'ملف Word'}» واستخراج الجداول والكسور...`;
  state.progressPct = 0.45;
  render();

  try {
    const buf = await file.arrayBuffer();
    if (!buf || buf.byteLength === 0) {
      throw new Error('الملف فارغ أو تعذّر الوصول إليه على الجهاز.');
    }
    const res = await extractFromDocx(buf, state.settings);
    if (res.title) state.title = res.title;
    state.content = res.content;
    state.sourceType = 'docx';
    state.sourceName = `${file.name || 'ملف Word'} (${res.tableCount} جداول)`;
    if (state.sourceImageUrl) {
      URL.revokeObjectURL(state.sourceImageUrl);
      state.sourceImageUrl = null;
    }
    state.step = 2;
    state.mobilePane = 'edit';
    showToast('تم استخراج محتوى Word مع الحفاظ على الجداول والتشكيل!', 'success');
  } catch (err) {
    console.error(err);
    showToast(
      err?.message?.includes('word/document.xml')
        ? err.message
        : `تعذّرت قراءة ملف Word (${err?.message || 'تأكّد أنه ملف .docx صالح'}).`,
      'error'
    );
  } finally {
    state.processing = false;
    render();
  }
}

async function handleUploadReferenceTemplate(file) {
  if (!file) {
    showToast('لم يتم اختيار أي ملف قالب.', 'error');
    return;
  }

  const displayName = file.name || 'modele_custom.docx';
  showToast(`جارٍ فحص وتثبيت القالب «${displayName}»...`, 'info');

  try {
    const buf = await file.arrayBuffer();
    if (!buf || buf.byteLength === 0) {
      throw new Error('الملف فارغ أو تعذّر الوصول إليه على الهاتف.');
    }
    // Validate real OOXML structure via JSZip even if Android strips the file extension
    const summary = await inspectTemplate(buf, displayName);
    await savePinnedTemplate({
      name: displayName,
      size: file.size || buf.byteLength,
      buffer: buf,
      summary,
    });
    state.template = {
      isCustom: true,
      name: displayName,
      size: file.size || buf.byteLength,
      buffer: buf,
      summary,
    };
    showToast(`تم تثبيت القالب «${displayName}» بنجاح!`, 'success');
    render();
  } catch (err) {
    console.error(err);
    showToast(
      err?.message || 'تأكّد أن الملف قالب Word صالح بصيغة .dotx أو .docx.',
      'error'
    );
  }
}

function insertSnippetIntoTextarea(snippet) {
  const ta = document.getElementById('input-content');
  const decoded = snippet.replace(/\\n/g, '\n');
  if (!ta) {
    state.content = (state.content ? state.content + '\n' : '') + decoded;
    render();
    return;
  }
  const start = ta.selectionStart ?? ta.value.length;
  const end = ta.selectionEnd ?? ta.value.length;
  const next = ta.value.slice(0, start) + decoded + ta.value.slice(end);
  ta.value = next;
  state.content = next;
  ta.focus();
  const cursor = start + decoded.length;
  ta.setSelectionRange(cursor, cursor);
  updateLivePreviewOnly();
}

function bindEvents() {
  // Navigation tabs
  document.querySelectorAll('[data-tab]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.activeTab = btn.dataset.tab;
      render();
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });
  });

  // Stepper clicks
  document.querySelectorAll('[data-step]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const s = Number(btn.dataset.step);
      state.step = s;
      if (s === 1) {
        document.getElementById('upload-card')?.scrollIntoView({ behavior: 'smooth' });
      } else if (s === 2) {
        state.mobilePane = 'preview';
        render();
        document.getElementById('preview-pane')?.scrollIntoView({ behavior: 'smooth' });
      }
    });
  });

  document.getElementById('btn-step-export')?.addEventListener('click', () => handleExportDocx());

  // Native file input change listeners (no programmatic .click() — Android/WebView safe!)
  const bindFileInput = (id, handler) => {
    const el = document.getElementById(id);
    if (!el) return;
    el.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      if (!f) {
        showToast('لم يتم اختيار أي ملف.', 'info');
        return;
      }
      try {
        await handler(f);
      } finally {
        // Reset value only after processing completes (prevents premature clearing on older Android WebView)
        el.value = '';
      }
    });
  };

  bindFileInput('input-image', handleImageFile);
  bindFileInput('input-camera', handleImageFile);
  bindFileInput('input-docx', handleDocxInputFile);

  // Drag and drop on upload zone
  const dropZone = document.getElementById('drop-zone');
  if (dropZone) {
    ['dragenter', 'dragover'].forEach((ev) =>
      dropZone.addEventListener(ev, (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
      })
    );
    ['dragleave', 'drop'].forEach((ev) =>
      dropZone.addEventListener(ev, (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
      })
    );
    dropZone.addEventListener('drop', (e) => {
      const f = e.dataTransfer?.files?.[0];
      if (!f) return;
      if (/^image\//.test(f.type)) handleImageFile(f);
      else if (/\.docx$/i.test(f.name)) handleDocxInputFile(f);
      else if (/\.(dotx|dotm)$/i.test(f.name)) handleUploadReferenceTemplate(f);
      else showToast('صيغة غير مدعومة. ارفع صورة أو ملف .docx.', 'error');
    });
  }

  // Quick links
  document.getElementById('btn-load-sample')?.addEventListener('click', () => {
    state.title = SAMPLE_WORKSHEET.title;
    state.content = SAMPLE_WORKSHEET.content;
    state.sourceType = 'sample';
    state.sourceName = 'نموذج جاهز — الخامسة ج - د';
    state.step = 2;
    showToast('تم تحميل نموذج رياضيات جاهز بالتشكيل والكسور والجدول!', 'success');
    render();
  });

  document.getElementById('btn-paste-clipboard')?.addEventListener('click', async () => {
    try {
      const txt = await navigator.clipboard.readText();
      if (!txt.trim()) {
        showToast('الحافظة فارغة حاليًا.', 'error');
        return;
      }
      state.content = txt.trim();
      state.sourceType = 'text';
      state.sourceName = 'نص ملصوق من الحافظة';
      state.step = 2;
      state.mobilePane = 'edit';
      showToast('تم لصق النص بنجاح!', 'success');
      render();
    } catch {
      showToast('اضغط مطوّلًا داخل مربع النص للصق يدويًا.', 'info');
      document.getElementById('input-content')?.focus();
    }
  });

  document.getElementById('btn-clear-worksheet')?.addEventListener('click', () => {
    state.title = '';
    state.content = '';
    state.sourceType = 'text';
    state.sourceName = 'إدخال يدوي';
    if (state.sourceImageUrl) {
      URL.revokeObjectURL(state.sourceImageUrl);
      state.sourceImageUrl = null;
    }
    state.step = 1;
    state.mobilePane = 'edit';
    render();
    document.getElementById('input-title')?.focus();
  });

  // Mobile Edit/Preview switcher
  document.querySelectorAll('[data-pane]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.mobilePane = btn.dataset.pane;
      render();
    });
  });

  // Live editing inputs
  document.getElementById('input-title')?.addEventListener('input', (e) => {
    state.title = e.target.value;
    if (state.step === 1 && state.title.trim()) state.step = 2;
    updateLivePreviewOnly();
  });

  document.getElementById('input-content')?.addEventListener('input', (e) => {
    state.content = e.target.value;
    if (state.step === 1 && state.content.trim()) state.step = 2;
    updateLivePreviewOnly();
  });

  // Snippet insertion chips
  document.querySelectorAll('[data-snippet]').forEach((btn) => {
    btn.addEventListener('click', () => insertSnippetIntoTextarea(btn.dataset.snippet));
  });

  // Toggle source image viewer
  document.getElementById('btn-toggle-source-img')?.addEventListener('click', () => {
    state.showFullSourceImage = !state.showFullSourceImage;
    render();
  });
  document.getElementById('btn-open-source-img')?.addEventListener('click', () => {
    state.showFullSourceImage = true;
    render();
  });

  // Export button & secondary buttons
  document.getElementById('btn-export-docx')?.addEventListener('click', () => handleExportDocx());
  document.getElementById('btn-switch-preview')?.addEventListener('click', () => {
    state.mobilePane = state.mobilePane === 'preview' ? 'edit' : 'preview';
    render();
  });
  document.getElementById('btn-go-template')?.addEventListener('click', () => {
    state.activeTab = 'template';
    render();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  });

  // Template manager actions (native file input — no programmatic .click())
  bindFileInput('input-template-file', handleUploadReferenceTemplate);
  document.getElementById('btn-reset-template')?.addEventListener('click', async () => {
    await clearPinnedTemplate();
    state.template.isCustom = false;
    showToast('تمت العودة إلى القالب المدمج modele_2025.docx.', 'success');
    await initTemplate();
  });

  // History actions
  document.getElementById('btn-clear-history')?.addEventListener('click', () => {
    clearHistory();
    state.history = [];
    showToast('تم مسح السجل المحلي.', 'info');
    render();
  });

  document.querySelectorAll('[data-open-history]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const item = state.history.find((h) => h.id === btn.dataset.openHistory);
      if (!item) return;
      state.title = item.title;
      state.content = item.content;
      state.sourceType = 'history';
      state.sourceName = `من السجل (${formatArabicDate(item.createdAt)})`;
      state.activeTab = 'workspace';
      state.step = 2;
      state.mobilePane = 'preview';
      showToast('تم فتح الورقة من السجل.', 'success');
      render();
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });
  });

  document.querySelectorAll('[data-redownload-history]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const item = state.history.find((h) => h.id === btn.dataset.redownloadHistory);
      if (!item) return;
      handleExportDocx(item.title, item.content, false);
    });
  });

  document.querySelectorAll('[data-del-history]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.history = deleteHistoryEntry(btn.dataset.delHistory);
      render();
    });
  });

  // Settings toggles
  document.querySelectorAll('[data-setting-toggle]').forEach((input) => {
    input.addEventListener('change', (e) => {
      const key = e.target.dataset.settingToggle;
      state.settings[key] = e.target.checked;
      saveSettings(state.settings);
      showToast('تم حفظ الإعداد وتطبيقه على المعاينة والتصدير.', 'success');
    });
  });

  document.getElementById('select-ocr-lang')?.addEventListener('change', (e) => {
    state.settings.ocrLanguage = e.target.value;
    saveSettings(state.settings);
  });

  document.getElementById('input-gemini-key')?.addEventListener('change', (e) => {
    state.settings.geminiApiKey = e.target.value.trim();
    saveSettings(state.settings);
    showToast(
      state.settings.geminiApiKey
        ? 'تم حفظ مفتاح Gemini Vision محليًا على جهازك.'
        : 'تم الرجوع إلى محرّك Tesseract.js المدمج.',
      'success'
    );
  });
}

// Register PWA Service Worker
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  });
}

// Initial mount
render();
initTemplate();
