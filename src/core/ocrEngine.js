// Arabic Math OCR Engine
// 1) Offline-capable browser OCR using Tesseract.js (ara+fra / ara) with smart canvas preprocessing
// 2) Optional high-accuracy Gemini Vision OCR (when teacher supplies their own API key in Settings)

import { normalizeDigits } from './formatter.js';

// Preprocess image on an offscreen canvas to boost Arabic OCR clarity on phone shots
async function preprocessImageForOcr(file) {
  const imgUrl = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('تعذّر تحميل الصورة للمعالجة.'));
      el.src = imgUrl;
    });

    // Upscale modest images so small Arabic diacritics & fraction bars become crisp
    const maxDim = 2200;
    const minTarget = 1200;
    let scale = 1;
    if (Math.max(img.width, img.height) < minTarget) {
      scale = Math.min(2.2, minTarget / Math.max(img.width, img.height));
    } else if (Math.max(img.width, img.height) > maxDim) {
      scale = maxDim / Math.max(img.width, img.height);
    }

    const w = Math.max(1, Math.round(img.width * scale));
    const h = Math.max(1, Math.round(img.height * scale));
    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);

    // Grayscale + gentle contrast boost (avoid destructive thresholding that destroys thin tashkeel!)
    const imgData = ctx.getImageData(0, 0, w, h);
    const data = imgData.data;

    let minL = 255;
    let maxL = 0;
    const lum = new Uint8ClampedArray(w * h);
    for (let i = 0, p = 0; i < data.length; i += 4, p++) {
      const y = Math.round(0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2]);
      lum[p] = y;
      if (y < minL) minL = y;
      if (y > maxL) maxL = y;
    }

    const span = Math.max(40, maxL - minL);
    for (let i = 0, p = 0; i < data.length; i += 4, p++) {
      let val = ((lum[p] - minL) * 255) / span;
      // Soft S-curve enhancement to darken ink and brighten paper background
      if (val > 210) val = 255;
      else if (val < 65) val = Math.max(0, val * 0.72);
      else val = Math.min(255, val * 1.04);
      const v = Math.round(val);
      data[i] = v;
      data[i + 1] = v;
      data[i + 2] = v;
      data[i + 3] = 255;
    }

    ctx.putImageData(imgData, 0, 0);
    return await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
  } finally {
    URL.revokeObjectURL(imgUrl);
  }
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const res = String(reader.result || '');
      const comma = res.indexOf(',');
      resolve(comma >= 0 ? res.slice(comma + 1) : res);
    };
    reader.onerror = () => reject(new Error('تعذّر قراءة ملف الصورة.'));
    reader.readAsDataURL(file);
  });
}

function cleanOcrText(raw, normalizeEasternDigits = true) {
  let txt = String(raw || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  if (normalizeEasternDigits) {
    txt = normalizeDigits(txt);
  }

  // Tidy spaces around colons in Arabic headers
  txt = txt.replace(/\s+:/g, ' :').replace(/\s{2,}/g, ' ');
  // Re-split lines carefully (the space collapse above should not collapse newlines)
  txt = String(raw || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .split('\n')
    .map((line) => line.replace(/[ \t]{2,}/g, ' ').trim())
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  if (normalizeEasternDigits) {
    txt = normalizeDigits(txt);
  }

  return txt;
}

function guessTitleAndBody(text) {
  const lines = text.split('\n').map((l) => l.trim()).filter(Boolean);
  if (lines.length === 0) return { title: '', content: '' };

  const first = lines[0];
  if (
    lines.length > 1 &&
    first.length <= 75 &&
    !first.startsWith('|') &&
    !/(التمرين|التّمرين|الوضعية|الوضعيّة|تمرين|وضعية|السؤال|السّؤال)\s*(\d|الأو|عدد|:)/.test(first)
  ) {
    return {
      title: first,
      content: text.slice(text.indexOf(first) + first.length).trim(),
    };
  }
  return { title: '', content: text };
}

// Optional Gemini Vision extraction (directly from user's device using their own API key)
async function extractWithGeminiVision(file, apiKey, onProgress) {
  onProgress?.({ status: 'جارٍ إرسال الصورة لتحليل الذكاء الاصطناعي...', progress: 0.25 });
  const b64 = await fileToBase64(file);
  const mimeType = file.type || 'image/jpeg';

  const prompt = `أنت مساعد متخصص لمعلم رياضيات ابتدائي في تونس (السنة الخامسة أساسي).
استخرج كل النص العربي والفرنسي والأرقام والجداول والكسور من هذه الصورة بدقة تامة:
1. حافظ على التشكيل العربي إن وُجد دون حذفه.
2. اكتب الأرقام بالأرقام الغربية (0123456789) دون عكس ترتيبها، واحفظ المسافات بين آلاف الأرقام (مثل 2 800 أو 63 000).
3. اكتب الكسور الرياضية بصيغة بسط/مقام (مثل 2/5 أو 3/4).
4. اكتب الجداول بدقة بصيغة Markdown مع الحفاظ على ترتيب الأعمدة والصفوف من اليمين إلى اليسار (مثال: | العمود 1 | العمود 2 |).
5. ابدأ بعنوان الورقة في السطر الأول إذا كان واضحًا.
6. أعد النص المستخرج فقط بدون مقدمات أو تعليقات أو علامات كود \`\`\`.`;

  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${encodeURIComponent(apiKey)}`;
  const resp = await fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      contents: [
        {
          parts: [
            { text: prompt },
            { inline_data: { mime_type: mimeType, data: b64 } },
          ],
        },
      ],
      generationConfig: {
        temperature: 0.1,
      },
    }),
  });

  if (!resp.ok) {
    const errText = await resp.text().catch(() => '');
    throw new Error(`تعذّر تحليل الصورة عبر Gemini API (${resp.status}): ${errText.slice(0, 120)}`);
  }

  onProgress?.({ status: 'جارٍ تنسيق النص والجداول...', progress: 0.9 });
  const data = await resp.json();
  const extracted =
    data?.candidates?.[0]?.content?.parts?.map((p) => p.text || '').join('\n') || '';
  if (!extracted.trim()) {
    throw new Error('لم يُرجع النموذج أي نص من هذه الصورة.');
  }
  return extracted.replace(/^```[\w]*\n?/gm, '').replace(/```$/gm, '').trim();
}

const STATUS_LABELS = {
  'loading tesseract core': 'جارٍ تحميل محرّك القراءة (OCR)...',
  'initializing tesseract': 'جارٍ تهيئة المحرّك...',
  'loading language traineddata': 'جارٍ تحميل حزمة اللغة العربية...',
  'initializing api': 'جارٍ تجهيز قراءة النص...',
  'recognizing text': 'جارٍ استخراج النص العربي والأرقام...',
};

export async function extractTextFromImage(file, settings = {}, onProgress) {
  const apiKey = (settings.geminiApiKey || '').trim();
  if (apiKey) {
    const raw = await extractWithGeminiVision(file, apiKey, onProgress);
    const cleaned = cleanOcrText(raw, settings.normalizeEasternDigits !== false);
    const { title, content } = guessTitleAndBody(cleaned);
    onProgress?.({ status: 'اكتمل الاستخراج بنجاح!', progress: 1 });
    return { title, content, engine: 'gemini', confidence: null };
  }

  onProgress?.({ status: 'جارٍ تحسين وضوح الصورة...', progress: 0.08 });
  const inputSource = settings.ocrPreprocess !== false ? await preprocessImageForOcr(file) : file;

  const { createWorker } = await import('tesseract.js');
  const lang = settings.ocrLanguage || 'ara+fra';

  const worker = await createWorker(lang, 1, {
    logger: (m) => {
      const label = STATUS_LABELS[m.status] || 'جارٍ قراءة الصورة...';
      const pct = typeof m.progress === 'number' ? Math.min(0.98, 0.1 + m.progress * 0.88) : 0.35;
      onProgress?.({ status: label, progress: pct });
    },
  });

  try {
    const { data } = await worker.recognize(inputSource);
    const cleaned = cleanOcrText(data?.text || '', settings.normalizeEasternDigits !== false);
    if (!cleaned) {
      throw new Error('لم يتم العثور على نص واضح داخل الصورة. جرّب صورة أوضح أو ألصق النص يدويًا.');
    }
    const { title, content } = guessTitleAndBody(cleaned);
    onProgress?.({ status: 'اكتمل الاستخراج!', progress: 1 });
    return {
      title,
      content,
      engine: 'tesseract',
      confidence: typeof data?.confidence === 'number' ? Math.round(data.confidence) : null,
    };
  } finally {
    await worker.terminate();
  }
}
