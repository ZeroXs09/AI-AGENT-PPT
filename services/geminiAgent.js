import { GoogleGenAI } from '@google/genai';
import { getStockPhotoUrl, getPhotoCredit } from './imageService.js';
import { planDeckLayouts } from './layoutPlanner.js';
import { excerpt } from './documentStore.js';

/**
 * Model IDs valid di Google Gemini API yang dipakai FlyPtx.
 * Daftar dikoreksi dari respons API sungguhan (Nov 2026):
 * - gemini-3.5-flash-lite: model Flash-Lite cepat & stabil (pengganti gemini-2.5-flash-lite yang 404)
 * - gemini-3.8-flash: model Flash terkini
 * - gemini-3.1-pro-preview: model Pro terkini (pengganti gemini-2.5-pro yang 404)
 * - gemini-flash-lite-latest / gemini-flash-latest: alias resmi fallback
 */
export const MODEL_OPTIONS = [
    { id: 'gemini-3.5-flash-lite', label: 'Gemini 3.5 Flash-Lite (Cepat)' },
    { id: 'gemini-3.5-flash', label: 'Gemini 3.5 Flash (Stabil)' },
    { id: 'gemini-3.8-flash', label: 'Gemini 3.8 Flash' },
    { id: 'gemini-3.1-pro-preview', label: 'Gemini 3.1 Pro' },
    { id: 'gemini-flash-lite-latest', label: 'Gemini Flash-Lite terbaru' },
    { id: 'gemini-flash-latest', label: 'Gemini Flash terbaru' },
];

const LEGACY_MODEL_MAP = {
    'gemini-2.5-flash-lite': 'gemini-3.5-flash-lite',
    'gemini-2.5-pro': 'gemini-3.1-pro-preview',
    'gemini-2.5-flash': 'gemini-3.5-flash',
};

const FALLBACK_CHAIN = [
    'gemini-3.5-flash-lite',
    'gemini-3.5-flash',
    'gemini-flash-lite-latest',
    'gemini-3.8-flash',
    'gemini-flash-latest',
];

/** Batas teks dokumen yang dikirim ke model (karakter). */
export const MAX_DOC_CHARS = 150000;

const LANGUAGE_NAME = {
    id: 'Bahasa Indonesia',
    en: 'English',
    zh: '简体中文',
};

const TONE_GUIDE = {
    executive: 'decisive, board-level, evidence first',
    startup: 'energetic, problem-solution, growth oriented',
    academic: 'analytical, precise, method aware',
    casual: 'conversational, plain language, story driven',
};

function clean(value, maxChars = 400) {
    const text = String(value ?? '')
        .replace(/\*\*(.*?)\*\*/g, '$1')
        .replace(/`([^`]*)`/g, '$1')
        .replace(/\s+/g, ' ')
        .trim();
    if (text.length <= maxChars) {
        return text;
    }
    const cut = text.slice(0, maxChars + 20);
    const space = cut.lastIndexOf(' ', maxChars);
    const base = space > maxChars * 0.55 ? cut.slice(0, space) : text.slice(0, maxChars);
    return `${base.trim().replace(/[,;:.\-–—]+$/, '')}…`;
}

function asArray(value) {
    return Array.isArray(value) ? value : [];
}

function stripTopicPreamble(str) {
    if (!str || typeof str !== 'string') {
        return '';
    }
    return str
        .replace(/^(presentasi\s+(tentang|mengenai|berdasarkan\s+dokumen)\s*[:\-]?\s*)/i, '')
        .replace(/^(presentation\s+(about|on|based\s+on)\s*[:\-]?\s*)/i, '')
        .replace(/^(ringkasan\s+(tentang|mengenai|dokumen)\s*[:\-]?\s*)/i, '')
        .trim();
}

function modelChainFor(model) {
    const normalized = LEGACY_MODEL_MAP[model] || model;
    if (normalized && normalized !== 'auto' && MODEL_OPTIONS.some((m) => m.id === normalized)) {
        return [normalized, ...FALLBACK_CHAIN.filter((m) => m !== normalized)];
    }
    return FALLBACK_CHAIN;
}

/* ────────────────────────────── prompt ────────────────────────────── */

function buildSystemPrompt(language, tone) {
    const lang = LANGUAGE_NAME[language] || LANGUAGE_NAME.id;
    const toneGuide = TONE_GUIDE[tone] || TONE_GUIDE.executive;
    return [
        'You are FlyPtx, a senior presentation content architect.',
        'You write the CONTENT of slides, never the visual layout: a renderer chooses the layout from the fields you fill.',
        '',
        'Output contract:',
        '- Return ONE valid JSON object. No markdown fence, no commentary.',
        '- Top level: { "deckTitle": string, "deckSubtitle": string, "slides": [ ... ] }.',
        '- Use ' + lang + ' for all written copy. Keep tone: ' + toneGuide + '.',
        '',
        'Every slide object may contain:',
        '{',
        '  "contentType": "claim" | "evidence" | "data" | "steps" | "comparison" | "quote" | "closing",',
        '  "badge": "SHORT LABEL (2-3 words, optional)",',
        '  "title": "clear insight-driven headline, max 10 words",',
        '  "subtitle": "one substantive supporting sentence explaining context or significance, 14-30 words (optional)",',
        '  "points": [{ "headline": "max 8 words", "description": "rich analytical explanation with concrete facts, mechanism, or implication, 20-36 words" }],',
        '  "cards": [{ "badge": "01", "title": "max 6 words", "description": "substantive explanation with concrete detail and impact, 20-34 words" }],',
        '  "steps": [{ "title": "max 6 words", "description": "clear actionable detail and rationale, 16-28 words" }],',
        '  "keyMetric": "a number with unit, e.g. 72% or 1.4x (optional)",',
        '  "metricLabel": "what the number means and its context, max 18 words",',
        '  "quote": "verbatim quote, max 36 words (optional)",',
        '  "quoteAuthor": "who said it",',
        '  "table": { "headers": ["..."], "rows": [["..."]] },',
        '  "chart": { "title": "...", "labels": ["..."], "values": [1, 2], "unit": "..." },',
        '  "imageKeywords": "3-6 English words describing a concrete photographic scene",',
        '  "sourceRefs": ["1", "3"],',
        '  "speakerNotes": "3-4 informative sentences with deeper context, examples, or talking points the speaker can read aloud"',
        '}',
        '',
        'Rules that are not optional:',
        '1. Fill only the fields the content needs. Never fill every field of one slide. A slide is one idea.',
        '2. Depth and substance matter: avoid shallow slogans or generic one-liners. Every content slide must teach something concrete—explain the how, why, mechanism, trade-offs, or real-world impact.',
        '3. points max 4 (prefer 3-4 well-explained points on content slides), cards max 3, steps max 5. Never use "bullets" and never return placeholder text such as lorem ipsum or 85%.',
        '4. Slide 1 is the cover: title + subtitle + badge, nothing else.',
        '5. Slide 2 is an agenda with 3-5 informative points.',
        '6. The last slide is the close: impactful title + substantive subtitle summarizing the core takeaway and call to action (20-35 words), no points and no cards.',
        '7. Numbers are evidence. Use keyMetric or chart values ONLY when the number comes from the document or from provided references. If you do not have the number, leave keyMetric and chart empty and write a qualitative claim instead. Never invent a statistic, year or percentage.',
        '8. If references are provided, add their numbers to "sourceRefs" for every slide that uses them.',
        '9. Selective visuals: fill imageKeywords (3-5 concrete English nouns matching the slide AND deck topic) ONLY for slides where a real photograph adds clarity (cover, narrative/claim, case study, visual highlight). Leave imageKeywords as "" (empty) for data charts, tables, agendas, 3-card grids, numbered lists, or divider slides so the deck feels natural and uncrowded.',
        '10. speakerNotes are always present, rich, and specific to the slide.',
    ].join('\n');
}

function buildUserPrompt({ prompt, slideCount, document, research, language }) {
    const lines = [];
    lines.push(`Presentation request: ${prompt}`);
    lines.push(`Total slides: exactly ${slideCount} (including cover, agenda and close).`);
    lines.push(`Language: ${LANGUAGE_NAME[language] || LANGUAGE_NAME.id}.`);

    if (document) {
        lines.push('');
        if (prompt && !/^presentasi berdasarkan dokumen/i.test(prompt.trim())) {
            lines.push(`CRITICAL: The user provided a custom creative direction ("${prompt}") together with the attached document "${document.filename}".`);
            lines.push('Follow the user\'s creative direction, angle, audience, or upgrade instructions faithfully while grounding every fact, claim, and number in the attached document.');
        } else {
            lines.push(`The attached document "${document.filename}" is the primary source. Base every claim on it, keep its numbers exactly, and follow its structure where it makes sense.`);
        }
        lines.push('Do not summarise the document into one slide: distribute its substance across the deck.');
        if (/\[SUGGESTED_CHARTS_JSON\]/.test(document.extractedText || '')) {
            lines.push('The attached file is a structured spreadsheet (CSV/XLSX) with pre-computed statistics and [SUGGESTED_CHARTS_JSON]. Include 1-2 data slides using the exact "chart" { title, labels, values, unit } objects from [SUGGESTED_CHARTS_JSON], plus a comparison "table" slide and exact "keyMetric" highlights.');
        }
    }

    if (research && (research.summary || asArray(research.sources).length)) {
        lines.push('');
        lines.push('Deep Web Research Brief (synthesize these verified facts, numbers, mechanisms, and case studies deeply across the slides):');
        if (research.summary) {
            lines.push(research.summary);
        }
        asArray(research.sources).forEach((source, i) => {
            lines.push(`[${i + 1}] ${source.title || source.url} — ${source.url || ''}`);
        });
        lines.push('Cite the numbers in square brackets in sourceRefs, e.g. ["1"].');
    }

    return lines.join('\n');
}

function buildContents({ systemPrompt, userPrompt, document }) {
    const parts = [{ text: `${systemPrompt}\n\n${userPrompt}` }];

    if (document) {
        const isPdf = document.mimeType === 'application/pdf' && document.buffer && document.buffer.length <= 12 * 1024 * 1024;
        if (isPdf) {
            parts.push({
                inlineData: {
                    mimeType: 'application/pdf',
                    data: document.buffer.toString('base64'),
                },
            });
        }
        const text = String(document.extractedText || '').slice(0, MAX_DOC_CHARS);
        if (text) {
            parts.push({
                text: `Document text (${document.filename}), keep facts and numbers exact:\n\n${text}`,
            });
        }
    }

    return [{ role: 'user', parts }];
}

/* ────────────────────────────── API call ────────────────────────────── */

async function requestGemini({ apiKey, modelChain, contents, temperature = 0.7, timeoutMs = 60000, config = {} }) {
    const ai = new GoogleGenAI({ apiKey });
    let lastError = null;

    for (const modelName of modelChain) {
        try {
            let timer;
            const timeout = new Promise((_, reject) => {
                timer = setTimeout(() => reject(new Error(`Timeout: ${modelName} tidak merespons`)), timeoutMs);
            });
            const request = ai.models.generateContent({
                model: modelName,
                contents,
                config: { temperature, ...config },
            });
            const response = await Promise.race([request, timeout]);
            clearTimeout(timer);

            const text = String(response.text || '').trim();
            if (!text) {
                throw new Error('Respons kosong dari Gemini');
            }
            return { text, response, modelUsed: modelName };
        } catch (err) {
            lastError = err;
            console.warn(`[GeminiAgent] ${modelName} gagal: ${err.message}`);
            if (/API_KEY_INVALID|API key not valid|PERMISSION_DENIED/i.test(err.message || '')) {
                break;
            }
        }
    }
    throw lastError || new Error('Gagal memanggil Gemini API');
}

export async function researchTopic({ topic, language = 'id', apiKey = null, model = 'auto' }) {
    const activeApiKey = apiKey || process.env.GEMINI_API_KEY;
    if (!activeApiKey) {
        throw new Error('Gemini API key belum diatur.');
    }
    if (!topic || !String(topic).trim()) {
        throw new Error('Topik riset kosong.');
    }

    const prompt = [
        'Conduct DEEP RESEARCH on the topic below for an executive-grade presentation. Prioritise primary sources, official reports, and recent verifiable data.',
        `Topic: ${String(topic).slice(0, 600)}`,
        `Answer in ${LANGUAGE_NAME[language] || LANGUAGE_NAME.id}.`,
        'Structure your brief into 3 sections with 8-12 rich, fact-dense bullet points total:',
        '1. QUANTITATIVE DATA & METRICS: concrete statistics, percentages, timelines, and scale figures with years/sources.',
        '2. MECHANISMS, CONTEXT & TRENDS: how things work, root causes, policy/market drivers, and key shifts.',
        '3. CHALLENGES, CASE STUDIES & STRATEGIC IMPLICATIONS: real-world examples, trade-offs, and actionable outlook.',
        'Every fact must be verifiable and every number must come strictly from the sources you found.',
        'End with a line: SOURCES: then the URLs you actually used, one per line.',
    ].join('\n');

    const { text, response, modelUsed } = await requestGemini({
        apiKey: activeApiKey,
        modelChain: modelChainFor(model),
        contents: [{ role: 'user', parts: [{ text: prompt }] }],
        temperature: 0.2,
        timeoutMs: 60000,
        config: { tools: [{ googleSearch: {} }] },
    });

    const sources = [];
    const seen = new Set();
    const chunks = asArray(response?.candidates?.[0]?.groundingMetadata?.groundingChunks);
    chunks.forEach((chunk) => {
        const url = chunk?.web?.uri;
        if (url && !seen.has(url)) {
            seen.add(url);
            sources.push({ title: clean(chunk.web.title || url, 120), url });
        }
    });

    const urlPattern = /https?:\/\/[^\s)\]"']+/g;
    const mentioned = text.match(urlPattern) || [];
    mentioned.forEach((url) => {
        if (!seen.has(url)) {
            seen.add(url);
            sources.push({ title: new URL(url).hostname.replace(/^www\./, ''), url });
        }
    });

    const summary = text
        .replace(/SOURCES:[\s\S]*$/i, '')
        .replace(urlPattern, '')
        .replace(/\n{3,}/g, '\n\n')
        .trim();

    return { summary: clean(summary, 5000), sources: sources.slice(0, 12), modelUsed, query: topic };
}

/* ────────────────────────────── normalisasi ────────────────────────────── */

function normalizePoints(rawPoints, rawBullets) {
    const points = asArray(rawPoints)
        .map((point) => {
            if (typeof point === 'string') {
                return { headline: clean(point, 70), description: '' };
            }
            return {
                headline: clean(point?.headline || point?.title || '', 100),
                description: clean(point?.description || point?.detail || '', 300),
            };
        })
        .filter((point) => point.headline);

    if (points.length) {
        return points.slice(0, 4);
    }

    return asArray(rawBullets)
        .map((bullet) => {
            const text = clean(typeof bullet === 'string' ? bullet : bullet?.text, 240);
            if (!text) {
                return null;
            }
            const [headline, ...rest] = text.split(':');
            if (rest.length && headline.length <= 60) {
                return { headline: headline.trim(), description: rest.join(':').trim() };
            }
            return { headline: clean(text, 70), description: '' };
        })
        .filter(Boolean)
        .slice(0, 4);
}

function normalizeTable(rawTable) {
    if (!rawTable || !Array.isArray(rawTable.rows) || rawTable.rows.length < 2) {
        return null;
    }
    const headers = asArray(rawTable.headers).map((h) => clean(h, 40)).slice(0, 5);
    const rows = rawTable.rows
        .slice(0, 8)
        .map((row) => asArray(row).map((cell) => clean(cell, 70)).slice(0, headers.length || 5))
        .filter((row) => row.length >= 2);
    if (!headers.length || rows.length < 2) {
        return null;
    }
    return { headers, rows };
}

function normalizeChart(rawChart) {
    if (!rawChart) {
        return null;
    }
    const labels = asArray(rawChart.labels).map((l) => clean(l, 24));
    const values = asArray(rawChart.values).map((v) => Number(v)).filter((v) => Number.isFinite(v));
    const count = Math.min(labels.length, values.length);
    if (count < 2) {
        return null;
    }
    return {
        title: clean(rawChart.title, 60),
        labels: labels.slice(0, count),
        values: values.slice(0, count),
        unit: clean(rawChart.unit, 16),
    };
}

function normalizeSlide(raw, index, sourcesCount) {
    const slide = raw && typeof raw === 'object' ? raw : {};
    const title = clean(slide.title, 140);
    const keyMetric = clean(slide.keyMetric, 20);
    const quote = clean(slide.quote, 240);
    const cards = asArray(slide.cards)
        .map((card) => ({
            badge: clean(card?.badge, 16),
            title: clean(card?.title, 70),
            description: clean(card?.description, 260),
        }))
        .filter((card) => card.title || card.description)
        .slice(0, 4);
    const steps = asArray(slide.steps)
        .map((step) => ({
            title: clean(step?.title || step?.label, 65),
            description: clean(step?.description || step?.detail, 220),
        }))
        .filter((step) => step.title)
        .slice(0, 5);

    const slideNumber = index + 1;
    const notesText = clean(slide.speakerNotes, 700);
    const sourceRefs = asArray(slide.sourceRefs)
        .map((ref) => String(ref).replace(/[^0-9]/g, ''))
        .filter((ref) => ref && Number(ref) >= 1 && Number(ref) <= Math.max(sourcesCount, 1));

    return {
        slideNumber,
        contentType: clean(slide.contentType, 20) || 'claim',
        badge: clean(slide.badge, 40),
        title,
        subtitle: clean(slide.subtitle, 260),
        points: normalizePoints(slide.points, slide.bullets),
        cards,
        steps,
        keyMetric,
        metricLabel: clean(slide.metricLabel, 110),
        quote,
        quoteAuthor: clean(slide.quoteAuthor || slide.attribution, 80),
        table: normalizeTable(slide.table),
        chart: normalizeChart(slide.chart),
        imageKeywords: Array.isArray(slide.imageKeywords)
            ? clean(slide.imageKeywords.join(' '), 90)
            : clean(slide.imageKeywords || slide.imagePrompt, 90),
        sourceRefs,
        speakerNotes: notesText || `Jelaskan inti slide "${title || `ke-${slideNumber}`}" dalam dua kalimat.`,
    };
}

function normalizeDeck(rawDeck, { prompt, slideCount, language, sources }) {
    const rawSlides = asArray(rawDeck?.slides);
    const slides = rawSlides
        .map((slide, index) => normalizeSlide(slide, index, asArray(sources).length))
        .filter((slide) => slide.title || slide.keyMetric || slide.quote);

    const deduped = [];
    slides.forEach((slide) => {
        const previous = deduped[deduped.length - 1];
        if (previous && previous.title.toLowerCase() === slide.title.toLowerCase() && !slide.points.length && !slide.cards.length) {
            return;
        }
        deduped.push(slide);
    });

    const target = Math.max(3, Math.min(20, Number(slideCount) || 6));
    let planned = deduped;
    if (planned.length > target) {
        const last = planned[planned.length - 1];
        planned = planned.slice(0, target - 1).concat(last);
    }

    if (planned.length < 3) {
        throw new Error('Model mengembalikan slide terlalu sedikit untuk dirender.');
    }

    planned.forEach((slide, i) => {
        slide.slideNumber = i + 1;
    });

    const fallbackTitle = clean(stripTopicPreamble(prompt) || prompt, 110) || (language === 'en' ? 'Strategy Briefing' : 'Strategi dan Rencana');
    return {
        deckTitle: clean(rawDeck?.deckTitle || rawDeck?.title, 120) || fallbackTitle,
        deckSubtitle: clean(rawDeck?.deckSubtitle || rawDeck?.subtitle, 180),
        slides: planned,
        sources: asArray(sources).map((s, i) => ({ index: i + 1, title: clean(s.title, 120), url: s.url })),
    };
}

/* ────────────────────────────── gambar ────────────────────────────── */

const PHOTO_ELIGIBLE_LAYOUTS = new Set([
    'title',
    'split_image_right',
    'split_image_left',
    'full_bleed_image',
    'stat_overlay_image',
    'image_grid_2',
]);

async function enrichDeckSlides(deck, originalTopic, photoOptions = {}) {
    if (!Array.isArray(deck.slides)) {
        deck.slides = [];
    }
    const usedUrls = new Set();

    for (let index = 0; index < deck.slides.length; index += 1) {
        const slide = deck.slides[index];
        const layout = slide.layout || '';
        const isCover = index === 0;
        const wantsPhoto = isCover
            || (PHOTO_ELIGIBLE_LAYOUTS.has(layout) && (index % 2 === 0 || Boolean(slide.imageKeywords)))
            || (layout === 'quote_full_bleed' && Boolean(slide.imageKeywords) && index % 3 === 0);

        if (!wantsPhoto) {
            slide.imageUrl = '';
            slide.photoCredit = '';
            continue;
        }

        const keywords = slide.imageKeywords || `${slide.title} ${originalTopic}`;
        try {
            const url = await getStockPhotoUrl(keywords, {
                ...photoOptions,
                slideIndex: index,
                usedUrls,
                topicPrompt: originalTopic,
            });
            slide.imageUrl = url || '';
            slide.photoCredit = url ? getPhotoCredit(url) : '';
        } catch (err) {
            console.warn(`[GeminiAgent] Foto slide ${index + 1} gagal: ${err.message}`);
            slide.imageUrl = '';
            slide.photoCredit = '';
        }
    }
}

/* ────────────────────────────── fallback ────────────────────────────── */

function documentSlides(document, { language, slideCount, topic }) {
    if (!document) {
        return null;
    }
    const isEn = language === 'en';
    const text = String(document.extractedText || '').replace(/\s+/g, ' ').trim();
    if (text.length < 240) {
        return null;
    }
    const sentences = text
        .split(/(?<=[.!?])\s+/)
        .map((sentence) => sentence.trim())
        .filter((sentence) => sentence.length >= 45 && sentence.length <= 320);
    if (sentences.length < 4) {
        return null;
    }

    const target = Math.max(3, Math.min(12, Number(slideCount) || 6));
    const perSlide = Math.max(2, Math.ceil(sentences.length / Math.max(target - 2, 1)));
    const slides = [{
        badge: isEn ? 'DOCUMENT BRIEF' : 'BRIEF DOKUMEN',
        title: topic || document.filename.replace(/\.[^.]+$/, ''),
        subtitle: isEn ? `Summary of ${document.filename}` : `Ringkasan dokumen ${document.filename}`,
        speakerNotes: isEn ? 'Open with the purpose of the document.' : 'Buka dengan tujuan dokumen ini.',
        imageKeywords: 'business document analysis desk',
    }];

    for (let i = 0; i < sentences.length && slides.length < target - 1; i += perSlide) {
        const chunk = sentences.slice(i, i + perSlide);
        const headline = clean(chunk[0], 70);
        slides.push({
            badge: isEn ? `PART ${slides.length}` : `BAGIAN ${slides.length}`,
            title: headline,
            points: chunk.slice(1).map((sentence) => ({
                headline: clean(sentence, 70),
                description: clean(sentence, 180),
            })),
            speakerNotes: isEn ? 'Read the key findings of this part.' : 'Bacakan temuan utama bagian ini.',
            imageKeywords: 'team working document review office',
        });
    }

    slides.push({
        title: isEn ? 'Thank you' : 'Terima kasih',
        subtitle: isEn ? 'Questions and discussion' : 'Diskusi dan tanya jawab',
        speakerNotes: isEn ? 'Close and invite questions.' : 'Tutup dan buka sesi tanya jawab.',
    });
    return slides;
}

async function generateFallbackDeck(prompt, slideCount, language, reasonNotice = null, photoOptions = {}, tone = 'executive', document = null, research = null) {
    const isEn = language === 'en';
    const rawClean = prompt && prompt.trim() ? prompt.trim() : (isEn ? 'Strategic Innovation' : 'Strategi Inovasi');
    const cleanTopic = stripTopicPreamble(rawClean) || rawClean;
    const targetCount = Math.max(3, Math.min(20, parseInt(slideCount, 10) || 5));
    const topicWords = cleanTopic.split(/\s+/).slice(0, 4).join(' ');

    const fromDocument = documentSlides(document, { language, slideCount: targetCount, topic: cleanTopic });
    let slides;

    if (fromDocument) {
        slides = fromDocument;
    } else {
        slides = [{
            badge: isEn ? 'EXECUTIVE BRIEFING' : 'BRIEFING EKSEKUTIF',
            title: cleanTopic,
            subtitle: isEn
                ? `A structured analysis of ${topicWords}.`
                : `Analisis terstruktur mengenai ${topicWords}.`,
            speakerNotes: isEn ? `Welcome to the briefing on ${cleanTopic}.` : `Selamat datang dalam briefing mengenai ${cleanTopic}.`,
            imageKeywords: `${cleanTopic} professional environment`,
        }];

        const body = isEn
            ? [
                { title: 'Why this matters now', points: [{ headline: 'Pressure is rising', description: 'Demand and expectations grow faster than current capacity.' }, { headline: 'Window of action', description: 'Decisions taken in the next two quarters set the trajectory.' }, { headline: 'Cost of waiting', description: 'Delay compounds operational and financial risk.' }] },
                { title: 'What the evidence shows', points: [{ headline: 'Clear signals', description: 'Consistent patterns across markets and internal data.' }, { headline: 'Open questions', description: 'Two assumptions still need validation before scale.' }] },
                { title: 'Three moves that matter', cards: [{ badge: '01', title: 'Focus', description: 'Concentrate resources on the highest-leverage segment.' }, { badge: '02', title: 'Sequence', description: 'Ship the first milestone within one quarter.' }, { badge: '03', title: 'Measure', description: 'Track one primary metric every week.' }] },
                { title: 'How we execute', steps: [{ title: 'Align', description: 'Agree on the single objective and owner.' }, { title: 'Build', description: 'Deliver the smallest useful version.' }, { title: 'Scale', description: 'Expand only after the metric moves.' }] },
                { title: 'Decisions required', points: [{ headline: 'Approve direction', description: 'Confirm the objective and the trade-offs.' }, { headline: 'Assign owner', description: 'One accountable lead per workstream.' }] },
            ]
            : [
                { title: 'Mengapa ini penting sekarang', points: [{ headline: 'Tekanan meningkat', description: 'Permintaan dan ekspektasi tumbuh lebih cepat dari kapasitas saat ini.' }, { headline: 'Jendela aksi', description: 'Keputusan dua kuartal ke depan menentukan arah jangka panjang.' }, { headline: 'Biaya menunggu', description: 'Penundaan memperbesar risiko operasional dan finansial.' }] },
                { title: 'Apa yang ditunjukkan data', points: [{ headline: 'Sinyal jelas', description: 'Pola konsisten terlihat di pasar maupun data internal.' }, { headline: 'Pertanyaan terbuka', description: 'Dua asumsi masih perlu divalidasi sebelum skala.' }] },
                { title: 'Tiga langkah utama', cards: [{ badge: '01', title: 'Fokus', description: 'Konsentrasikan sumber daya pada segmen dengan daya ungkit tertinggi.' }, { badge: '02', title: 'Urutan', description: 'Selesaikan tonggak pertama dalam satu kuartal.' }, { badge: '03', title: 'Ukur', description: 'Pantau satu metrik utama setiap minggu.' }] },
                { title: 'Cara eksekusi', steps: [{ title: 'Selaraskan', description: 'Sepakati satu tujuan dan pemiliknya.' }, { title: 'Bangun', description: 'Kirim versi paling kecil yang berguna.' }, { title: 'Skalakan', description: 'Perluas setelah metrik bergerak.' }] },
                { title: 'Keputusan yang dibutuhkan', points: [{ headline: 'Setujui arah', description: 'Konfirmasi tujuan dan trade-off yang diambil.' }, { headline: 'Tetapkan pemilik', description: 'Satu penanggung jawab per alur kerja.' }] },
            ];

        for (const section of body) {
            if (slides.length >= targetCount - 1) {
                break;
            }
            slides.push({
                ...section,
                speakerNotes: isEn ? `Explain ${section.title.toLowerCase()} with one concrete example.` : `Jelaskan ${section.title.toLowerCase()} dengan satu contoh konkret.`,
                imageKeywords: `${cleanTopic} ${section.title} business context`,
            });
        }

        slides.push({
            title: isEn ? 'Thank you' : 'Terima kasih',
            subtitle: isEn ? 'Questions and discussion' : 'Diskusi dan tanya jawab',
            speakerNotes: isEn ? 'Close and invite questions.' : 'Tutup dan buka sesi tanya jawab.',
        });
    }

    slides = planDeckLayouts(slides, {
        seed: `fallback-${cleanTopic}-${Date.now()}`,
        sources: research?.sources || [],
    });

    return {
        deckTitle: cleanTopic,
        deckSubtitle: isEn ? 'Structural fallback deck' : 'Deck fallback struktural',
        slides,
        sources: asArray(research?.sources),
        fallbackReason: reasonNotice,
        modelUsed: 'FlyPtx Architectural Fallback',
        tone,
    };
}

/* ────────────────────────────── entry point ────────────────────────────── */

/**
 * Susun deck dari prompt, dokumen (opsional) dan hasil riset (opsional).
 */
export async function planPresentationDeck({
    prompt,
    slideCount = 6,
    language = 'id',
    apiKey = null,
    model = 'auto',
    onProgress = () => {},
    photoOptions = {},
    tone = 'executive',
    document = null,
    research = null,
}) {
    const activeApiKey = apiKey || process.env.GEMINI_API_KEY;
    const report = (n, label) => {
        try {
            onProgress(n, label);
        } catch {
            /* progress is best-effort */
        }
    };

    if (!activeApiKey || activeApiKey.trim() === '') {
        console.warn('[GeminiAgent] No GEMINI_API_KEY detected. Returning structured fallback deck.');
        return await generateFallbackDeck(prompt, slideCount, language, 'API key belum diatur di .env', photoOptions, tone, document, research);
    }

    const systemPrompt = buildSystemPrompt(language, tone);
    const userPrompt = buildUserPrompt({ prompt, slideCount, document, research, language });
    const contents = buildContents({ systemPrompt, userPrompt, document });

    report(2, document ? 'Membaca dokumen secara utuh' : 'Menyusun alur cerita');

    let rawDeck = null;
    let modelUsed = null;
    let lastError = null;

    try {
        const { text, modelUsed: used } = await requestGemini({
            apiKey: activeApiKey,
            modelChain: modelChainFor(model),
            contents,
            temperature: 0.7,
            timeoutMs: 60000,
            config: { responseMimeType: 'application/json' },
        });
        modelUsed = used;
        const jsonText = text.replace(/^```json\s*/i, '').replace(/```$/i, '').trim();
        const firstBrace = jsonText.indexOf('{');
        const lastBrace = jsonText.lastIndexOf('}');
        rawDeck = JSON.parse(firstBrace >= 0 ? jsonText.slice(firstBrace, lastBrace + 1) : jsonText);
    } catch (err) {
        lastError = err;
    }

    if (!rawDeck || !asArray(rawDeck.slides).length) {
        const reason = lastError?.message || 'Model tidak mengembalikan struktur slide yang valid';
        console.warn('[GeminiAgent] Fallback deck dipakai:', reason);
        const fallback = await generateFallbackDeck(prompt, slideCount, language, reason, photoOptions, tone, document, research);
        return fallback;
    }

    let deck;
    try {
        deck = normalizeDeck(rawDeck, {
            prompt,
            slideCount,
            language,
            sources: research?.sources || [],
        });
    } catch (err) {
        const fallback = await generateFallbackDeck(prompt, slideCount, language, err.message, photoOptions, tone, document, research);
        return fallback;
    }

    deck.slides = planDeckLayouts(deck.slides, {
        seed: `${deck.deckTitle}-${Date.now()}`,
        sources: deck.sources,
    });

    report(3, 'Memilih foto pendukung secara selektif');
    await enrichDeckSlides(deck, stripTopicPreamble(prompt) || prompt, photoOptions);

    return {
        ...deck,
        modelUsed,
        researchUsed: Boolean(research && (research.summary || asArray(research.sources).length)),
        documentUsed: document ? { filename: document.filename, chars: String(document.extractedText || '').length } : null,
    };
}
