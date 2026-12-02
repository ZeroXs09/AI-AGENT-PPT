/**
 * Layout Planner — memilih tata letak slide berdasarkan isi, bukan menyerahkannya ke LLM.
 *
 * Aturan ritme yang dijaga:
 *  - slide pertama = title, slide terakhir = conclusion / closing_cta
 *  - tidak ada dua layout sama berturut-turut
 *  - sisi foto bergantian (kanan / kiri / banner)
 *  - maksimal dua slide berfoto berturut-turut
 *  - minimal satu slide "napas" (non-kartu, non-foto) setiap tiga slide
 *  - dua slide data tidak boleh bersebelahan
 *  - layout hanya dipakai bila field pendukungnya ada (tidak ada placeholder)
 */

const IMAGE_LAYOUTS = new Set(['split_image_right', 'split_image_left', 'full_bleed_image', 'stat_overlay_image']);
const CARD_LAYOUTS = new Set(['card_grid_3', 'before_after', 'image_grid_2']);
const DATA_LAYOUTS = new Set(['stat_highlight', 'stat_overlay_image', 'chart_bar']);
const BREATHING_LAYOUTS = new Set(['agenda', 'section_divider', 'quote_full_bleed', 'timeline_steps', 'number_table']);

export const ALL_LAYOUTS = [
    'title', 'title_statement', 'agenda', 'section_divider',
    'split_image_right', 'split_image_left', 'full_bleed_image',
    'card_grid_3', 'numbered_list', 'two_column', 'before_after', 'image_grid_2',
    'stat_highlight', 'stat_overlay_image', 'quote_full_bleed',
    'timeline_steps', 'table_compare', 'chart_bar',
    'sources', 'conclusion', 'closing_cta',
];

export const LAYOUT_LABELS = {
    title: 'Sampul',
    title_statement: 'Pernyataan pembuka',
    agenda: 'Agenda',
    section_divider: 'Pembatas bagian',
    split_image_right: 'Teks + foto kanan',
    split_image_left: 'Teks + foto kiri',
    full_bleed_image: 'Foto penuh',
    card_grid_3: 'Grid kartu',
    numbered_list: 'Daftar bernomor',
    two_column: 'Dua kolom',
    before_after: 'Sebelum / sesudah',
    image_grid_2: 'Dua foto',
    stat_highlight: 'Sorotan angka',
    stat_overlay_image: 'Angka di atas foto',
    quote_full_bleed: 'Kutipan',
    timeline_steps: 'Lini masa',
    table_compare: 'Tabel perbandingan',
    chart_bar: 'Grafik batang',
    sources: 'Sumber',
    conclusion: 'Kesimpulan',
    closing_cta: 'Penutup',
};

function hashSeed(seed) {
    const input = String(seed ?? 'flyptx');
    let h = 2166136261;
    for (let i = 0; i < input.length; i += 1) {
        h ^= input.charCodeAt(i);
        h = Math.imul(h, 16777619);
    }
    return h >>> 0;
}

/** PRNG deterministik (mulberry32) supaya deck bisa direproduksi. */
export function makeRandom(seed) {
    let a = hashSeed(seed);
    return function next() {
        a = (a + 0x6D2B79F5) >>> 0;
        let t = a;
        t = Math.imul(t ^ (t >>> 15), t | 1);
        t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
        return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
}

function asArray(value) {
    return Array.isArray(value) ? value.filter((item) => item !== null && item !== undefined) : [];
}

function pointList(slide) {
    const points = asArray(slide.points)
        .map((p) => (typeof p === 'string' ? { headline: p, description: '' } : p))
        .filter((p) => p && (p.headline || p.title || p.description));
    if (points.length) {
        return points;
    }
    return asArray(slide.bullets)
        .map((b) => ({ headline: String(b), description: '' }))
        .filter((p) => p.headline);
}

/**
 * Klasifikasi isi slide → tipe konten yang bisa dirender.
 */
export function classifySlide(slide = {}) {
    const points = pointList(slide);
    const cards = asArray(slide.cards).filter((c) => c && (c.title || c.description));
    const steps = asArray(slide.steps);
    const images = asArray(slide.images).filter(Boolean);
    const hasImage = Boolean(slide.imageUrl || slide.imageKeywords) || asArray(slide.imageUrls).length > 0;
    const metric = String(slide.keyMetric || '').trim();
    const quote = String(slide.quote || slide.pullQuote || '').trim();

    if (quote) {
        return 'quote';
    }
    if (slide.chart && Array.isArray(slide.chart.values) && slide.chart.values.length >= 2) {
        return 'chart';
    }
    if (slide.table && Array.isArray(slide.table.rows) && slide.table.rows.length >= 2) {
        return 'table';
    }
    if (steps.length >= 3) {
        return 'steps';
    }
    if (metric) {
        return hasImage ? 'metric' : 'metric';
    }
    if (cards.length >= 2) {
        return 'cards';
    }
    if (images.length >= 2) {
        return 'images';
    }
    if (points.length >= 3) {
        return 'narrative';
    }
    if (points.length > 0) {
        return 'narrative';
    }
    if (slide.subtitle || slide.title) {
        return 'section';
    }
    return 'section';
}

function candidateLayouts(slide, position, total) {
    if (position === 0) {
        return ['title', 'title_statement'];
    }
    if (position === total - 1) {
        return ['conclusion', 'conclusion', 'closing_cta'];
    }

    const points = pointList(slide);
    const cards = asArray(slide.cards).filter((c) => c && (c.title || c.description));
    const steps = asArray(slide.steps);
    const images = asArray(slide.images).filter(Boolean);
    const hasImage = Boolean(slide.imageUrl || slide.imageKeywords) || asArray(slide.imageUrls).length > 0;
    const metric = String(slide.keyMetric || '').trim();
    const quote = String(slide.quote || slide.pullQuote || '').trim();
    const hasTable = slide.table && Array.isArray(slide.table.rows) && slide.table.rows.length >= 2;
    const hasChart = slide.chart && Array.isArray(slide.chart.values) && slide.chart.values.length >= 2;

    const out = [];

    if (quote) {
        out.push('quote_full_bleed', 'quote_full_bleed');
        if (hasImage) {
            out.push('full_bleed_image');
        }
        return out;
    }
    if (hasChart) {
        out.push('chart_bar');
    }
    if (hasTable) {
        out.push('table_compare');
    }
    if (steps.length >= 3) {
        out.push('timeline_steps', 'timeline_steps');
    }
    if (metric) {
        out.push('stat_highlight', 'stat_highlight');
        if (hasImage) {
            out.push('stat_overlay_image');
        }
    }
    if (cards.length >= 3) {
        out.push('card_grid_3', 'card_grid_3');
    }
    if (cards.length === 2) {
        out.push('before_after', 'card_grid_3');
    }
    if (images.length >= 2) {
        out.push('image_grid_2');
    }
    if (points.length >= 3) {
        out.push('numbered_list', 'agenda', 'timeline_steps');
    }
    if (points.length === 2) {
        out.push('two_column', 'numbered_list');
    }
    if (hasImage) {
        out.push('split_image_right', 'split_image_left', 'full_bleed_image');
    }
    if (!out.length) {
        out.push('section_divider', 'agenda');
    }
    return out;
}

function pickWeighted(candidates, random) {
    if (candidates.length === 1) {
        return candidates[0];
    }
    return candidates[Math.floor(random() * candidates.length)];
}

function nextImageSide(layout, lastSide) {
    if (layout === 'split_image_right' || layout === 'split_image_left') {
        return lastSide === 'right' ? 'split_image_left' : 'split_image_right';
    }
    return layout;
}

function isConclusion(slide) {
    if (!slide) {
        return false;
    }
    const points = pointList(slide);
    const cards = asArray(slide.cards);
    return slide.layout === 'conclusion' && points.length <= 2 && !cards.length;
}

/**
 * Tetapkan layout + varian geometri untuk seluruh deck.
 * @param {Array<object>} slides
 * @param {{seed?: string, sources?: Array<object>}} options
 */
export function planDeckLayouts(slides, options = {}) {
    if (!Array.isArray(slides) || slides.length === 0) {
        return [];
    }
    const random = makeRandom(options.seed || `deck-${Date.now()}`);

    // Sumber ditampilkan sebagai slide khusus tepat sebelum penutup.
    const sources = asArray(options.sources).filter((s) => s && (s.title || s.url));
    let working = slides.map((s) => ({ ...s }));

    // Buang penutup ganda yang memang ditandai sebagai conclusion.
    while (
        working.length >= 3
        && working[working.length - 1].layout === 'conclusion'
        && working[working.length - 2].layout === 'conclusion'
    ) {
        working.splice(working.length - 2, 1);
    }

    if (sources.length && !working.some((s) => s.layout === 'sources')) {
        const latest = working[working.length - 1] || {};
        const closesDeck = latest.layout === 'conclusion'
            || latest.layout === 'closing_cta'
            || (!asArray(latest.cards).length && !asArray(latest.points).length && !latest.keyMetric && !latest.quote);
        const sourceSlide = {
            layout: 'sources',
            badge: 'REFERENSI',
            title: 'Sumber & Rujukan',
            subtitle: 'Daftar sumber yang dipakai menyusun materi ini',
            sources,
            speakerNotes: 'Buka tautan sumber bila audiens meminta verifikasi data.',
        };
        working.splice(closesDeck ? working.length - 1 : working.length, 0, sourceSlide);
    }

    let previousLayout = null;
    let previousWasData = false;
    let imageRun = 0;
    let breathingRun = 0;
    let lastImageSide = 'left';

    working.forEach((slide, index) => {
        const position = index;
        const total = working.length;
        let candidates = candidateLayouts(slide, position, total);

        const isSourcesSlide = Array.isArray(slide.sources) && slide.sources.length > 0;
        const isLocked = position === 0 || position === total - 1 || isSourcesSlide;
        if (isSourcesSlide) {
            slide.slideNumber = index + 1;
            slide.layout = 'sources';
            slide.contentType = 'sources';
            slide.layoutVariant = 0;
            previousLayout = 'sources';
            previousWasData = false;
            imageRun = 0;
            breathingRun = 1;
            return;
        }

        if (!isLocked) {
            const withoutRepeat = candidates.filter((layout) => layout !== previousLayout);
            if (withoutRepeat.length) {
                candidates = withoutRepeat;
            }

            if (imageRun >= 2) {
                const withoutImages = candidates.filter((layout) => !IMAGE_LAYOUTS.has(layout));
                if (withoutImages.length) {
                    candidates = withoutImages;
                }
            }

            if (previousWasData) {
                const withoutData = candidates.filter((layout) => !DATA_LAYOUTS.has(layout));
                if (withoutData.length) {
                    candidates = withoutData;
                }
            }

            if (breathingRun >= 3) {
                const onlyBreathing = candidates.filter((layout) => BREATHING_LAYOUTS.has(layout));
                if (onlyBreathing.length) {
                    candidates = onlyBreathing;
                }
            }
        }

        let layout = pickWeighted(candidates, random);

        if (layout === 'conclusion' && position !== total - 1) {
            layout = 'section_divider';
        }

        layout = nextImageSide(layout, lastImageSide);

        slide.slideNumber = index + 1;
        slide.layout = layout;
        slide.layoutVariant = Math.floor(random() * 3);
        slide.contentType = classifySlide(slide);

        if (slide.layout === 'sources') {
            slide.layoutVariant = 0;
        }

        if (IMAGE_LAYOUTS.has(layout) || layout === 'image_grid_2') {
            imageRun += 1;
            if (layout === 'split_image_left') {
                lastImageSide = 'left';
            } else if (layout === 'split_image_right') {
                lastImageSide = 'right';
            }
        } else {
            imageRun = 0;
        }

        breathingRun = BREATHING_LAYOUTS.has(layout) ? Math.min(breathingRun + 1, 3) : 0;
        previousWasData = DATA_LAYOUTS.has(layout);
        previousLayout = layout;
    });

    return working;
}

/**
 * Pilih layout untuk satu slide baru tanpa merusak ritme tetangganya.
 */
export function planSingleLayout(deckSlides, index, options = {}) {
    if (!Array.isArray(deckSlides) || deckSlides.length === 0) {
        return { layout: 'split_image_right', layoutVariant: 0 };
    }
    const random = makeRandom(`${options.seed || 'single'}-${index}`);
    const slide = deckSlides[index] || {};
    const previous = deckSlides[index - 1];
    const next = deckSlides[index + 1];

    let candidates = candidateLayouts(slide, index, deckSlides.length);
    const blocked = new Set([previous?.layout, next?.layout].filter(Boolean));
    const filtered = candidates.filter((layout) => !blocked.has(layout));
    if (filtered.length) {
        candidates = filtered;
    }
    const layout = pickWeighted(candidates, random);
    return { layout, layoutVariant: Math.floor(random() * 3) };
}
