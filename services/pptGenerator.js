import path from 'path';
import fs from 'fs';
import crypto from 'crypto';
import { fileURLToPath } from 'url';
import pptxgen from 'pptxgenjs';
import { planDeckLayouts } from './layoutPlanner.js';

/**
 * Renderer PPTX FlyPtx.
 *
 * Prinsip:
 *  - setiap slide memakai layout + varian geometri yang dipilih layoutPlanner
 *  - foto diunduh lebih dulu (timeout, cek status, cek tipe), lalu di-crop cover
 *  - tidak ada teks yang dipotong di tengah kata dan tidak ada placeholder
 */

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const CACHE_DIR = path.join(ROOT, 'generated', '.imagecache');
const SLIDE_W = 13.333;
const SLIDE_H = 7.5;
const M = 0.8;
const CONTENT_W = SLIDE_W - M * 2;

const THEMES = {
    dark: { bg: '0B0F14', card: '161D26', border: '26313F', text: 'F3F7FB', muted: '9FB0C2', accent: '4FD1C5', onAccent: '062522' },
    light: { bg: 'F7F9FC', card: 'FFFFFF', border: 'E1E7EF', text: '0E1726', muted: '5A6A7C', accent: '0F766E', onAccent: 'FFFFFF' },
    emerald: { bg: '07130E', card: '0F231A', border: '1F3B2E', text: 'EAFBF2', muted: '9CC7B4', accent: '34D399', onAccent: '04211A' },
    navy: { bg: '070D1B', card: '111A2E', border: '22304F', text: 'EDF3FF', muted: 'A3B3CE', accent: '5B9DFF', onAccent: '06142B' },
    burgundy: { bg: '160A0E', card: '261017', border: '3D1B26', text: 'FDEFF2', muted: 'D2A9B4', accent: 'F06A8A', onAccent: '2A0A12' },
    sunset: { bg: '170F08', card: '241708', border: '3D2A14', text: 'FFF6EA', muted: 'D8BE9C', accent: 'FFA94D', onAccent: '2A1604' },
};

const THEME_INVERSE = {
    dark: THEMES.light,
    light: THEMES.dark,
    emerald: { bg: 'EDF8F2', card: 'FFFFFF', border: 'CFE8DA', text: '08201A', muted: '3F6B58', accent: '0E9F6E', onAccent: 'FFFFFF' },
    navy: { bg: 'EEF4FE', card: 'FFFFFF', border: 'D3E1F8', text: '081226', muted: '456085', accent: '1D64D8', onAccent: 'FFFFFF' },
    burgundy: { bg: 'FCEFF2', card: 'FFFFFF', border: 'F0D2DA', text: '23080E', muted: '7A4552', accent: 'C0254A', onAccent: 'FFFFFF' },
    sunset: { bg: 'FFF5E9', card: 'FFFFFF', border: 'F1DDC2', text: '251405', muted: '7A5A34', accent: 'D97706', onAccent: 'FFFFFF' },
};

const ACCENT_LAYOUTS = new Set(['stat_highlight', 'stat_overlay_image', 'quote_full_bleed', 'section_divider', 'closing_cta']);
const NO_FOOTER = new Set(['title', 'title_statement', 'closing_cta', 'section_divider']);

/* ────────────────────────────── helpers teks ────────────────────────────── */

export function cleanText(value) {
    return String(value ?? '')
        .replace(/\*\*(.*?)\*\*/g, '$1')
        .replace(/`([^`]*)`/g, '$1')
        .replace(/^#{1,6}\s*/gm, '')
        .replace(/\s+/g, ' ')
        .trim();
}

/**
 * Potong teks pada batas kata, beri elipsis. Tidak pernah memotong di tengah kata.
 */
export function clampText(value, maxChars = 180) {
    const text = cleanText(value);
    if (text.length <= maxChars) {
        return text;
    }
    const window = text.slice(0, maxChars + 20);
    let breakAt = -1;
    for (const separator of [' ', ', ', '; ', '. ', '? ', '! ']) {
        const found = window.lastIndexOf(separator, maxChars);
        if (found > breakAt) {
            breakAt = found;
        }
    }
    const base = breakAt > maxChars * 0.55 ? window.slice(0, breakAt) : text.slice(0, maxChars);
    return `${base.trim().replace(/[,;:.\-–—]+$/, '')}…`;
}

function autoFont(text, base, min, softLimit) {
    const length = cleanText(text).length;
    if (length <= softLimit) {
        return base;
    }
    const scaled = base * Math.sqrt(softLimit / length);
    return Math.max(min, Math.round(scaled * 2) / 2);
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
        .map((b) => ({ headline: cleanText(b), description: '' }))
        .filter((p) => p.headline);
}

function cardList(slide) {
    return asArray(slide.cards).filter((c) => c && (c.title || c.description));
}

/* ────────────────────────────── warna & font ────────────────────────────── */

/**
 * Ritme warna: slide aksen dibalik, plus satu slide terang/gelap setiap empat slide.
 * Signature (idx, layout, total) benar-benar dipakai — tidak ada lagi warna statis.
 */
export function getSlideColors(index, layout, total, themeKey = 'dark', themeMusic = true) {
    const base = THEMES[themeKey] || THEMES.dark;
    const inverse = THEME_INVERSE[themeKey] || THEME_INVERSE.dark;
    const isEdge = index === 0 || index === total - 1;
    const accentSlide = ACCENT_LAYOUTS.has(layout);
    const rhythmBeat = index > 0 && index < total - 1 && index % 4 === 3;
    const inverted = themeMusic && !isEdge && (accentSlide || rhythmBeat);
    const palette = inverted ? inverse : base;
    return { ...palette, accent: palette.accent, inverted };
}

/* ────────────────────────────── gambar ────────────────────────────── */

const MIME_EXT = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/gif': 'gif', 'image/webp': 'webp' };

function cacheKey(url) {
    return crypto.createHash('sha1').update(String(url)).digest('hex');
}

function readCache(url) {
    try {
        const key = cacheKey(url);
        const metaPath = path.join(CACHE_DIR, `${key}.json`);
        if (!fs.existsSync(metaPath)) {
            return null;
        }
        const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
        const binPath = path.join(CACHE_DIR, `${key}.bin`);
        if (!fs.existsSync(binPath)) {
            return null;
        }
        const buffer = fs.readFileSync(binPath);
        return { data: `${meta.mime};base64,${buffer.toString('base64')}`, mime: meta.mime, bytes: buffer.length, credit: meta.credit || '' };
    } catch {
        return null;
    }
}

function writeCache(url, buffer, mime, credit) {
    try {
        fs.mkdirSync(CACHE_DIR, { recursive: true });
        const key = cacheKey(url);
        fs.writeFileSync(path.join(CACHE_DIR, `${key}.bin`), buffer);
        fs.writeFileSync(path.join(CACHE_DIR, `${key}.json`), JSON.stringify({ url, mime, credit, cachedAt: Date.now() }));
        const files = fs.readdirSync(CACHE_DIR).filter((f) => f.endsWith('.json'));
        if (files.length > 240) {
            files
                .map((f) => ({ f, t: fs.statSync(path.join(CACHE_DIR, f)).mtimeMs }))
                .sort((a, b) => a.t - b.t)
                .slice(0, files.length - 240)
                .forEach(({ f }) => {
                    const key2 = f.replace(/\.json$/, '');
                    fs.rmSync(path.join(CACHE_DIR, f), { force: true });
                    fs.rmSync(path.join(CACHE_DIR, `${key2}.bin`), { force: true });
                });
        }
    } catch {
        /* cache bersifat opsional */
    }
}

async function downloadImage(url, credit = '') {
    const cached = readCache(url);
    if (cached) {
        return cached;
    }
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 8000);
    try {
        const response = await fetch(url, {
            signal: controller.signal,
            redirect: 'follow',
            headers: { 'User-Agent': 'FlyPtx/2.0 (+https://flyptx.app)' },
        });
        if (!response.ok) {
            throw new Error(`HTTP ${response.status}`);
        }
        const mime = String(response.headers.get('content-type') || '').split(';')[0].toLowerCase();
        if (!mime.startsWith('image/')) {
            throw new Error(`bukan gambar (${mime || 'tanpa content-type'})`);
        }
        const bytes = Buffer.from(await response.arrayBuffer());
        if (bytes.length < 1024) {
            throw new Error('gambar terlalu kecil / rusak');
        }
        if (bytes.length > 8 * 1024 * 1024) {
            throw new Error('gambar melebihi 8 MB');
        }
        writeCache(url, bytes, mime, credit);
        return { data: `${mime};base64,${bytes.toString('base64')}`, mime, bytes: bytes.length, credit };
    } finally {
        clearTimeout(timer);
    }
}

/**
 * Unduh semua foto sebelum render. Kegagalan dicatat dan slide memakai latar warna,
 * bukan gambar rusak yang membuat file PPTX gagal.
 */
async function prepareDeckImages(slides, stats) {
    const urls = new Set();
    slides.forEach((s) => {
        if (s.imageUrl) {
            urls.add(s.imageUrl);
        }
        asArray(s.images).forEach((img) => {
            const url = typeof img === 'string' ? img : img?.url;
            if (url) {
                urls.add(url);
            }
        });
    });

    const entries = new Map();
    const list = [...urls];
    stats.imagesRequested = list.length;

    for (let i = 0; i < list.length; i += 4) {
        const batch = list.slice(i, i + 4);
        await Promise.all(batch.map(async (url) => {
            try {
                entries.set(url, await downloadImage(url));
            } catch (err) {
                stats.imagesFailed += 1;
                stats.imageErrors.push(`${url.split('?')[0].slice(-60)}: ${err.message}`);
            }
        }));
    }
    return entries;
}

/* ────────────────────────────── primitif slide ────────────────────────────── */

function createContext(pres, deck, themeKey, stats) {
    return {
        pres,
        deck,
        themeKey,
        stats,
        fonts: { head: 'Arial', body: 'Arial' },
    };
}

function rect(ctx, slide, x, y, w, h, fill, options = {}) {
    slide.addShape(options.round ? ctx.pres.ShapeType.roundRect : ctx.pres.ShapeType.rect, {
        x, y, w, h,
        rectRadius: options.round ? (options.radius || 0.08) : undefined,
        fill: { color: fill, transparency: options.transparency ?? 0 },
        line: options.line ? { color: options.line, width: options.lineWidth || 1 } : { color: fill, width: 0 },
    });
}

function addText(ctx, slide, text, options) {
    const size = options.size ?? 14;
    if (options.trackMin !== false && size < ctx.stats.minFont) {
        ctx.stats.minFont = size;
    }
    slide.addText(text, {
        x: options.x,
        y: options.y,
        w: options.w,
        h: options.h,
        fontSize: size,
        fontFace: options.fontFace || ctx.fonts.body,
        color: options.color,
        bold: Boolean(options.bold),
        italic: Boolean(options.italic),
        align: options.align || 'left',
        valign: options.valign || 'top',
        margin: options.margin ?? 0,
        lineSpacingMultiple: options.lineSpacing || 1.12,
        charSpacing: options.charSpacing,
        fit: options.fit || 'shrink',
        isTextBox: true,
        wrap: true,
        transparency: options.transparency,
    });
}

function addRichText(ctx, slide, items, options) {
    items.forEach((item) => {
        const size = item.options?.fontSize;
        if (typeof size === 'number' && size < ctx.stats.minFont) {
            ctx.stats.minFont = size;
        }
    });
    slide.addText(items, {
        x: options.x,
        y: options.y,
        w: options.w,
        h: options.h,
        fontFace: options.fontFace || ctx.fonts.body,
        valign: options.valign || 'top',
        align: options.align || 'left',
        margin: 0,
        fit: 'shrink',
        wrap: true,
        lineSpacingMultiple: options.lineSpacing || 1.1,
    });
}

function addImage(ctx, slide, entry, x, y, w, h, altText) {
    if (!entry?.data) {
        return false;
    }
    slide.addImage({
        data: entry.data,
        x, y, w, h,
        sizing: { type: 'cover', w, h },
        altText: cleanText(altText).slice(0, 180) || 'Foto pendukung slide',
    });
    return true;
}

function kicker(ctx, slide, text, x, y, C) {
    const label = cleanText(text);
    if (!label) {
        return;
    }
    rect(ctx, slide, x, y + 0.06, 0.36, 0.045, C.accent);
    addText(ctx, slide, label.toUpperCase(), {
        x: x + 0.5,
        y: y - 0.04,
        w: 6.6,
        h: 0.3,
        size: 10.5,
        color: C.accent,
        bold: true,
        charSpacing: 1.6,
        valign: 'middle',
    });
}

function sourceLine(ctx, slide, s, C) {
    const refs = asArray(s.sourceRefs).map((r) => String(r).trim()).filter(Boolean);
    if (!refs.length) {
        return;
    }
    addText(ctx, slide, `Sumber: ${refs.map((r) => (r.startsWith('[') ? r : `[${r}]`)).join(' ')}`, {
        x: M,
        y: SLIDE_H - 0.72,
        w: 7.6,
        h: 0.24,
        size: 8.5,
        color: C.muted,
        italic: true,
        trackMin: false,
    });
}

function chrome(ctx, slide, s, index, total, C) {
    if (NO_FOOTER.has(s.layout)) {
        sourceLine(ctx, slide, s, C);
        return;
    }
    const title = clampText(ctx.deck.deckTitle || '', 52);
    addText(ctx, slide, title, {
        x: M,
        y: SLIDE_H - 0.5,
        w: 8.4,
        h: 0.24,
        size: 8.5,
        color: C.muted,
        trackMin: false,
    });
    addText(ctx, slide, `${index + 1} / ${total}`, {
        x: SLIDE_W - M - 0.9,
        y: SLIDE_H - 0.5,
        w: 0.9,
        h: 0.24,
        size: 8.5,
        color: C.muted,
        align: 'right',
        trackMin: false,
    });
    sourceLine(ctx, slide, s, C);
}

function pointsItems(points, C, { headSize = 13.5, bodySize = 11, max = 4 } = {}) {
    const items = [];
    points.slice(0, max).forEach((point, i) => {
        items.push({
            text: clampText(point.headline || point.title || '', 80),
            options: { bold: true, color: C.text, fontSize: headSize, breakLine: !point.description, paraSpaceBefore: i === 0 ? 0 : 7 },
        });
        if (point.description) {
            items.push({
                text: clampText(point.description, 260),
                options: { color: C.muted, fontSize: bodySize, breakLine: true, paraSpaceAfter: 2 },
            });
        }
    });
    return items;
}

function addPointsBlock(ctx, slide, points, box, C, options = {}) {
    const items = pointsItems(points, C, options);
    if (!items.length) {
        return;
    }
    addRichText(ctx, slide, items, {
        x: box.x,
        y: box.y,
        w: box.w,
        h: box.h,
        lineSpacing: 1.16,
    });
}

function addHeading(ctx, slide, s, box, C, options = {}) {
    const size = autoFont(s.title, options.base || 30, options.min || 20, 62);
    addText(ctx, slide, clampText(s.title, options.maxChars || 120), {
        x: box.x,
        y: box.y,
        w: box.w,
        h: box.h || 1.0,
        size,
        color: options.color || C.text,
        bold: true,
        fontFace: ctx.fonts.head,
        lineSpacing: 0.98,
    });
    if (s.subtitle && options.showSubtitle !== false) {
        const subY = box.y + (box.h || 1.0) + 0.12;
        addText(ctx, slide, clampText(s.subtitle, 220), {
            x: box.x,
            y: subY,
            w: box.w,
            h: 0.68,
            size: 12,
            color: options.subColor || C.muted,
        });
    }
}

function notes(ctx, slide, s) {
    const parts = [];
    if (s.speakerNotes) {
        parts.push(cleanText(s.speakerNotes));
    }
    if (s.photoCredit) {
        parts.push(`Foto: ${cleanText(s.photoCredit)}`);
    }
    if (parts.length) {
        slide.addNotes(parts.join('\n\n'));
    }
}

/* ────────────────────────────── renderer per layout ────────────────────────────── */

function renderTitle(ctx, slide, s, index, total, C, images) {
    const variant = s.layoutVariant % 3;
    const image = s.imageUrl ? images.get(s.imageUrl) : null;

    if (variant === 1 && image) {
        addImage(ctx, slide, image, 0, 0, SLIDE_W, SLIDE_H, s.title);
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, '000000', { transparency: 42 });
        rect(ctx, slide, 0, 0, 8.2, SLIDE_H, '000000', { transparency: 22 });
    } else if (variant === 2 && image) {
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
        addImage(ctx, slide, image, 0, 4.35, SLIDE_W, 3.15, s.title);
    } else if (image) {
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
        addImage(ctx, slide, image, 7.85, 0, 5.48, SLIDE_H, s.title);
        rect(ctx, slide, 0, 0, 7.9, SLIDE_H, C.bg);
    } else {
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
        rect(ctx, slide, SLIDE_W - 3.2, 0, 3.2, SLIDE_H, C.accent, { transparency: 82 });
    }

    const onImage = Boolean(image) && (variant === 1);
    const textColor = onImage ? 'FFFFFF' : C.text;
    const mutedColor = onImage ? 'D8E3EC' : C.muted;
    const boxX = variant === 2 ? 1.4 : 1.1;
    const boxW = variant === 2 ? SLIDE_W - 2.8 : 6.4;
    const boxY = variant === 2 ? 1.15 : 2.05;

    if (s.badge) {
        rect(ctx, slide, boxX, boxY - 0.62, 0.42, 0.05, C.accent);
        addText(ctx, slide, cleanText(s.badge).toUpperCase(), {
            x: boxX + 0.54,
            y: boxY - 0.76,
            w: 5.6,
            h: 0.32,
            size: 10.5,
            color: C.accent,
            bold: true,
            charSpacing: 1.8,
            valign: 'middle',
        });
    }

    const titleSize = autoFont(s.title, 40, 24, 70);
    addText(ctx, slide, clampText(s.title, 140), {
        x: boxX,
        y: boxY,
        w: boxW,
        h: titleSize > 32 ? 2.0 : 1.55,
        size: titleSize,
        color: textColor,
        bold: true,
        fontFace: ctx.fonts.head,
        lineSpacing: 0.98,
        align: variant === 2 ? 'center' : 'left',
    });
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 160), {
            x: boxX,
            y: boxY + (titleSize > 32 ? 2.15 : 1.7),
            w: variant === 2 ? boxW : boxW - 0.4,
            h: 0.9,
            size: 14,
            color: mutedColor,
            align: variant === 2 ? 'center' : 'left',
        });
    }
    notes(ctx, slide, s);
}

function renderTitleStatement(ctx, slide, s, index, total, C) {
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    rect(ctx, slide, 0, 0, SLIDE_W, 0.16, C.accent);
    const size = autoFont(s.title, 42, 26, 80);
    addText(ctx, slide, clampText(s.title, 150), {
        x: 1.6,
        y: 2.1,
        w: SLIDE_W - 3.2,
        h: 2.6,
        size,
        color: C.text,
        bold: true,
        fontFace: ctx.fonts.head,
        align: 'center',
        valign: 'middle',
        lineSpacing: 1.02,
    });
    rect(ctx, slide, SLIDE_W / 2 - 0.45, 5.05, 0.9, 0.05, C.accent);
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 140), {
            x: 2.4,
            y: 5.25,
            w: SLIDE_W - 4.8,
            h: 0.7,
            size: 13,
            color: C.muted,
            align: 'center',
        });
    }
    notes(ctx, slide, s);
}

function renderAgenda(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const items = pointList(s).slice(0, 6);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    rect(ctx, slide, 0, 0, 0.18, SLIDE_H, C.accent);
    addHeading(ctx, slide, s, { x: M + 0.4, y: 0.85, w: 7.4, h: 1.05 }, C, { base: 30, min: 22 });

    const startY = s.subtitle ? 2.55 : 2.15;
    if (variant === 1 || items.length <= 4) {
        const rowH = Math.min(0.85, (SLIDE_H - startY - 0.9) / Math.max(items.length, 1));
        items.forEach((item, i) => {
            const y = startY + i * rowH;
            addText(ctx, slide, String(i + 1).padStart(2, '0'), {
                x: M + 0.4, y, w: 0.7, h: rowH - 0.1,
                size: 18, color: C.accent, bold: true, fontFace: ctx.fonts.head,
            });
            addText(ctx, slide, clampText(item.headline || item.description, 90), {
                x: M + 1.2, y: y + 0.04, w: CONTENT_W - 1.4, h: rowH - 0.18,
                size: 14, color: C.text, bold: variant === 1,
            });
            rect(ctx, slide, M + 0.4, y + rowH - 0.08, CONTENT_W - 0.4, 0.012, C.border);
        });
    } else {
        const colW = (CONTENT_W - 1.6) / 2;
        items.forEach((item, i) => {
            const col = i % 2;
            const row = Math.floor(i / 2);
            const x = M + 0.4 + col * (colW + 0.9);
            const y = startY + row * 1.15;
            addText(ctx, slide, String(i + 1).padStart(2, '0'), {
                x, y, w: 0.6, h: 0.5, size: 20, color: C.accent, bold: true, fontFace: ctx.fonts.head,
            });
            addText(ctx, slide, clampText(item.headline || item.description, 70), {
                x: x + 0.7, y: y + 0.08, w: colW - 0.7, h: 0.7, size: 13, color: C.text, bold: true,
            });
        });
    }
    notes(ctx, slide, s);
}

function renderSectionDivider(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const number = String(index + 1).padStart(2, '0');

    if (variant === 1) {
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.accent);
        addText(ctx, slide, number, {
            x: M, y: 1.2, w: 4, h: 1.6, size: 66, color: C.onAccent, bold: true, fontFace: ctx.fonts.head, transparency: 55,
        });
        addText(ctx, slide, clampText(s.title, 110), {
            x: M, y: 2.85, w: CONTENT_W, h: 1.9, size: autoFont(s.title, 36, 22, 60), color: C.onAccent, bold: true, fontFace: ctx.fonts.head,
        });
        if (s.subtitle) {
            addText(ctx, slide, clampText(s.subtitle, 140), {
                x: M, y: 4.9, w: CONTENT_W - 1, h: 0.8, size: 13, color: C.onAccent, transparency: 25,
            });
        }
    } else if (variant === 2) {
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
        rect(ctx, slide, SLIDE_W - 4.6, 0, 4.6, SLIDE_H, C.accent, { transparency: 88 });
        rect(ctx, slide, SLIDE_W - 4.6, 0, 0.1, SLIDE_H, C.accent);
        addText(ctx, slide, number, {
            x: M, y: 1.6, w: 2.4, h: 1.2, size: 54, color: C.accent, bold: true, fontFace: ctx.fonts.head,
        });
        addText(ctx, slide, clampText(s.title, 110), {
            x: M, y: 2.9, w: 7.6, h: 1.9, size: autoFont(s.title, 34, 22, 60), color: C.text, bold: true, fontFace: ctx.fonts.head,
        });
        if (s.subtitle) {
            addText(ctx, slide, clampText(s.subtitle, 130), {
                x: M, y: 4.95, w: 7.2, h: 0.8, size: 13, color: C.muted,
            });
        }
    } else {
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
        rect(ctx, slide, 0, 0, 6.4, SLIDE_H, C.accent);
        addText(ctx, slide, number, {
            x: 0.7, y: 0.7, w: 2, h: 0.9, size: 46, color: C.onAccent, bold: true, fontFace: ctx.fonts.head, transparency: 45,
        });
        addText(ctx, slide, clampText(s.title, 90), {
            x: 0.7, y: 2.5, w: 5.1, h: 2.2, size: autoFont(s.title, 34, 20, 55), color: C.onAccent, bold: true, fontFace: ctx.fonts.head,
        });
        if (s.subtitle) {
            addText(ctx, slide, clampText(s.subtitle, 160), {
                x: 6.9, y: 2.7, w: 5.5, h: 2.0, size: 14, color: C.muted,
            });
        }
        notes(ctx, slide, s);
        return;
    }
    notes(ctx, slide, s);
}

function renderSplit(ctx, slide, s, index, total, C, images) {
    const variant = s.layoutVariant % 3;
    const imageOnRight = s.layout !== 'split_image_left';
    const image = s.imageUrl ? images.get(s.imageUrl) : null;
    const points = pointList(s).slice(0, 4);

    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);

    let textBox;

    if (variant === 2 && image) {
        addImage(ctx, slide, image, 0, 0, SLIDE_W, 2.9, s.title);
        rect(ctx, slide, 0, 2.9, SLIDE_W, 0.06, C.accent);
        textBox = { x: M, y: 3.25, w: CONTENT_W, h: 3.4 };
    } else if (variant === 1 && image) {
        const imgW = 4.6;
        const imgX = imageOnRight ? SLIDE_W - imgW - 0.55 : 0.55;
        addImage(ctx, slide, image, imgX, 0.85, imgW, 5.55, s.title);
        textBox = imageOnRight
            ? { x: M, y: 1.35, w: SLIDE_W - imgW - 1.9, h: 4.6 }
            : { x: 0.55 + imgW + 0.75, y: 1.35, w: SLIDE_W - imgW - 1.9, h: 4.6 };
    } else if (image) {
        const imgW = 5.35;
        const imgX = imageOnRight ? SLIDE_W - imgW : 0;
        addImage(ctx, slide, image, imgX, 0, imgW, SLIDE_H, s.title);
        textBox = { x: imageOnRight ? M : M + imgW, y: 1.15, w: SLIDE_W - imgW - M * 2 + 0.2, h: 5.4 };
    } else {
        textBox = { x: M, y: 1.15, w: CONTENT_W, h: 5.4 };
    }

    if (s.badge) {
        kicker(ctx, slide, s.badge, textBox.x, textBox.y, C);
    }
    const titleY = s.badge ? textBox.y + 0.35 : textBox.y;
    addHeading(ctx, slide, s, { x: textBox.x, y: titleY, w: textBox.w, h: 1.05 }, C, { base: 27, min: 18 });
    const bodyY = titleY + (s.subtitle ? 1.95 : 1.3);
    rect(ctx, slide, textBox.x, bodyY - 0.22, 0.55, 0.045, C.accent);
    addPointsBlock(ctx, slide, points, { x: textBox.x, y: bodyY, w: textBox.w, h: textBox.y + textBox.h - bodyY }, C, {
        headSize: 13.5,
        bodySize: 11.5,
    });
    notes(ctx, slide, s);
}

function renderFullBleed(ctx, slide, s, index, total, C, images) {
    const variant = s.layoutVariant % 3;
    const image = s.imageUrl ? images.get(s.imageUrl) : null;
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (image) {
        addImage(ctx, slide, image, 0, 0, SLIDE_W, SLIDE_H, s.title);
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, '000000', { transparency: variant === 1 ? 18 : 32 });
        if (variant !== 2) {
            rect(ctx, slide, 0, 0, 8.4, SLIDE_H, '000000', { transparency: 24 });
        }
    }
    const textColor = image ? 'FFFFFF' : C.text;
    const muted = image ? 'DDE6EE' : C.muted;
    const boxX = variant === 2 ? M : M + 0.2;
    const boxY = variant === 2 ? SLIDE_H - 3.1 : 2.15;

    if (s.badge) {
        addText(ctx, slide, cleanText(s.badge).toUpperCase(), {
            x: boxX, y: boxY - 0.5, w: 6.4, h: 0.3, size: 10.5, color: C.accent, bold: true, charSpacing: 1.6,
        });
    }
    addText(ctx, slide, clampText(s.title, 100), {
        x: boxX, y: boxY, w: 7.6, h: 1.5,
        size: autoFont(s.title, 34, 22, 52), color: textColor, bold: true, fontFace: ctx.fonts.head, lineSpacing: 0.98,
    });
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 150), {
            x: boxX, y: boxY + 1.6, w: 6.9, h: 0.85, size: 13.5, color: muted,
        });
    }
    notes(ctx, slide, s);
}

function renderCards(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const cards = cardList(s).slice(0, 4);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 1.6, h: 0.95 }, C, { base: 27, min: 19 });

    const top = s.subtitle ? 2.55 : 2.2;
    const available = SLIDE_H - top - 0.85;

    if (variant === 1 && cards.length >= 3) {
        const cols = 2;
        const rows = Math.ceil(cards.length / cols);
        const gap = 0.3;
        const cardW = (CONTENT_W - gap) / cols;
        const cardH = Math.min(1.85, (available - gap * (rows - 1)) / rows);
        cards.forEach((card, i) => {
            const x = M + (i % cols) * (cardW + gap);
            const y = top + Math.floor(i / cols) * (cardH + gap);
            rect(ctx, slide, x, y, cardW, cardH, C.card, { round: true, line: C.border });
            addText(ctx, slide, textOr(card.badge, `0${i + 1}`), {
                x: x + 0.28, y: y + 0.18, w: cardW - 0.56, h: 0.24, size: 9.5, color: C.accent, bold: true, charSpacing: 1.2,
            });
            addText(ctx, slide, clampText(card.title, 54), {
                x: x + 0.28, y: y + 0.46, w: cardW - 0.56, h: 0.4, size: 13.5, color: C.text, bold: true,
            });
            addText(ctx, slide, clampText(card.description, 210), {
                x: x + 0.28, y: y + 0.88, w: cardW - 0.56, h: cardH - 1.0, size: 10.5, color: C.muted,
            });
        });
    } else if (variant === 2) {
        const rowH = Math.min(1.15, (available - 0.22 * (cards.length - 1)) / Math.max(cards.length, 1));
        cards.forEach((card, i) => {
            const y = top + i * (rowH + 0.22);
            rect(ctx, slide, M, y, CONTENT_W, rowH, C.card, { round: true, line: C.border });
            rect(ctx, slide, M, y, 0.09, rowH, C.accent);
            addText(ctx, slide, textOr(card.badge, `0${i + 1}`), {
                x: M + 0.35, y: y + 0.16, w: 2.1, h: 0.3, size: 9.5, color: C.accent, bold: true,
            });
            addText(ctx, slide, clampText(card.title, 46), {
                x: M + 0.35, y: y + 0.44, w: 3.4, h: rowH - 0.55, size: 14, color: C.text, bold: true, valign: 'top',
            });
            addText(ctx, slide, clampText(card.description, 150), {
                x: M + 3.9, y: y + 0.3, w: CONTENT_W - 4.3, h: rowH - 0.5, size: 11.5, color: C.muted, valign: 'middle',
            });
        });
    } else {
        const gap = 0.28;
        const cardW = (CONTENT_W - gap * (cards.length - 1)) / Math.max(cards.length, 1);
        cards.forEach((card, i) => {
            const x = M + i * (cardW + gap);
            const tall = cards.length <= 3;
            const cardH = tall ? available : Math.min(3.1, available);
            rect(ctx, slide, x, top, cardW, cardH, C.card, { round: true, line: C.border });
            rect(ctx, slide, x + 0.3, top + 0.35, 0.42, 0.055, C.accent);
            addText(ctx, slide, textOr(card.badge, `0${i + 1}`), {
                x: x + 0.3, y: top + 0.5, w: cardW - 0.6, h: 0.28, size: 9.5, color: C.accent, bold: true, charSpacing: 1.2,
            });
            addText(ctx, slide, clampText(card.title, 50), {
                x: x + 0.3, y: top + 0.85, w: cardW - 0.6, h: 0.75, size: 14.5, color: C.text, bold: true, fontFace: ctx.fonts.head,
            });
            addText(ctx, slide, clampText(card.description, 220), {
                x: x + 0.3, y: top + 1.68, w: cardW - 0.6, h: cardH - 1.9, size: 11, color: C.muted,
            });
        });
    }
    notes(ctx, slide, s);
}

function textOr(value, fallbackValue) {
    const text = cleanText(value);
    return text || fallbackValue;
}

function renderNumberedList(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const points = pointList(s).slice(0, 5);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2.2, h: 0.95 }, C, { base: 27, min: 19 });
    const top = s.subtitle ? 2.55 : 2.2;

    if (variant === 1 && points.length >= 4) {
        const colW = (CONTENT_W - 0.6) / 2;
        points.forEach((point, i) => {
            const col = i % 2;
            const row = Math.floor(i / 2);
            const x = M + col * (colW + 0.6);
            const y = top + row * 1.6;
            addText(ctx, slide, String(i + 1).padStart(2, '0'), {
                x, y, w: 0.8, h: 0.55, size: 24, color: C.accent, bold: true, fontFace: ctx.fonts.head,
            });
            addText(ctx, slide, clampText(point.headline, 52), {
                x: x + 0.85, y: y + 0.02, w: colW - 0.85, h: 0.45, size: 13.5, color: C.text, bold: true,
            });
            addText(ctx, slide, clampText(point.description, 110), {
                x: x + 0.85, y: y + 0.5, w: colW - 0.85, h: 0.85, size: 11, color: C.muted,
            });
        });
    } else {
        const rowH = Math.min(1.05, (SLIDE_H - top - 0.9) / Math.max(points.length, 1));
        const offset = variant === 2 ? 0.35 : 0;
        points.forEach((point, i) => {
            const y = top + i * rowH;
            addText(ctx, slide, String(i + 1), {
                x: M + offset, y: y + 0.02, w: 0.75, h: rowH - 0.12, size: variant === 2 ? 30 : 22, color: C.accent, bold: true, fontFace: ctx.fonts.head,
            });
            addText(ctx, slide, clampText(point.headline, 68), {
                x: M + 0.95 + offset, y: y, w: CONTENT_W - 1.1 - offset, h: 0.42, size: 13.5, color: C.text, bold: true,
            });
            if (point.description) {
                addText(ctx, slide, clampText(point.description, 220), {
                    x: M + 0.95 + offset, y: y + 0.42, w: CONTENT_W - 1.1 - offset, h: rowH - 0.5, size: 11, color: C.muted,
                });
            }
        });
    }
    notes(ctx, slide, s);
}

function renderTwoColumn(ctx, slide, s, index, total, C) {
    const points = pointList(s).slice(0, 4);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2.4, h: 0.95 }, C, { base: 28, min: 19 });
    const top = s.subtitle ? 2.55 : 2.2;
    const colW = (CONTENT_W - 0.7) / 2;
    points.forEach((point, i) => {
        const x = M + (i % 2) * (colW + 0.7);
        const y = top + Math.floor(i / 2) * 1.9;
        rect(ctx, slide, x, y, colW, 1.65, C.card, { round: true, line: C.border });
        addText(ctx, slide, clampText(point.headline, 46), {
            x: x + 0.3, y: y + 0.22, w: colW - 0.6, h: 0.42, size: 14, color: C.text, bold: true,
        });
        addText(ctx, slide, clampText(point.description, 130), {
            x: x + 0.3, y: y + 0.68, w: colW - 0.6, h: 0.9, size: 11.5, color: C.muted,
        });
    });
    notes(ctx, slide, s);
}

function renderBeforeAfter(ctx, slide, s, index, total, C) {
    const cards = cardList(s).slice(0, 2);
    const variant = s.layoutVariant % 3;
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2, h: 0.95 }, C, { base: 27, min: 19 });

    const top = s.subtitle ? 2.55 : 2.2;
    const labels = ['SEBELUM', 'SESUDAH'];
    if (variant === 1) {
        cards.forEach((card, i) => {
            const y = top + i * 1.85;
            rect(ctx, slide, M, y, CONTENT_W, 1.65, C.card, { round: true, line: C.border });
            rect(ctx, slide, M, y, 0.1, 1.65, i === 0 ? C.muted : C.accent);
            addText(ctx, slide, labels[i] || card.badge || '', {
                x: M + 0.35, y: y + 0.2, w: 2.2, h: 0.25, size: 9.5, color: i === 0 ? C.muted : C.accent, bold: true, charSpacing: 1.4,
            });
            addText(ctx, slide, clampText(card.title, 50), {
                x: M + 2.7, y: y + 0.2, w: 3.4, h: 0.75, size: 14, color: C.text, bold: true,
            });
            addText(ctx, slide, clampText(card.description, 150), {
                x: M + 6.2, y: y + 0.2, w: CONTENT_W - 6.5, h: 1.25, size: 11.5, color: C.muted, valign: 'middle',
            });
        });
    } else {
        const gap = variant === 2 ? 1.0 : 0.4;
        const colW = (CONTENT_W - gap) / 2;
        cards.forEach((card, i) => {
            const x = M + i * (colW + gap);
            rect(ctx, slide, x, top, colW, 3.9, C.card, { round: true, line: i === 1 ? C.accent : C.border, lineWidth: i === 1 ? 1.75 : 1 });
            addText(ctx, slide, labels[i] || '', {
                x: x + 0.35, y: top + 0.28, w: colW - 0.7, h: 0.26, size: 10, color: i === 0 ? C.muted : C.accent, bold: true, charSpacing: 1.4,
            });
            addText(ctx, slide, clampText(card.title, 46), {
                x: x + 0.35, y: top + 0.65, w: colW - 0.7, h: 0.85, size: 16, color: C.text, bold: true, fontFace: ctx.fonts.head,
            });
            addText(ctx, slide, clampText(card.description, 160), {
                x: x + 0.35, y: top + 1.6, w: colW - 0.7, h: 2.0, size: 11.5, color: C.muted,
            });
        });
        if (variant === 2) {
            addText(ctx, slide, '→', {
                x: M + colW + 0.12, y: top + 1.55, w: gap - 0.24, h: 0.7, size: 26, color: C.accent, bold: true, align: 'center',
            });
        }
    }
    notes(ctx, slide, s);
}

function renderImageGrid(ctx, slide, s, index, total, C, images) {
    const list = asArray(s.images)
        .map((img) => (typeof img === 'string' ? { url: img } : img))
        .filter((img) => img?.url)
        .slice(0, 2);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2.2, h: 0.95 }, C, { base: 27, min: 19 });
    const top = s.subtitle ? 2.5 : 2.15;

    list.forEach((img, i) => {
        const entry = images.get(img.url);
        const w = list.length === 2 ? (CONTENT_W - 0.4) / 2 : CONTENT_W;
        const x = M + i * (w + 0.4);
        if (entry) {
            addImage(ctx, slide, entry, x, top, w, 3.3, img.caption || s.title);
        } else {
            rect(ctx, slide, x, top, w, 3.3, C.card, { round: true, line: C.border });
        }
        if (img.caption) {
            addText(ctx, slide, clampText(img.caption, 80), {
                x, y: top + 3.4, w, h: 0.4, size: 10.5, color: C.muted, italic: true,
            });
        }
    });
    notes(ctx, slide, s);
}

function renderStat(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const metric = cleanText(s.keyMetric);
    if (!metric) {
        renderSplit(ctx, slide, { ...s, layoutVariant: 0 }, index, total, C, new Map());
        return;
    }
    const points = pointList(s).slice(0, 3);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);

    if (variant === 1) {
        rect(ctx, slide, 0, 0, SLIDE_W, 0.14, C.accent);
        addText(ctx, slide, clampText(metric, 14), {
            x: M, y: 0.9, w: CONTENT_W, h: 1.9, size: autoFont(metric, 84, 44, 8), color: C.accent, bold: true, align: 'center', fontFace: ctx.fonts.head,
        });
        if (s.metricLabel) {
            addText(ctx, slide, clampText(s.metricLabel, 70), {
                x: M, y: 2.75, w: CONTENT_W, h: 0.45, size: 13, color: C.text, bold: true, align: 'center',
            });
        }
        const colW = (CONTENT_W - 0.6) / Math.max(points.length, 1);
        points.forEach((point, i) => {
            const x = M + i * (colW + 0.3);
            addText(ctx, slide, clampText(point.headline, 44), {
                x, y: 3.6, w: colW, h: 0.5, size: 13, color: C.text, bold: true,
            });
            addText(ctx, slide, clampText(point.description, 110), {
                x, y: 4.15, w: colW, h: 1.4, size: 11, color: C.muted,
            });
        });
    } else {
        const blockOnRight = variant === 2;
        if (blockOnRight) {
            rect(ctx, slide, SLIDE_W - 5.6, 0, 5.6, SLIDE_H, C.accent);
        }
        const metricX = blockOnRight ? SLIDE_W - 5.1 : M;
        const metricW = 4.6;
        addText(ctx, slide, clampText(metric, 14), {
            x: metricX, y: 1.55, w: metricW, h: 1.7,
            size: autoFont(metric, 76, 40, 8), color: blockOnRight ? C.onAccent : C.accent, bold: true, fontFace: ctx.fonts.head,
        });
        if (s.metricLabel) {
            addText(ctx, slide, clampText(s.metricLabel, 70), {
                x: metricX, y: 3.35, w: metricW, h: 0.55,
                size: 12.5, color: blockOnRight ? C.onAccent : C.text, bold: true,
            });
        }
        const textX = blockOnRight ? M : M + 5.4;
        const textW = blockOnRight ? SLIDE_W - 6.2 - M : SLIDE_W - textX - M;
        if (s.badge) {
            kicker(ctx, slide, s.badge, textX, 1.15, blockOnRight ? { ...C, accent: C.accent } : C);
        }
        addText(ctx, slide, clampText(s.title, 110), {
            x: textX, y: 1.55, w: textW, h: 1.2,
            size: autoFont(s.title, 25, 17, 54), color: C.text, bold: true, fontFace: ctx.fonts.head,
        });
        addPointsBlock(ctx, slide, points, { x: textX, y: 2.85, w: textW, h: 3.3 }, C, { headSize: 12.5, bodySize: 10.5 });
    }
    notes(ctx, slide, s);
}

function renderStatOverlay(ctx, slide, s, index, total, C, images) {
    const image = s.imageUrl ? images.get(s.imageUrl) : null;
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (image) {
        addImage(ctx, slide, image, 0, 0, SLIDE_W, SLIDE_H, s.title);
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, '000000', { transparency: 30 });
        rect(ctx, slide, 0, SLIDE_H - 4.4, SLIDE_W, 4.4, '000000', { transparency: 18 });
    }
    const color = image ? 'FFFFFF' : C.text;
    addText(ctx, slide, clampText(s.keyMetric, 14), {
        x: M, y: 2.1, w: 6.4, h: 1.9,
        size: autoFont(s.keyMetric, 82, 42, 8), color: C.accent, bold: true, fontFace: ctx.fonts.head,
    });
    if (s.metricLabel) {
        addText(ctx, slide, clampText(s.metricLabel, 70), {
            x: M, y: 3.95, w: 6.2, h: 0.5, size: 13, color, bold: true,
        });
    }
    addText(ctx, slide, clampText(s.title, 110), {
        x: M, y: 4.55, w: CONTENT_W - 1.2, h: 1.1, size: autoFont(s.title, 24, 16, 60), color, bold: true, fontFace: ctx.fonts.head,
    });
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 150), {
            x: M, y: 5.65, w: CONTENT_W - 2.4, h: 0.7, size: 12, color: image ? 'DDE6EE' : C.muted,
        });
    }
    notes(ctx, slide, s);
}

function renderQuote(ctx, slide, s, index, total, C, images) {
    const variant = s.layoutVariant % 3;
    const image = s.imageUrl ? images.get(s.imageUrl) : null;
    const quote = cleanText(s.quote || s.pullQuote || s.title);
    const attribution = cleanText(s.quoteAuthor || s.attribution || s.subtitle || '');

    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (image) {
        addImage(ctx, slide, image, 0, 0, SLIDE_W, SLIDE_H, quote);
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, '000000', { transparency: 38 });
    }
    const color = image ? 'FFFFFF' : C.text;
    const boxX = variant === 1 ? M : variant === 2 ? 3.4 : 1.9;
    const boxW = SLIDE_W - boxX - (variant === 1 ? M : 2.2);

    addText(ctx, slide, '“', {
        x: boxX - 0.15, y: 1.25, w: 1.2, h: 1.0, size: 72, color: C.accent, bold: true, fontFace: ctx.fonts.head,
    });
    addText(ctx, slide, clampText(quote, 190), {
        x: boxX, y: 2.15, w: boxW, h: 2.7,
        size: autoFont(quote, 32, 18, 90), color, italic: true, fontFace: ctx.fonts.head, lineSpacing: 1.1,
    });
    if (attribution) {
        rect(ctx, slide, boxX, 5.15, 0.6, 0.045, C.accent);
        addText(ctx, slide, clampText(attribution, 90), {
            x: boxX + 0.75, y: 5.0, w: boxW - 0.9, h: 0.4, size: 11.5, color: image ? 'DDE6EE' : C.muted, bold: true,
        });
    }
    notes(ctx, slide, s);
}

function renderTimeline(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const steps = asArray(s.steps);
    const items = (steps.length >= 2 ? steps : pointList(s)).slice(0, 5).map((step, i) => ({
        title: step.title || step.headline || step.label || `Tahap ${i + 1}`,
        description: step.description || step.detail || '',
    }));
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2.2, h: 0.95 }, C, { base: 27, min: 19 });

    if (variant === 1) {
        const top = s.subtitle ? 2.5 : 2.15;
        rect(ctx, slide, M + 0.22, top, 0.03, Math.min(3.9, items.length * 1.1), C.border);
        items.forEach((item, i) => {
            const y = top + i * 1.1;
            rect(ctx, slide, M + 0.12, y + 0.12, 0.24, 0.24, C.accent, { round: true, radius: 0.5 });
            addText(ctx, slide, clampText(item.title, 50), {
                x: M + 0.65, y: y + 0.02, w: 4.2, h: 0.42, size: 13, color: C.text, bold: true,
            });
            addText(ctx, slide, clampText(item.description, 150), {
                x: M + 5.0, y: y + 0.02, w: CONTENT_W - 5.0, h: 0.8, size: 11, color: C.muted,
            });
        });
    } else {
        const top = s.subtitle ? 2.5 : 2.2;
        const count = Math.max(items.length, 1);
        const stepW = (CONTENT_W - 0.3 * (count - 1)) / count;
        rect(ctx, slide, M, top + 0.95, CONTENT_W, 0.035, C.border);
        items.forEach((item, i) => {
            const x = M + i * (stepW + 0.3);
            const isUp = variant === 2 ? i % 2 === 0 : false;
            const nodeY = top + 0.95;
            rect(ctx, slide, x + 0.1, nodeY - 0.1, 0.24, 0.24, C.accent, { round: true, radius: 0.5 });
            addText(ctx, slide, String(i + 1).padStart(2, '0'), {
                x, y: isUp ? nodeY - 1.85 : nodeY + 0.4, w: stepW, h: 0.3, size: 10, color: C.accent, bold: true,
            });
            addText(ctx, slide, clampText(item.title, 46), {
                x, y: isUp ? nodeY - 1.5 : nodeY + 0.72, w: stepW, h: 0.6, size: 12.5, color: C.text, bold: true,
            });
            addText(ctx, slide, clampText(item.description, 100), {
                x, y: isUp ? nodeY - 0.9 : nodeY + 1.35, w: stepW, h: 0.85, size: 10, color: C.muted,
            });
        });
    }
    notes(ctx, slide, s);
}

function renderTable(ctx, slide, s, index, total, C) {
    const table = s.table || {};
    const headers = asArray(table.headers).map((h) => cleanText(h)).slice(0, 4);
    const rows = asArray(table.rows).slice(0, 6);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2, h: 0.9 }, C, { base: 26, min: 18 });

    if (!headers.length || !rows.length) {
        renderPointsFallback(ctx, slide, s, C, 2.2);
        notes(ctx, slide, s);
        return;
    }

    const top = s.subtitle ? 2.42 : 2.12;
    const tableRows = [
        headers.map((h) => ({
            text: h,
            options: { bold: true, color: C.onAccent, fill: { color: C.accent }, fontSize: 11 },
        })),
        ...rows.map((row, rowIndex) => asArray(row).slice(0, headers.length).map((cell) => ({
            text: clampText(cell, 70),
            options: {
                color: C.text,
                fontSize: 10.5,
                fill: { color: rowIndex % 2 === 0 ? C.card : C.bg },
            },
        }))),
    ];

    slide.addTable(tableRows, {
        x: M, y: top, w: CONTENT_W,
        border: { type: 'solid', color: C.border, pt: 0.75 },
        fontFace: ctx.fonts.body,
        valign: 'middle',
        margin: 0.09,
        autoPage: false,
        rowH: Math.min(0.52, (SLIDE_H - top - 0.9) / tableRows.length),
    });
    notes(ctx, slide, s);
}

function renderChart(ctx, slide, s, index, total, C) {
    const variant = s.layoutVariant % 3;
    const chart = s.chart || {};
    const labels = asArray(chart.labels).map((l) => cleanText(l));
    const values = asArray(chart.values).map((v) => Number(v)).filter((v) => Number.isFinite(v));
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    if (s.badge) {
        kicker(ctx, slide, s.badge, M, 0.68, C);
    }
    addHeading(ctx, slide, s, { x: M, y: 1.0, w: CONTENT_W - 2, h: 0.9 }, C, { base: 26, min: 18 });

    if (labels.length < 2 || values.length < 2) {
        renderPointsFallback(ctx, slide, s, C, 2.2);
        notes(ctx, slide, s);
        return;
    }

    const count = Math.min(labels.length, values.length, 7);
    const top = s.subtitle ? 2.42 : 2.1;
    const chartW = variant === 1 ? CONTENT_W : 8.3;
    const chartX = variant === 2 ? SLIDE_W - M - chartW : M;

    slide.addChart(ctx.pres.ChartType.bar, [{
        name: cleanText(chart.title || s.title).slice(0, 40),
        labels: labels.slice(0, count),
        values: values.slice(0, count),
    }], {
        x: chartX, y: top, w: chartW, h: SLIDE_H - top - 0.95,
        barDir: 'col',
        chartColors: [C.accent],
        showValue: true,
        dataLabelColor: C.text,
        dataLabelFontSize: 9,
        catAxisLabelColor: C.muted,
        catAxisLabelFontSize: 9.5,
        valAxisLabelColor: C.muted,
        valAxisLabelFontSize: 9,
        valGridLine: { style: 'none' },
        catGridLine: { style: 'none' },
        catAxisLineShow: false,
        valAxisLineShow: false,
        showLegend: false,
        showTitle: false,
        barGapWidthPct: 45,
    });

    if (variant !== 1) {
        const noteX = variant === 2 ? M : M + chartW + 0.5;
        const noteW = variant === 2 ? SLIDE_W - chartW - M * 2 : CONTENT_W - chartW - 0.5;
        const points = pointList(s).slice(0, 3);
        if (points.length) {
            addPointsBlock(ctx, slide, points, { x: noteX, y: top + 0.2, w: noteW, h: 3.6 }, C, { headSize: 12, bodySize: 10.5 });
        }
    }
    if (chart.unit) {
        addText(ctx, slide, `Satuan: ${cleanText(chart.unit)}`, {
            x: M, y: SLIDE_H - 0.95, w: 6, h: 0.24, size: 8.5, color: C.muted, trackMin: false,
        });
    }
    notes(ctx, slide, s);
}

function renderPointsFallback(ctx, slide, s, C, top) {
    const points = pointList(s).slice(0, 4);
    if (points.length) {
        addPointsBlock(ctx, slide, points, { x: M, y: top, w: CONTENT_W - 1.4, h: SLIDE_H - top - 1.0 }, C, {
            headSize: 13.5,
            bodySize: 11.5,
        });
    } else {
        addText(ctx, slide, clampText(s.subtitle || s.title, 200), {
            x: M, y: top, w: CONTENT_W - 1.4, h: 3.2, size: 14, color: C.muted,
        });
    }
}

function renderSources(ctx, slide, s, index, total, C) {
    const sources = asArray(s.sources).slice(0, 9);
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    rect(ctx, slide, 0, 0, SLIDE_W, 0.14, C.accent);
    addText(ctx, slide, 'Sumber & Rujukan', {
        x: M, y: 0.75, w: CONTENT_W, h: 0.8, size: 28, color: C.text, bold: true, fontFace: ctx.fonts.head,
    });
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 140), {
            x: M, y: 1.55, w: CONTENT_W - 1.5, h: 0.4, size: 11.5, color: C.muted,
        });
    }
    const top = 2.15;
    const rows = Math.max(sources.length, 1);
    const rowH = Math.min(0.62, (SLIDE_H - top - 0.85) / rows);
    sources.forEach((source, i) => {
        const y = top + i * rowH;
        addText(ctx, slide, `[${i + 1}]`, {
            x: M, y, w: 0.55, h: rowH - 0.1, size: 10, color: C.accent, bold: true, valign: 'middle',
        });
        addText(ctx, slide, clampText(source.title || source.url, 100), {
            x: M + 0.6, y: y + 0.02, w: 7.2, h: rowH - 0.12, size: 10.5, color: C.text, valign: 'middle',
        });
        if (source.url) {
            addText(ctx, slide, clampText(source.url, 70), {
                x: M + 7.9, y: y + 0.02, w: SLIDE_W - M * 2 - 7.9, h: rowH - 0.12, size: 9, color: C.muted, valign: 'middle',
            });
        }
    });
    notes(ctx, slide, s);
}

function renderConclusion(ctx, slide, s, index, total, C, images) {
    const variant = s.layoutVariant % 3;
    const points = pointList(s).slice(0, 3);
    const image = s.imageUrl ? images.get(s.imageUrl) : null;
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, variant === 2 ? C.card : C.bg);

    if (variant === 1 && image) {
        addImage(ctx, slide, image, 0, 0, SLIDE_W, SLIDE_H, s.title);
        rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, '000000', { transparency: 45 });
    }

    if (variant !== 1) {
        rect(ctx, slide, 0, 0, 0.18, SLIDE_H, C.accent);
    }
    const color = variant === 1 ? 'FFFFFF' : C.text;
    if (s.badge) {
        addText(ctx, slide, cleanText(s.badge).toUpperCase(), {
            x: M + 0.4, y: 1.1, w: 6.4, h: 0.3, size: 10.5, color: C.accent, bold: true, charSpacing: 1.6,
        });
    }
    addText(ctx, slide, clampText(s.title, 120), {
        x: M + 0.4, y: 1.5, w: CONTENT_W - 2.4, h: 1.45,
        size: autoFont(s.title, 32, 20, 60), color, bold: true, fontFace: ctx.fonts.head, lineSpacing: 1.0,
    });
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 150), {
            x: M + 0.4, y: 3.0, w: CONTENT_W - 2.6, h: 0.55, size: 12.5, color: variant === 1 ? 'DDE6EE' : C.muted,
        });
    }
    addPointsBlock(ctx, slide, points, { x: M + 0.4, y: 3.75, w: CONTENT_W - 2.7, h: 2.4 }, C, {
        headSize: 12.5,
        bodySize: 10.5,
    });
    notes(ctx, slide, s);
}

function renderClosing(ctx, slide, s, index, total, C) {
    const image = null;
    void image;
    rect(ctx, slide, 0, 0, SLIDE_W, SLIDE_H, C.bg);
    rect(ctx, slide, 0, 0, SLIDE_W, 0.16, C.accent);
    addText(ctx, slide, clampText(s.title || ctx.deck.deckTitle, 110), {
        x: 1.6, y: 2.65, w: SLIDE_W - 3.2, h: 1.4,
        size: autoFont(s.title, 36, 22, 60), color: C.text, bold: true, fontFace: ctx.fonts.head, align: 'center',
    });
    if (s.subtitle) {
        addText(ctx, slide, clampText(s.subtitle, 150), {
            x: 2.4, y: 4.2, w: SLIDE_W - 4.8, h: 0.7, size: 13, color: C.muted, align: 'center',
        });
    }
    notes(ctx, slide, s);
}

function renderBulletList(ctx, slide, s, index, total, C) {
    renderNumberedList(ctx, slide, s, index, total, C);
}

/* ────────────────────────────── dispatcher ────────────────────────────── */

function renderSlide(ctx, pres, s, index, total, images) {
    const slide = pres.addSlide();
    const C = getSlideColors(index, s.layout, total, ctx.themeKey);

    switch (s.layout) {
        case 'title':
            renderTitle(ctx, slide, s, index, total, C, images);
            break;
        case 'title_statement':
            renderTitleStatement(ctx, slide, s, index, total, C);
            break;
        case 'agenda':
            renderAgenda(ctx, slide, s, index, total, C);
            break;
        case 'section_divider':
            renderSectionDivider(ctx, slide, s, index, total, C);
            break;
        case 'split_image_left':
        case 'split_image_right':
            renderSplit(ctx, slide, s, index, total, C, images);
            break;
        case 'full_bleed_image':
            renderFullBleed(ctx, slide, s, index, total, C, images);
            break;
        case 'card_grid_3':
            renderCards(ctx, slide, s, index, total, C);
            break;
        case 'numbered_list':
        case 'bullet_list':
            renderBulletList(ctx, slide, s, index, total, C);
            break;
        case 'two_column':
            renderTwoColumn(ctx, slide, s, index, total, C);
            break;
        case 'before_after':
            renderBeforeAfter(ctx, slide, s, index, total, C);
            break;
        case 'image_grid_2':
            renderImageGrid(ctx, slide, s, index, total, C, images);
            break;
        case 'stat_highlight':
            renderStat(ctx, slide, s, index, total, C);
            break;
        case 'stat_overlay_image':
            renderStatOverlay(ctx, slide, s, index, total, C, images);
            break;
        case 'quote_full_bleed':
            renderQuote(ctx, slide, s, index, total, C, images);
            break;
        case 'timeline_steps':
            renderTimeline(ctx, slide, s, index, total, C);
            break;
        case 'table_compare':
            renderTable(ctx, slide, s, index, total, C);
            break;
        case 'chart_bar':
            renderChart(ctx, slide, s, index, total, C);
            break;
        case 'sources':
            renderSources(ctx, slide, s, index, total, C);
            break;
        case 'closing_cta':
            renderClosing(ctx, slide, s, index, total, C);
            break;
        case 'conclusion':
            renderConclusion(ctx, slide, s, index, total, C, images);
            break;
        default:
            renderSplit(ctx, slide, { ...s, layoutVariant: 0 }, index, total, C, images);
            break;
    }

    chrome(ctx, slide, s, index, total, C);
}

/**
 * @param {object} deckData
 * @param {string|null} themeOverride
 * @returns {Promise<{buffer: Buffer, stats: object}>}
 */
export async function generatePptxFile(deckData, themeOverride = null) {
    const deck = deckData && typeof deckData === 'object' ? deckData : {};
    let slides = asArray(deck.slides);

    if (!slides.length) {
        throw new Error('Deck tidak memiliki slide untuk dirender.');
    }

    if (slides.some((s) => !s.layout)) {
        slides = planDeckLayouts(slides, {
            seed: deck.seed || deck.deckId || deck.deckTitle || 'flyptx',
            sources: deck.sources,
        });
    }

    const themeKey = THEMES[themeOverride] ? themeOverride : (THEMES[deck.theme] ? deck.theme : 'dark');
    const stats = {
        imagesRequested: 0,
        imagesFailed: 0,
        imageErrors: [],
        minFont: 99,
        slides: slides.length,
        fileSize: 0,
        overflowRisk: 0,
    };

    const pres = new pptxgen();
    pres.defineLayout({ name: 'FLYPTX_16X9', width: SLIDE_W, height: SLIDE_H });
    pres.layout = 'FLYPTX_16X9';
    pres.author = 'FlyPtx';
    pres.company = 'FlyPtx';
    pres.subject = cleanText(deck.deckTitle || '').slice(0, 120);
    pres.title = cleanText(deck.deckTitle || 'Presentasi FlyPtx').slice(0, 120);

    const ctx = createContext(pres, { ...deck, slides }, themeKey, stats);
    const images = await prepareDeckImages(slides, stats);

    slides.forEach((s, index) => {
        renderSlide(ctx, pres, s, index, slides.length, images);
    });

    const buffer = await pres.write({ outputType: 'nodebuffer' });
    stats.fileSize = buffer.length;
    stats.overflowRisk = stats.minFont < 9 ? 1 : 0;
    return { buffer, stats };
}

export function listThemes() {
    return Object.keys(THEMES);
}
