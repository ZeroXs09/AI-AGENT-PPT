import crypto from 'crypto';

/**
 * Menyimpan dokumen yang diunggah pengguna selama proses generate berlangsung.
 * Isi asli (buffer + teks ekstraksi) dipakai apa adanya oleh Gemini, bukan diringkas.
 */

export const UPLOAD_TTL_MS = 30 * 60 * 1000;
const MAX_UPLOADS = 12;
const MAX_STORED_BYTES = 120 * 1024 * 1024;

const uploads = new Map();

function totalBytes() {
    let total = 0;
    for (const entry of uploads.values()) {
        total += entry.buffer ? entry.buffer.length : 0;
    }
    return total;
}

export function pruneUploads(now = Date.now(), ttlMs = UPLOAD_TTL_MS) {
    for (const [uploadId, entry] of uploads) {
        if (now - entry.createdAt > ttlMs) {
            uploads.delete(uploadId);
        }
    }
    while (uploads.size > MAX_UPLOADS || totalBytes() > MAX_STORED_BYTES) {
        const oldest = uploads.keys().next();
        if (oldest.done) {
            break;
        }
        uploads.delete(oldest.value);
    }
}

/**
 * @param {{filename: string, mimeType: string, buffer: Buffer|null, extractedText: string, originUrl?: string}} input
 * @returns {{uploadId: string, filename: string, mimeType: string, charCount: number, wordCount: number, preview: string, expiresAt: number, originUrl: string|null}}
 */
export function saveUpload({ filename, mimeType, buffer, extractedText, originUrl = null }) {
    pruneUploads();
    const uploadId = `doc_${Date.now().toString(36)}_${crypto.randomBytes(5).toString('hex')}`;
    const text = String(extractedText || '');
    const entry = {
        uploadId,
        filename: String(filename || 'dokumen'),
        mimeType: String(mimeType || 'application/octet-stream'),
        buffer: buffer || null,
        extractedText: text,
        originUrl,
        createdAt: Date.now(),
    };
    uploads.set(uploadId, entry);
    return publicView(entry);
}

export function getUpload(uploadId) {
    if (!uploadId || typeof uploadId !== 'string') {
        return null;
    }
    pruneUploads();
    return uploads.get(uploadId) || null;
}

export function publicView(entry) {
    const text = entry.extractedText || '';
    return {
        uploadId: entry.uploadId,
        filename: entry.filename,
        mimeType: entry.mimeType,
        charCount: text.length,
        wordCount: text ? text.split(/\s+/).filter(Boolean).length : 0,
        preview: excerpt(entry, 420),
        expiresAt: entry.createdAt + UPLOAD_TTL_MS,
        originUrl: entry.originUrl,
    };
}

/**
 * Potongan teks dokumen untuk fallback, pratinjau, dan konteks tambahan.
 */
export function excerpt(entry, maxChars = 6000) {
    const text = String(entry?.extractedText || '').replace(/\s+/g, ' ').trim();
    if (text.length <= maxChars) {
        return text;
    }
    const cut = text.slice(0, maxChars);
    const lastSpace = cut.lastIndexOf(' ');
    return `${(lastSpace > maxChars * 0.7 ? cut.slice(0, lastSpace) : cut).trim()}…`;
}

export function storeSize() {
    return uploads.size;
}
