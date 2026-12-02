/**
 * Stock Photo Service for FlyPtx AI Agent
 * Supports Pexels API, Pixabay API, and a category-matched curated fallback.
 * Guarantees unique, contextually relevant photos across all slides in a deck.
 */

const QUERY_CACHE = new Map();
const QUERY_CACHE_TTL_MS = 10 * 60 * 1000;

// Kamus translasi kata kunci visual Indonesia -> Inggris agar pencarian Pexels/Pixabay akurat
const ID_TO_EN_VISUAL_MAP = {
    hutan: 'rainforest forest trees',
    amazon: 'amazon rainforest jungle',
    rimba: 'jungle tropical forest',
    alam: 'nature landscape wilderness',
    lingkungan: 'environment ecology nature',
    ekosistem: 'ecosystem nature biodiversity',
    satwa: 'wildlife animals nature',
    hewan: 'wildlife animal nature',
    burung: 'tropical bird wildlife',
    sungai: 'river water landscape',
    laut: 'ocean sea underwater',
    samudra: 'ocean sea waves',
    pantai: 'beach coast ocean',
    terumbu: 'coral reef underwater',
    gunung: 'mountain peak landscape',
    iklim: 'climate earth atmosphere',
    pemanasan: 'global warming climate',
    sampah: 'recycling waste environment',
    plastik: 'plastic pollution recycling',
    sirkular: 'circular economy sustainability',
    energi: 'renewable energy solar wind',
    surya: 'solar panel renewable energy',
    listrik: 'electricity power grid',
    pertanian: 'agriculture farming crops',
    pangan: 'food agriculture harvest',
    kopi: 'coffee beans cafe barista',
    kesehatan: 'healthcare medical doctor',
    medis: 'medical hospital healthcare',
    dokter: 'doctor hospital medical',
    rumah: 'architecture building modern',
    pendidikan: 'education students classroom',
    sekolah: 'school classroom students',
    kampus: 'university campus students',
    mahasiswa: 'university students learning',
    teknologi: 'technology digital innovation',
     kecerdasan: 'artificial intelligence technology',
    buatan: 'artificial intelligence futuristic',
    data: 'data analytics dashboard',
    keamanan: 'cybersecurity digital security',
    bisnis: 'business corporate office',
    ekonomi: 'economy finance market',
    keuangan: 'finance investment banking',
    pemasaran: 'marketing strategy creative',
    produk: 'product design studio',
    desain: 'creative design studio',
    kreatif: 'creative studio workspace',
    kota: 'modern city urban architecture',
    transportasi: 'transportation transit infrastructure',
    sejarah: 'history heritage architecture',
    budaya: 'culture heritage traditional',
    nusantara: 'indonesia archipelago landscape',
    indonesia: 'indonesia tropical landscape',
    kalimantan: 'borneo rainforest jungle trees',
    borneo: 'borneo rainforest jungle trees',
    sumatra: 'tropical rainforest jungle mountains',
    papua: 'tropical jungle mountains nature',
    kebakaran: 'forest fire smoke wildfire',
    deforestasi: 'deforestation logging forest aerial',
    penghijauan: 'reforestation planting trees forest',
    konservasi: 'forest conservation wildlife nature',
    orangutan: 'orangutan borneo rainforest wildlife',
    sawit: 'palm oil plantation aerial',
    tambang: 'mining quarry industrial landscape',
    batubara: 'coal mining industrial landscape',
};

// Kata abstrak / meta yang sering menghasilkan foto melenceng (portrait/model/abstrak) di stock photo API
const STOP_WORDS = new Set([
    'presentasi', 'tentang', 'mengenai', 'berdasarkan', 'dokumen', 'materi',
    'topik', 'poin', 'kunci', 'penting', 'slide', 'analisis', 'strategis',
    'strategi', 'kerangka', 'kerja', 'pengenalan', 'studi', 'kasus', 'makalah',
    'laporan', 'proposal', 'pondasi', 'dinamika', 'tiga', 'pilar', 'tantangan',
    'mengukur', 'urgensi', 'langkah', 'menuju', 'solusi', 'berkelanjutan',
    'komitmen', 'bersama', 'masa', 'depan', 'warisan', 'generasi', 'refleksi',
    'dalam', 'angka', 'dan', 'atau', 'yang', 'untuk', 'pada', 'dari', 'dengan',
    'oleh', 'sebagai', 'menjadi', 'tidak', 'ada', 'ini', 'itu', 'lebih',
    'presentation', 'about', 'overview', 'introduction', 'executive', 'briefing',
    'professional', 'framework', 'foundational', 'principles', 'dimensions',
    'quantifying', 'impact', 'decisive', 'action', 'pillars', 'cinematic',
    'photo', 'photography', 'high', 'resolution', '8k', 'shot', 'view', 'wide',
    'overhead', 'realistic', 'ultra', 'style', 'documentary', 'dramatic', 'lighting',
    'future', 'commitment', 'shared', 'vision', 'reflection', 'legacy', 'generation',
    'success', 'synergy', 'excellence', 'quality', 'concept', 'abstract', 'idea',
    'summary', 'conclusion', 'closing', 'agenda', 'question', 'discussion',
]);

// Variasi sudut visual netral per nomor slide, dipakai hanya bila kata kunci kosong
const SLIDE_VISUAL_ANGLES = [
    'modern workspace',
    'team collaboration',
    'city skyline',
    'data analysis',
    'meeting room',
    'strategy planning',
    'industrial detail',
    'natural landscape',
];

/**
 * Searches for a professional stock photo using Pexels, Pixabay, or reliable CDN fallback.
 * @param {string} searchPrompt - Topic or English keywords for image search
 * @param {Object} options - { pexelsKey, pixabayKey, slideIndex, usedUrls, topicPrompt }
 * @returns {Promise<string>} - Direct URL of high-resolution image
 */
export async function getStockPhotoUrl(searchPrompt = '', options = {}) {
    const pexelsKey = options.pexelsKey || process.env.PEXELS_API_KEY;
    const pixabayKey = options.pixabayKey || process.env.PIXABAY_API_KEY;
    const slideIndex = Number.isInteger(options.slideIndex) ? options.slideIndex : 0;
    const usedUrls = options.usedUrls instanceof Set ? options.usedUrls : new Set();

    // Bersihkan & terjemahkan kata kunci pencarian
    const cleanQuery = extractKeywords(searchPrompt, slideIndex, options.topicPrompt || '');
    const queryKey = `${cleanQuery}|${slideIndex}`;
    const cached = QUERY_CACHE.get(queryKey);
    if (cached && Date.now() - cached.at < QUERY_CACHE_TTL_MS) {
        return cached.url;
    }

    // 1. Try Pexels API if key is available
    if (pexelsKey && pexelsKey.trim().length > 5) {
        try {
            const pexelsUrl = await fetchPexelsPhoto(cleanQuery, pexelsKey.trim(), slideIndex, usedUrls);
            if (pexelsUrl) {
                console.log(`[ImageService] Pexels photo [slide ${slideIndex + 1}] found for: "${cleanQuery}"`);
                const finalUrl = compressedUrl(pexelsUrl);
                QUERY_CACHE.set(queryKey, { url: finalUrl, at: Date.now() });
                return finalUrl;
            }
        } catch (err) {
            console.warn('[ImageService] Pexels API error:', err.message);
        }
    }

    // 2. Try Pixabay API if key is available
    if (pixabayKey && pixabayKey.trim().length > 5) {
        try {
            const pixabayUrl = await fetchPixabayPhoto(cleanQuery, pixabayKey.trim(), slideIndex, usedUrls);
            if (pixabayUrl) {
                console.log(`[ImageService] Pixabay photo [slide ${slideIndex + 1}] found for: "${cleanQuery}"`);
                const finalUrl = compressedUrl(pixabayUrl);
                QUERY_CACHE.set(queryKey, { url: finalUrl, at: Date.now() });
                return finalUrl;
            }
        } catch (err) {
            console.warn('[ImageService] Pixabay API error:', err.message);
        }
    }

    // 3. Curated pool based on the topic category (deterministic, relevant)
    return compressedUrl(getCuratedStockPhoto(cleanQuery, slideIndex, usedUrls));
}

/**
 * Pilih item unik dari daftar hasil foto yang belum pernah dipakai di slide lain
 */
function pickUniqueItem(items, getUrl, getId, slideIndex, usedUrls) {
    if (!Array.isArray(items) || items.length === 0) return null;

    // Mulai dari offset slideIndex agar tiap slide langsung mengambil kandidat berbeda
    const total = items.length;
    for (let offset = 0; offset < total; offset++) {
        const item = items[(slideIndex + offset) % total];
        const url = getUrl(item);
        const id = getId ? getId(item) : url;
        if (!url) continue;
        if (!usedUrls.has(url) && (!id || !usedUrls.has(`id:${id}`))) {
            usedUrls.add(url);
            if (id) usedUrls.add(`id:${id}`);
            return url;
        }
    }

    // Jika semua sudah terpakai, ambil berdasarkan slideIndex
    const fallbackItem = items[slideIndex % total];
    const fallbackUrl = getUrl(fallbackItem);
    if (fallbackUrl) usedUrls.add(fallbackUrl);
    return fallbackUrl || null;
}

/**
 * Filter dan urutkan kandidat foto berdasarkan relevansi alt/tags terhadap query,
 * serta tolak foto portrait/model close-up jika query tidak meminta orang/wajah.
 */
const PORTRAIT_NOISE_RE = /\b(woman|girl|female|lady|man|boy|face|portrait|closeup|close-up|makeup|lipstick|lips|eyelashes|eyebrow|selfie|fashion|model|glamour|bikini|lingerie|hairstyle|beauty)\b/i;
const HUMAN_QUERY_RE = /\b(person|people|team|meeting|doctor|nurse|student|students|worker|workers|farmer|farmers|community|crowd|speaker|audience|family|child|children|human|man|woman|portrait|collaborat)\b/i;

function rankAndFilterPhotos(items, getText, query) {
    if (!Array.isArray(items) || items.length === 0) return [];
    const wantsHuman = HUMAN_QUERY_RE.test(query);
    const queryWords = String(query || '').toLowerCase().split(/\s+/).filter(w => w.length > 2);

    const filtered = wantsHuman
        ? items
        : items.filter(item => !PORTRAIT_NOISE_RE.test(getText(item) || ''));

    const pool = filtered.length >= 2 ? filtered : items;

    return [...pool].sort((a, b) => {
        const textA = (getText(a) || '').toLowerCase();
        const textB = (getText(b) || '').toLowerCase();
        let scoreA = 0;
        let scoreB = 0;
        for (const w of queryWords) {
            if (textA.includes(w)) scoreA += 1;
            if (textB.includes(w)) scoreB += 1;
        }
        return scoreB - scoreA;
    });
}

/**
 * Pexels API Fetcher (per_page=20 + filter relevansi + deduplikasi antar-slide)
 */
async function fetchPexelsPhoto(query, apiKey, slideIndex = 0, usedUrls = new Set()) {
    const queriesToTry = buildFallbackQueries(query);

    for (const q of queriesToTry) {
        const url = `https://api.pexels.com/v1/search?query=${encodeURIComponent(q)}&per_page=20&orientation=landscape`;
        const res = await fetch(url, {
            headers: { Authorization: apiKey },
            signal: AbortSignal.timeout(6000)
        });

        if (!res.ok) {
            throw new Error(`Pexels HTTP ${res.status}`);
        }

        const data = await res.json();
        if (data.photos && data.photos.length > 0) {
            const ranked = rankAndFilterPhotos(data.photos, p => p.alt || '', q);
            const chosen = pickUniqueItem(
                ranked,
                p => p.src?.large2x || p.src?.large || p.src?.medium,
                p => p.id,
                slideIndex,
                usedUrls
            );
            if (chosen) return chosen;
        }
    }
    return null;
}

/**
 * Pixabay API Fetcher (per_page=20 + filter relevan + deduplikasi antar-slide)
 */
async function fetchPixabayPhoto(query, apiKey, slideIndex = 0, usedUrls = new Set()) {
    const queriesToTry = buildFallbackQueries(query);
    const isForestTopic = /\b(rainforest|forest|jungle|amazon|borneo|trees|nature)\b/i.test(query);
    const wantsBirdOrAnimal = /\b(bird|parrot|macaw|wildlife|animal|fauna|orangutan)\b/i.test(query);

    for (const q of queriesToTry) {
        const url = `https://pixabay.com/api/?key=${encodeURIComponent(apiKey)}&q=${encodeURIComponent(q)}&image_type=photo&orientation=horizontal&per_page=20&safesearch=true`;
        const res = await fetch(url, {
            signal: AbortSignal.timeout(6000)
        });

        if (!res.ok) {
            throw new Error(`Pixabay HTTP ${res.status}`);
        }

        const data = await res.json();
        let hits = Array.isArray(data.hits) ? data.hits : [];

        if (isForestTopic && !wantsBirdOrAnimal && hits.length > 2) {
            const landscapeHits = hits.filter(h => !/\b(parrot|macaw|parakeet|cockatoo|bird head|beak)\b/i.test(h.tags || ''));
            if (landscapeHits.length >= 2) {
                hits = landscapeHits;
            }
        }

        if (hits.length === 0) continue;

        hits = rankAndFilterPhotos(hits, h => h.tags || '', q);

        const chosen = pickUniqueItem(
            hits,
            h => h.largeImageURL || h.webformatURL,
            h => h.id,
            slideIndex,
            usedUrls
        );
        if (chosen) return chosen;
    }
    return null;
}

/**
 * Buat daftar query dari spesifik (4 kata) ke lebih umum (2-3 kata inti)
 * agar jika query 4 kata terlalu sempit di Pixabay/Pexels, otomatis dapat banyak pilihan foto.
 */
function buildFallbackQueries(query) {
    const words = String(query || '').trim().split(/\s+/).filter(Boolean);
    if (words.length === 0) return ['business presentation'];

    const list = [words.slice(0, 4).join(' ')];
    if (words.length > 3) {
        list.push(words.slice(0, 3).join(' '));
    }
    if (words.length > 2) {
        list.push(words.slice(0, 2).join(' '));
    }
    return [...new Set(list)];
}

/**
 * High-resolution photo pools per category. Dipakai hanya bila Pexels/Pixabay
 * tidak tersedia; pemilihan memakai kategori paling relevan dari kata kunci.
 */
const CURATED_TOPIC_POOLS = {
    amazon: [
        'https://images.unsplash.com/photo-1516026672322-bc52d61a55d5?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1448375240586-882707db888b?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1518709268805-4e9042af9f23?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1542273917363-3b1817f69a2d?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1469474968028-56623f02e42e?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1501854140801-50d01698950b?w=900&auto=format&fit=crop&q=80',
    ],
    rainforest: [
        'https://images.unsplash.com/photo-1516026672322-bc52d61a55d5?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1448375240586-882707db888b?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1542273917363-3b1817f69a2d?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1511497584788-876760111969?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1501854140801-50d01698950b?w=900&auto=format&fit=crop&q=80',
    ],
    forest: [
        'https://images.unsplash.com/photo-1448375240586-882707db888b?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1542273917363-3b1817f69a2d?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1511497584788-876760111969?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1473448912268-2022ce9509d8?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1501854140801-50d01698950b?w=900&auto=format&fit=crop&q=80',
    ],
    nature: [
        'https://images.unsplash.com/photo-1469474968028-56623f02e42e?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1501854140801-50d01698950b?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1470071459604-3b5ec3a7fe05?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1441974231531-c6227db76b6e?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1506744038136-46273834b3fb?w=900&auto=format&fit=crop&q=80',
    ],
    health: [
        'https://images.unsplash.com/photo-1505751172876-fa1923c5c528?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1519494026892-80bbd2d6fd0d?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1584515979956-d9f6e5d09982?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1576091160550-2173dba999ef?w=900&auto=format&fit=crop&q=80',
    ],
    technology: [
        'https://images.unsplash.com/photo-1518770660439-4636190af475?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1618005182384-a83a8bd57fbe?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1550751827-4bd374c3f58b?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1526374965328-7f61d4dc18c5?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1451187580459-43490279c0fa?w=900&auto=format&fit=crop&q=80',
    ],
    business: [
        'https://images.unsplash.com/photo-1486406146926-c627a92ad1ab?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1559526324-4b87b5e36e44?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1497366216548-37526070297c?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1522071820081-009f0129c71c?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1460925895917-afdab827c52f?w=900&auto=format&fit=crop&q=80',
    ],
    education: [
        'https://images.unsplash.com/photo-1523240795612-9a054b0db644?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1503676260728-1c00da094a0b?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1427504494785-3a9ca7044f45?w=900&auto=format&fit=crop&q=80',
        'https://images.unsplash.com/photo-1524178232363-1fb2b075b655?w=900&auto=format&fit=crop&q=80',
    ],
};

const CATEGORY_KEYWORDS = [
    ['health', /\b(health|hospital|medical|doctor|nurse|clinic|patient|medicine|pharma|vaccine|mental|wellness)\b/],
    ['education', /\b(education|school|student|teacher|classroom|university|campus|learning|training|literacy)\b/],
    ['technology', /\b(technology|software|computer|data|server|digital|ai|robot|coding|network|cyber|device|startup)\b/],
    ['energy', /\b(energy|solar|wind|turbine|electricity|power|renewable|oil|gas|climate|emission)\b/],
    ['finance', /\b(finance|bank|money|invest|market|economy|profit|revenue|budget|tax|insurance|payment)\b/],
    ['nature', /\b(nature|forest|rainforest|amazon|jungle|river|ocean|mountain|environment|wildlife|tree|landscape)\b/],
    ['business', /\b(business|office|meeting|team|corporate|strategy|workflow|management|sales|leadership|hiring)\b/],
];

const CURATED_FALLBACK_POOL = [
    'https://images.unsplash.com/photo-1497366216548-37526070297c?w=900&auto=format&fit=crop&q=80',
    'https://images.unsplash.com/photo-1522071820081-009f0129c71c?w=900&auto=format&fit=crop&q=80',
    'https://images.unsplash.com/photo-1497366811353-6870744d04b2?w=900&auto=format&fit=crop&q=80',
    'https://images.unsplash.com/photo-1454165804606-c3d57bc86b40?w=900&auto=format&fit=crop&q=80',
    'https://images.unsplash.com/photo-1460925895917-afdab827c52f?w=900&auto=format&fit=crop&q=80',
];

/**
 * Resolves a curated stock photo from the category that best matches the query.
 * Tidak pernah memakai layanan foto acak: topik yang tidak dikenali tetap
 * mendapat foto bisnis/netral yang relevan.
 */
function getCuratedStockPhoto(query, slideIndex = 0, usedUrls = new Set()) {
    const qLower = String(query || '').toLowerCase();
    for (const [key, pool] of Object.entries(CURATED_TOPIC_POOLS)) {
        if (qLower.includes(key)) {
            const chosen = pickUniqueItem(pool, (u) => u, (u) => u, slideIndex, usedUrls);
            if (chosen) {
                return chosen;
            }
        }
    }

    const category = CATEGORY_KEYWORDS.find(([, pattern]) => pattern.test(qLower));
    const pool = category && CURATED_TOPIC_POOLS[category[0]]
        ? CURATED_TOPIC_POOLS[category[0]]
        : CURATED_FALLBACK_POOL;
    const chosen = pickUniqueItem(pool, (u) => u, (u) => u, slideIndex, usedUrls);
    if (chosen) {
        return chosen;
    }
    const last = pool[slideIndex % pool.length];
    usedUrls.add(last);
    return last;
}

/**
 * Sumber dan fotografer foto, untuk dicatat di slide notes.
 * @param {string} url
 * @returns {string}
 */
export function getPhotoCredit(url) {
    const value = String(url || '');
    if (/images\.pexels\.com|images\.unsplash\.com/i.test(value)) {
        return 'Unsplash / Pexels — photografer tercatat di halaman sumber';
    }
    if (/pixabay\.com/i.test(value)) {
        return 'Pixabay';
    }
    return '';
}

/**
 * Tambahkan parameter kompresi bila URL mendukung, agar file PPTX tidak membengkak.
 */
function compressedUrl(url) {
    const value = String(url || '');
    if (/images\.pexels\.com/i.test(value) && !/auto=compress/i.test(value)) {
        return `${value}${value.includes('?') ? '&' : '?'}auto=compress&cs=tinysrgb&w=1600`;
    }
    if (/pixabay\.com/i.test(value) && !/(_1280|_1920)/.test(value)) {
        return value.replace(/_640\.(jpg|jpeg|png)$/i, '_1280.$1');
    }
    return value;
}

/**
 * Extracts 3-4 clean English visual keywords from complex Indonesian/English prompts
 */
function extractKeywords(prompt = '', slideIndex = 0, topicPrompt = '') {
    if (Array.isArray(prompt)) prompt = prompt.join(' ');
    const combinedRaw = `${prompt || ''} ${topicPrompt || ''}`.toLowerCase();

    const rawWords = String(prompt || '')
        .toLowerCase()
        .replace(/["'\n\r\t]/g, ' ')
        .replace(/[^a-zA-Z0-9\s]/g, ' ')
        .split(/\s+/)
        .filter(w => w.length > 2 && !STOP_WORDS.has(w));

    const translatedTokens = [];
    for (const w of rawWords) {
        if (ID_TO_EN_VISUAL_MAP[w]) {
            translatedTokens.push(...ID_TO_EN_VISUAL_MAP[w].split(' '));
        } else {
            translatedTokens.push(w);
        }
    }

    // Jika topik adalah Hutan Amazon, pastikan kata "rainforest" / "forest" selalu mendampingi "amazon"
    // dan tambahkan variasi sudut visual per slide (sungai, kanopi, hutan hujan, konservasi, dll.)
    if (/\bamazon\b/i.test(combinedRaw) && /\b(hutan|rainforest|forest|jungle|tropis|alam)\b/i.test(combinedRaw)) {
        const amazonVariants = [
            'amazon rainforest jungle canopy',
            'tropical rainforest river nature',
            'jungle forest trees mist',
            'rainforest ecosystem waterfall nature',
            'tropical forest conservation earth',
            'amazon river tropical forest',
        ];
        return amazonVariants[slideIndex % amazonVariants.length];
    }

    // Hilangkan duplikat kata dengan tetap mempertahankan urutan
    const uniqueWords = [...new Set(translatedTokens.filter(w => w.length > 2 && !STOP_WORDS.has(w)))];

    // Jika hasil kata kunci dari slide terlalu sedikit/abstrak, tarik kata kunci konkret dari topik utama deck
    if (uniqueWords.length < 2 && topicPrompt) {
        const topicWords = String(topicPrompt)
            .toLowerCase()
            .replace(/[^a-zA-Z0-9\s]/g, ' ')
            .split(/\s+/)
            .filter(w => w.length > 2 && !STOP_WORDS.has(w));
        for (const tw of topicWords) {
            const mapped = ID_TO_EN_VISUAL_MAP[tw] ? ID_TO_EN_VISUAL_MAP[tw].split(' ') : [tw];
            for (const mw of mapped) {
                if (mw.length > 2 && !STOP_WORDS.has(mw) && !uniqueWords.includes(mw)) {
                    uniqueWords.push(mw);
                }
            }
        }
    }

    if (uniqueWords.length === 0) {
        const angle = SLIDE_VISUAL_ANGLES[slideIndex % SLIDE_VISUAL_ANGLES.length];
        return `modern ${angle}`;
    }

    return uniqueWords.slice(0, 4).join(' ');
}
