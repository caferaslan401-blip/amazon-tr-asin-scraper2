// Amazon.com.tr ASIN Scraper
// Çıktı alanları: asin, title, description, categories, thumbnailImage,
//                 highResolutionImages, brand, inStockText, isInStock, price
// Çıktı dosyaları: Dataset + products.xlsx + products.xml (Key-Value Store)

import { Actor, log } from 'apify';
import { CheerioCrawler, sleep } from 'crawlee';
import * as XLSX from 'xlsx';
import { create } from 'xmlbuilder2';

const BASE_URL = 'https://www.amazon.com.tr/dp/';

await Actor.init();

const input = (await Actor.getInput()) ?? {};
const {
    asins = [],
    proxyConfiguration: proxyConfig = {
        useApifyProxy: true,
        apifyProxyGroups: ['RESIDENTIAL'],
    },
    maxConcurrency = 2,
    delayBetweenRequests = 2000,
} = input;

// ASIN'leri temizle (boşluk, tekrar, URL olarak verilmişse ayıkla)
const cleanAsins = [...new Set(
    asins
        .map((a) => String(a || '').trim())
        .map((a) => {
            const m = a.match(/(?:dp|gp\/product)\/([A-Z0-9]{10})/i);
            return (m ? m[1] : a).toUpperCase();
        })
        .filter((a) => /^[A-Z0-9]{10}$/.test(a)),
)];

if (!cleanAsins.length) {
    log.error('Geçerli ASIN bulunamadı. Lütfen "asins" alanına en az bir 10 haneli ASIN girin.');
    await Actor.exit();
}

log.info(`${cleanAsins.length} ASIN işlenecek.`);

const proxyConfiguration = await Actor.createProxyConfiguration(proxyConfig);
const failed = [];

const clean = (text) => (text || '').replace(/\s+/g, ' ').trim();

// "1.299,99 TL" -> 1299.99
function parsePrice(text) {
    const value = clean(text);
    if (!value) return null;
    const match = value.match(/[\d.]+(?:,\d+)?/);
    if (!match) return null;
    const number = Number.parseFloat(match[0].replace(/\./g, '').replace(',', '.'));
    return Number.isFinite(number) ? number : null;
}

function extractHighResImages($, html) {
    const images = new Set();

    const match = html.match(/'colorImages'\s*:\s*\{\s*'initial'\s*:\s*(\[.*?\])\s*\}\s*,/s);
    if (match) {
        try {
            const array = JSON.parse(match[1]);
            for (const image of array) {
                const url = image.hiRes || image.large || image.mainUrl;
                if (url) images.add(url);
            }
        } catch { /* Ignore malformed page data. */ }
    }

    if (!images.size) {
        for (const image of html.matchAll(/"hiRes"\s*:\s*"(https:[^"]+)"/g)) {
            images.add(image[1]);
        }
    }

    if (!images.size) {
        const dynamicImage = $('#landingImage, #imgBlkFront').attr('data-a-dynamic-image');
        if (dynamicImage) {
            try {
                const imageMap = JSON.parse(dynamicImage);
                const best = Object.entries(imageMap)
                    .sort((a, b) => (b[1][0] * b[1][1]) - (a[1][0] * a[1][1]))[0];
                if (best) images.add(best[0]);
            } catch { /* Ignore malformed image data. */ }
        }
        const oldHighRes = $('#landingImage').attr('data-old-hires');
        if (oldHighRes) images.add(oldHighRes);
    }

    return [...images];
}

function extractBrand($) {
    let brand = '';
    $('#productOverview_feature_div tr, #productDetails_techSpec_section_1 tr, #productDetails_detailBullets_sections1 tr')
        .each((_, row) => {
            const key = clean($(row).find('th, td').first().text());
            if (/^marka/i.test(key) || /^brand/i.test(key)) {
                brand = clean($(row).find('td').last().text());
                return false;
            }
            return undefined;
        });
    if (brand) return brand;

    const byline = clean($('#bylineInfo').text());
    if (byline) {
        return clean(byline
            .replace(/^Ziyaret edin:\s*/i, '')
            .replace(/\s*Mağazası$/i, '')
            .replace(/^Marka:\s*/i, '')
            .replace(/^Visit the\s*/i, '')
            .replace(/\s*Store$/i, ''));
    }
    return null;
}

function extractDescription($) {
    let description = clean($('#productDescription').text());
    if (!description) {
        const bullets = $('#feature-bullets ul li span.a-list-item')
            .map((_, element) => clean($(element).text())).get().filter(Boolean);
        description = bullets.join(' | ');
    }
    if (!description) description = clean($('#aplus_feature_div').text());
    return description || null;
}

function extractPrice($) {
    const selectors = [
        '#corePrice_feature_div .a-price .a-offscreen',
        '#corePriceDisplay_desktop_feature_div .a-price .a-offscreen',
        '#apex_desktop .a-price .a-offscreen',
        '#priceblock_dealprice',
        '#priceblock_ourprice',
        '#price_inside_buybox',
        '#newBuyBoxPrice',
        '.a-price .a-offscreen',
    ];
    for (const selector of selectors) {
        const text = clean($(selector).first().text());
        const value = parsePrice(text);
        if (value !== null) return { value, currency: 'TRY', text };
    }
    return null;
}

function extractAvailability($) {
    const selectors = [
        '#availabilityInsideBuybox_feature_div #availability .a-color-success',
        '#availabilityInsideBuybox_feature_div #availability .a-color-state',
        '#availabilityInsideBuybox_feature_div #availability span.a-size-medium',
        '#availability_feature_div #availability .a-color-success',
        '#availability_feature_div #availability .a-color-state',
        '#availability_feature_div #availability span.a-size-medium',
        '#availability .a-color-success',
        '#availability .a-color-state',
        '#availability span.a-size-medium',
    ];

    for (const selector of selectors) {
        const value = clean($(selector).first().text());
        if (value && value.length < 300 && !/P\.when|A\.state|window\.|function\s*/i.test(value)) {
            return value;
        }
    }

    return null;
}

const crawler = new CheerioCrawler({
    proxyConfiguration,
    maxConcurrency,
    maxRequestRetries: 5,
    useSessionPool: true,
    persistCookiesPerSession: true,
    sessionPoolOptions: { maxPoolSize: 50 },
    requestHandlerTimeoutSecs: 60,
    additionalMimeTypes: ['text/html'],
    preNavigationHooks: [
        async ({ request }) => {
            request.headers = {
                ...request.headers,
                'Accept-Language': 'tr-TR,tr;q=0.9,en;q=0.8',
                Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
            };
            if (delayBetweenRequests > 0) await sleep(delayBetweenRequests);
        },
    ],

    async requestHandler({ request, $, body, session }) {
        const html = body.toString();
        const { asin } = request.userData;

        if (html.includes('validateCaptcha') || /Robot Check|Bot Check/i.test($('title').text())) {
            session?.retire();
            throw new Error(`CAPTCHA algılandı (${asin}); tekrar denenecek`);
        }

        const title = clean($('#productTitle').text());
        if (!title) {
            if (/sayfa bulunamadı|page not found/i.test(html) || $('#g').length) {
                log.warning(`Ürün bulunamadı: ${asin}`);
                failed.push({ asin, error: 'Ürün bulunamadı (404)' });
                return;
            }
            session?.retire();
            throw new Error(`Başlık bulunamadı (${asin}); sayfa beklenmedik, tekrar denenecek`);
        }

        const highResolutionImages = extractHighResImages($, html);
        const thumbnailImage = $('#landingImage').attr('src')
            || $('#imgBlkFront').attr('src')
            || highResolutionImages[0]
            || null;
        const categories = $('#wayfinding-breadcrumbs_feature_div ul li a')
            .map((_, element) => clean($(element).text())).get().filter(Boolean);
        const inStockText = extractAvailability($);
        const isInStock = Boolean(inStockText && !/stokta yok|bulunmuyor|temin edilemiyor|out of stock|unavailable|currently unavailable/i.test(inStockText));

        const item = {
            asin,
            title,
            description: extractDescription($),
            categories,
            thumbnailImage,
            highResolutionImages,
            brand: extractBrand($),
            inStockText,
            isInStock,
            price: extractPrice($),
        };

        await Actor.pushData(item);
        log.info(`✔ ${asin} - ${title.slice(0, 60)}`);
    },

    async failedRequestHandler({ request }, error) {
        log.error(`✖ ${request.userData.asin} başarısız: ${error.message}`);
        failed.push({ asin: request.userData.asin, error: error.message });
    },
});

await crawler.run(cleanAsins.map((asin) => ({
    url: `${BASE_URL}${asin}`,
    uniqueKey: asin,
    userData: { asin },
})));

// XML ve Excel dışa aktarımı
const dataset = await Actor.openDataset();
const { items } = await dataset.getData();
const kvStore = await Actor.openKeyValueStore();

const excelRows = items.map((item) => ({
    asin: item.asin,
    title: item.title,
    description: item.description,
    categories: (item.categories || []).join(' > '),
    thumbnailImage: item.thumbnailImage,
    highResolutionImages: (item.highResolutionImages || []).join('\n'),
    brand: item.brand,
    inStockText: item.inStockText,
    isInStock: item.isInStock,
    price: item.price?.value ?? null,
    currency: item.price?.currency ?? null,
}));
const worksheet = XLSX.utils.json_to_sheet(excelRows);
worksheet['!cols'] = [
    { wch: 12 }, { wch: 60 }, { wch: 80 }, { wch: 40 }, { wch: 50 },
    { wch: 60 }, { wch: 20 }, { wch: 30 }, { wch: 12 }, { wch: 12 }, { wch: 8 },
];
const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, 'Urunler');
if (failed.length) XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(failed), 'Basarisiz');
const xlsxBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
await kvStore.setValue('products.xlsx', xlsxBuffer, {
    contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
});

const root = create({ version: '1.0', encoding: 'UTF-8' }).ele('products');
for (const item of items) {
    const product = root.ele('product');
    product.ele('asin').txt(item.asin || '');
    product.ele('title').txt(item.title || '');
    product.ele('description').txt(item.description || '');
    const categoriesElement = product.ele('categories');
    (item.categories || []).forEach((category) => categoriesElement.ele('category').txt(category));
    product.ele('thumbnailImage').txt(item.thumbnailImage || '');
    const imagesElement = product.ele('highResolutionImages');
    (item.highResolutionImages || []).forEach((url) => imagesElement.ele('image').txt(url));
    product.ele('brand').txt(item.brand || '');
    product.ele('inStockText').txt(item.inStockText || '');
    product.ele('isInStock').txt(item.isInStock ? 'true' : 'false');
    const priceElement = product.ele('price');
    if (item.price) {
        priceElement.att('currency', item.price.currency || 'TRY');
        priceElement.txt(String(item.price.value));
    }
}
await kvStore.setValue('products.xml', root.end({ prettyPrint: true }), { contentType: 'application/xml' });

const storeId = kvStore.id;
const output = {
    totalRequested: cleanAsins.length,
    totalScraped: items.length,
    failed,
    excelUrl: `https://api.apify.com/v2/key-value-stores/${storeId}/records/products.xlsx`,
    xmlUrl: `https://api.apify.com/v2/key-value-stores/${storeId}/records/products.xml`,
};
await Actor.setValue('OUTPUT', output);

log.info(`Tamamlandı: ${items.length}/${cleanAsins.length} ürün çekildi.`);
log.info(`Excel: ${output.excelUrl}`);
log.info(`XML: ${output.xmlUrl}`);

await Actor.exit();
