// Amazon.com.tr ASIN Scraper
import { Actor, log } from 'apify';
import { CheerioCrawler, sleep } from 'crawlee';
import * as XLSX from 'xlsx';
import { create } from 'xmlbuilder2';

const BASE_URL = 'https://www.amazon.com.tr/dp/';
await Actor.init();

const input = (await Actor.getInput()) ?? {};
const {
    asins = [],
    proxyConfiguration: proxyConfig = { useApifyProxy: true, apifyProxyGroups: ['RESIDENTIAL'] },
    maxConcurrency = 2,
    delayBetweenRequests = 2000,
} = input;

const cleanAsins = [...new Set(asins
    .map((a) => String(a || '').trim())
    .map((a) => { const m = a.match(/(?:dp|gp\/product)\/([A-Z0-9]{10})/i); return (m ? m[1] : a).toUpperCase(); })
    .filter((a) => /^[A-Z0-9]{10}$/.test(a)))];

if (!cleanAsins.length) {
    log.error('Geçerli ASIN bulunamadı.');
    await Actor.exit();
}

log.info(`${cleanAsins.length} ASIN işlenecek.`);
const proxyConfiguration = await Actor.createProxyConfiguration(proxyConfig);
const failed = [];
const clean = (text) => (text || '').replace(/\s+/g, ' ').trim();

function parseTurkishPrice(text) {
    const valueText = clean(text).replace(/[^0-9,.]/g, '');
    if (!valueText) return null;

    let normalized = valueText;
    if (normalized.includes(',') && normalized.includes('.')) {
        normalized = normalized.lastIndexOf(',') > normalized.lastIndexOf('.')
            ? normalized.replace(/\./g, '').replace(',', '.')
            : normalized.replace(/,/g, '');
    } else if (normalized.includes(',')) {
        normalized = normalized.replace(/\./g, '').replace(',', '.');
    } else {
        normalized = normalized.replace(/\./g, '');
    }

    const value = Number(normalized);
    return Number.isFinite(value) && value > 0 ? value : null;
}

function extractPrice($) {
    // Amazon'un ürünün ana satış fiyatını verdiği alanlar önceliklidir.
    // Birden fazla satıcı/fiyat toplanmaz; ilk geçerli fiyat ürünün gerçek fiyatıdır.
    const selectors = [
        '#corePrice_feature_div .a-price:not(.a-text-price) .a-offscreen',
        '#corePriceDisplay_desktop_feature_div .a-price:not(.a-text-price) .a-offscreen',
        '#apex_desktop .a-price:not(.a-text-price) .a-offscreen',
        '#price_inside_buybox',
        '#priceblock_ourprice',
        '#priceblock_dealprice',
        '#newBuyBoxPrice',
        '#sns-base-price',
        '#apexOfferList_feature_div .a-section.a-spacing-small:first .a-offscreen',
    ];

    for (const selector of selectors) {
        const text = clean($(selector).first().text()) || clean($(selector).first().attr('content'));
        const value = parseTurkishPrice(text);
        if (value !== null) return { value, currency: 'TRY', text };
    }

    // Ana fiyat .a-offscreen alanında yoksa whole/fraction elemanlarından al.
    const whole = clean($('#corePrice_feature_div .a-price-whole').first().text())
        || clean($('#apex_desktop .a-price-whole').first().text())
        || clean($('.a-price:not(.a-text-price) .a-price-whole').first().text());
    const fraction = clean($('#corePrice_feature_div .a-price-fraction').first().text())
        || clean($('#apex_desktop .a-price-fraction').first().text())
        || '00';

    if (whole) {
        const value = parseTurkishPrice(`${whole},${fraction}`);
        if (value !== null) return { value, currency: 'TRY', text: `${whole},${fraction} TL` };
    }

    return null;
}

function extractHighResImages($, html) {
    const images = new Set();
    const match = html.match(/'colorImages'\s*:\s*\{\s*'initial'\s*:\s*(\[.*?\])\s*\}\s*,/s);
    if (match) {
        try {
            for (const image of JSON.parse(match[1])) {
                const url = image.hiRes || image.large || image.mainUrl;
                if (url) images.add(url);
            }
        } catch {}
    }

    if (!images.size) {
        for (const image of html.matchAll(/"hiRes"\s*:\s*"(https:[^"]+)"/g)) images.add(image[1]);
    }

    if (!images.size) {
        const data = $('#landingImage, #imgBlkFront').attr('data-a-dynamic-image');
        if (data) {
            try {
                const map = JSON.parse(data);
                const best = Object.entries(map).sort((a, b) => (b[1][0] * b[1][1]) - (a[1][0] * a[1][1]))[0];
                if (best) images.add(best[0]);
            } catch {}
        }
        const oldHighRes = $('#landingImage').attr('data-old-hires');
        if (oldHighRes) images.add(oldHighRes);
    }

    return [...images];
}

function extractBrand($) {
    let brand = null;
    $('#productOverview_feature_div tr, #productDetails_techSpec_section_1 tr, #productDetails_detailBullets_sections1 tr').each((_, row) => {
        const key = clean($(row).find('th, td').first().text());
        if (/^marka/i.test(key) || /^brand/i.test(key)) {
            brand = clean($(row).find('td').last().text()) || null;
            return false;
        }
    });
    if (brand) return brand;

    const byline = clean($('#bylineInfo').text());
    return byline
        ? clean(byline.replace(/^Ziyaret edin:\s*/i, '').replace(/\s*Mağazası$/i, '').replace(/^Marka:\s*/i, '').replace(/^Visit the\s*/i, '').replace(/\s*Store$/i, '')) || null
        : null;
}

function extractDescription($) {
    let description = clean($('#productDescription').text());
    if (!description) {
        const bullets = $('#feature-bullets ul li span.a-list-item')
            .map((_, el) => clean($(el).text())).get().filter(Boolean);
        description = bullets.join(' | ');
    }
    if (!description) description = clean($('#aplus_feature_div').text());
    return description || null;
}

function extractAvailability($) {
    const outSelectors = ['#outOfStock', '#outOfStockBuyBoxFeature', '#availability_feature_div .a-color-price', '#availability_feature_div .a-color-state'];
    const outText = outSelectors.map((s) => clean($(s).first().text())).find(Boolean);
    if (outText && /stokta yok|stok bulunmuyor|bulunmuyor|temin edilemiyor|out of stock|unavailable|currently unavailable/i.test(outText)) {
        return { inStockText: outText, isInStock: false };
    }

    const selectors = [
        '#availabilityInsideBuybox_feature_div #availability span.a-size-medium',
        '#availabilityInsideBuybox_feature_div #availability',
        '#availability_feature_div #availability span.a-size-medium',
        '#availability_feature_div #availability',
        '#availability span.a-size-medium',
        '#availability .a-color-success',
        '#availability .a-color-state',
        '#availability',
    ];

    for (const selector of selectors) {
        const value = clean($(selector).first().clone().find('script').remove().end().text());
        if (!value || /P\.when|A\.state|window\.|function\s|aod-assets/i.test(value)) continue;
        if (/stokta yok|stok bulunmuyor|bulunmuyor|temin edilemiyor|out of stock|unavailable|currently unavailable/i.test(value)) {
            return { inStockText: value, isInStock: false };
        }
        if (value.length < 300) return { inStockText: value, isInStock: true };
    }

    if ($('#add-to-cart-button, #buy-now-button, #addToCart, #buybox-see-all-buying-choices').length) {
        return { inStockText: 'Stokta', isInStock: true };
    }

    return { inStockText: null, isInStock: false };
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
    preNavigationHooks: [async ({ request }) => {
        request.headers = {
            ...request.headers,
            'Accept-Language': 'tr-TR,tr;q=0.9,en;q=0.8',
            Accept: 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        };
        if (delayBetweenRequests > 0) await sleep(delayBetweenRequests);
    }],
    async requestHandler({ request, $, body, session }) {
        const html = body.toString();
        const { asin } = request.userData;

        if (html.includes('validateCaptcha') || /Robot Check|Bot Check/i.test($('title').text())) {
            session?.retire();
            throw new Error(`CAPTCHA algılandı (${asin})`);
        }

        const title = clean($('#productTitle').text());
        if (!title) {
            if (/sayfa bulunamadı|page not found/i.test(html) || $('#g').length) {
                failed.push({ asin, error: 'Ürün bulunamadı (404)' });
                return;
            }
            session?.retire();
            throw new Error(`Başlık bulunamadı (${asin})`);
        }

        const highResolutionImages = extractHighResImages($, html);
        const thumbnailImage = $('#landingImage').attr('src') || $('#imgBlkFront').attr('src') || highResolutionImages[0] || null;
        const categories = $('#wayfinding-breadcrumbs_feature_div ul li a').map((_, el) => clean($(el).text())).get().filter(Boolean);
        const availability = extractAvailability($);

        await Actor.pushData({
            asin,
            title,
            description: extractDescription($),
            categories,
            thumbnailImage,
            highResolutionImages,
            brand: extractBrand($),
            inStockText: availability.inStockText,
            isInStock: availability.isInStock,
            price: extractPrice($),
        });

        log.info(`✔ ${asin} - ${title.slice(0, 60)} | stok: ${availability.isInStock ? 'var' : 'yok/bilinmiyor'}`);
    },
    async failedRequestHandler({ request }, error) {
        log.error(`✖ ${request.userData.asin} başarısız: ${error.message}`);
        failed.push({ asin: request.userData.asin, error: error.message });
    },
});

await crawler.run(cleanAsins.map((asin) => ({ url: `${BASE_URL}${asin}`, uniqueKey: asin, userData: { asin } })));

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
await Actor.setValue('OUTPUT', {
    totalRequested: cleanAsins.length,
    totalScraped: items.length,
    failed,
    excelUrl: `https://api.apify.com/v2/key-value-stores/${storeId}/records/products.xlsx`,
    xmlUrl: `https://api.apify.com/v2/key-value-stores/${storeId}/records/products.xml`,
});

log.info(`Tamamlandı: ${items.length}/${cleanAsins.length} ürün çekildi.`);
await Actor.exit();
