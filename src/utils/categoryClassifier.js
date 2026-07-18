'use strict';

/**
 * utils/categoryClassifier.js
 *
 * Checks text or product pages for women's, girls', beauty, fashion,
 * and lifestyle keywords using case-insensitive word-boundary matching.
 */

const axios = require('axios');
const logger = require('./logger');

const log = logger.forModule('CategoryClassifier');

// User-Agent rotation list (similar to imageScraper.js to avoid blocking)
const USER_AGENTS = [
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
  'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
  'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:120.0) Gecko/20100101 Firefox/120.0',
  'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.2 Safari/605.1.15'
];

function getRandomHeaders() {
  const ua = USER_AGENTS[Math.floor(Math.random() * USER_AGENTS.length)];
  return {
    'User-Agent': ua,
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8',
    'Accept-Language': 'en-US,en;q=0.9',
    'Cache-Control': 'no-cache',
    'Pragma': 'no-cache',
  };
}

// Complete list of keywords compiled from requirements
const BEAUTY_LIFESTYLE_KEYWORDS = [
  // Audience
  'women', 'woman', 'ladies', 'lady', 'girls', 'girl', 'female',

  // Fashion
  'fashion', 'style', 'clothing', 'apparel', 'outfit', 'wear',
  'western wear', 'ethnic wear', 'casual wear', 'party wear',
  'formal wear', 'office wear', 'festive wear', 'designer wear',
  'luxury wear', 'winter wear', 'summer wear', 'activewear',
  'sportswear', 'maternity wear', 'plus size',

  // Ethnic Wear
  'saree', 'sari', 'lehenga', 'chaniya choli', 'kurti', 'kurti set',
  'kurta', 'kurta set', 'salwar suit', 'salwar kameez',
  'anarkali', 'dupatta', 'palazzo', 'sharara', 'gharara',
  'ethnic gown', 'ethnic dress',

  // Dresses
  'dress', 'maxi dress', 'midi dress', 'mini dress',
  'bodycon dress', 'a-line dress', 'shirt dress',
  'wrap dress', 'gown',

  // Tops
  'top', 'crop top', 'tank top', 'camisole',
  'tube top', 'off shoulder top', 'peplum top',

  // Shirts
  'shirt', 'tshirt', 't-shirt', 'oversized t-shirt',
  'polo t-shirt', 'hoodie', 'sweatshirt',

  // Bottom Wear
  'jeans', 'wide leg jeans', 'skinny jeans',
  'jeggings', 'leggings', 'pants', 'trousers',
  'cargo pants', 'palazzo pants',
  'shorts', 'capri', 'skirt', 'mini skirt',
  'midi skirt', 'pencil skirt',

  // One Piece
  'jumpsuit', 'romper', 'co-ord set', 'coord set',

  // Jackets
  'blazer', 'jacket', 'shrug', 'cardigan',
  'coat', 'windcheater',

  // Innerwear
  'bra', 'sports bra', 'bralette', 'lingerie',
  'panty', 'panties', 'briefs',
  'shapewear', 'slip', 'camisole',
  'nightwear', 'nightdress', 'night suit',
  'sleepwear', 'robe',

  // Footwear
  'footwear', 'shoes', 'heels', 'sandals',
  'slippers', 'flip flops', 'flats',
  'wedges', 'stilettos', 'pumps',
  'loafers', 'mules', 'sneakers',
  'boots', 'running shoes',
  'sports shoes', 'walking shoes',

  // Bags
  'handbag', 'bag', 'purse', 'wallet',
  'sling bag', 'crossbody bag',
  'tote bag', 'shoulder bag',
  'clutch', 'backpack', 'laptop bag',
  'travel bag', 'duffle bag',

  // Jewellery
  'jewellery', 'jewelry',
  'necklace', 'pendant', 'chain',
  'earrings', 'studs', 'hoops',
  'jhumka', 'bracelet', 'bangle',
  'anklet', 'ring', 'nose pin',
  'mangalsutra', 'brooch',

  // Fashion Accessories
  'watch', 'smartwatch',
  'sunglasses', 'belt',
  'hairband', 'scrunchie',
  'hair clip', 'hair pin',
  'scarf', 'stole', 'cap',
  'hat', 'gloves',

  // Makeup
  'beauty', 'makeup', 'cosmetic', 'cosmetics',
  'lipstick', 'lip balm', 'lip gloss',
  'lip liner', 'foundation',
  'concealer', 'compact',
  'face powder', 'loose powder',
  'bb cream', 'cc cream',
  'blush', 'highlighter',
  'contour', 'bronzer',
  'primer', 'setting spray',
  'setting powder',
  'kajal', 'eyeliner',
  'mascara', 'eyeshadow',
  'eyebrow pencil',
  'brow gel',
  'makeup remover',
  'micellar water',

  // Skincare
  'skincare', 'skin care',
  'cleanser', 'face wash',
  'toner', 'serum',
  'vitamin c serum',
  'niacinamide serum',
  'retinol serum',
  'moisturizer',
  'face cream',
  'day cream',
  'night cream',
  'under eye cream',
  'eye gel',
  'sunscreen',
  'sun cream',
  'sunblock',
  'sheet mask',
  'face mask',
  'peel off mask',
  'scrub',
  'exfoliator',
  'facial kit',
  'face mist',
  'anti ageing',
  'anti aging',
  'acne care',
  'pimple care',
  'blackhead remover',

  // Hair Care
  'hair care',
  'shampoo',
  'conditioner',
  'hair oil',
  'hair serum',
  'hair mask',
  'hair spa',
  'hair cream',
  'hair wax',
  'hair gel',
  'hair spray',
  'dry shampoo',
  'hair color',
  'hair dye',

  // Hair Styling
  'hair straightener',
  'hair curler',
  'hair dryer',
  'hot air brush',
  'styler',

  // Nail Care
  'nail polish',
  'gel polish',
  'nail paint',
  'nail remover',
  'nail cutter',
  'manicure kit',
  'pedicure kit',

  // Bath & Body
  'body wash',
  'shower gel',
  'soap',
  'body lotion',
  'body butter',
  'body oil',
  'body scrub',
  'body mist',
  'deodorant',
  'roll on',
  'perfume',
  'fragrance',
  'mist',
  'body spray',
  'cologne',

  // Feminine Care
  'personal care',
  'hygiene',
  'sanitary pads',
  'tampons',
  'menstrual cup',
  'panty liner',
  'intimate wash',
  'feminine care',

  // Grooming
  'grooming',
  'trimmer',
  'facial trimmer',
  'eyebrow trimmer',
  'epilator',
  'hair remover',
  'razor',
  'shaving',
  'shaving cream',
  'shaving gel',
  'aftershave',
  'beard oil',
  'beard balm',
  'beard wash',
  'grooming kit',

  // Beauty Devices
  'beauty device',
  'skincare device',
  'facial steamer',
  'facial brush',
  'face roller',
  'gua sha',
  'led mask',

  // Wellness
  'wellness',
  'self care',
  'self-care',
  'massage oil',
  'essential oil',
  'massager',
  'aromatherapy'
];

// Helper to escape special regex characters
function escapeRegExp(string) {
  return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Compiles keywords into RegExp objects with word boundary checks.
 * We pre-compile regexes to maximize matching speed.
 */
const compiledRegexes = BEAUTY_LIFESTYLE_KEYWORDS.map(keyword => {
  // Use word boundaries. Since hyphens/spaces are non-word chars,
  // we carefully handle boundaries to avoid regex matching bugs.
  const escaped = escapeRegExp(keyword);

  // Custom boundary check: keyword should not be embedded inside larger letters
  // e.g. "wear" in "software" should fail, but "western wear" in "best western wear" should match.
  // We use lookaround-like structures to be extremely robust.
  return new RegExp(`(?:^|[^a-zA-Z0-9_])${escaped}(?:$|[^a-zA-Z0-9_])`, 'i');
});

/**
 * Checks if a string contains any of the target keywords.
 * @param {string} text
 * @returns {string|null} The matching keyword if found, otherwise null
 */
function findMatchingKeyword(text) {
  if (!text || typeof text !== 'string') return null;

  for (let i = 0; i < compiledRegexes.length; i++) {
    if (compiledRegexes[i].test(text)) {
      return BEAUTY_LIFESTYLE_KEYWORDS[i];
    }
  }
  return null;
}

/**
 * Strips HTML tags, comments, script blocks, and style blocks to leave only plain text.
 * @param {string} html
 * @returns {string}
 */
function stripHtml(html) {
  if (!html || typeof html !== 'string') return '';

  // Remove script and style elements and their content
  let text = html.replace(/<(script|style)\b[^>]*>([\s\S]*?)<\/\1>/gi, '');

  // Remove HTML comments
  text = text.replace(/<!--[\s\S]*?-->/g, '');

  // Remove other HTML tags
  text = text.replace(/<[^>]+>/g, ' ');

  // Unescape standard HTML entities
  text = text.replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");

  // Replace multiple spaces/newlines with a single space
  return text.replace(/\s+/g, ' ').trim();
}

/**
 * Fetches the HTML content of the product URL, strips HTML tags, and checks for keywords.
 * @param {string} url
 * @returns {Promise<{isMatch: boolean, keyword: string|null}>}
 */
async function checkProductPage(url) {
  try {
    const headers = getRandomHeaders();
    log.info(`Checking product page for beauty/lifestyle keywords`, { url });

    const response = await axios.get(url, {
      headers,
      timeout: 5000,
      maxRedirects: 3
    });

    const html = response.data;
    if (typeof html !== 'string') return { isMatch: false, keyword: null };

    // Check if CAPTCHA page
    if (html.includes('Robot Check') || html.includes('captcha')) {
      log.warn(`Blocked by CAPTCHA when scanning product page; skipping HTML checks`, { url });
      return { isMatch: false, keyword: null };
    }

    const cleanText = stripHtml(html);
    const matched = findMatchingKeyword(cleanText);

    if (matched) {
      log.info(`Keyword match found in product page HTML content!`, { url, matched });
      return { isMatch: true, keyword: matched };
    }
  } catch (err) {
    log.warn(`Failed to fetch product page HTML for categorization`, { url, error: err.message });
  }

  return { isMatch: false, keyword: null };
}

/**
 * Decides whether a deal should be routed to WowDeals Beauty & Lifestyle group.
 * Checks the text content first (fast-path), then falls back to product page scanning.
 * 
 * @param {object} params
 * @param {string} params.text
 * @param {string[]} params.urls
 * @returns {Promise<{shouldRoute: boolean, matchedKeyword: string|null, source: 'text'|'html'|null}>}
 */
async function shouldRouteToBeautyLifestyle({ text, urls }) {
  // 1. Check local text first (fast-path)
  const textMatch = findMatchingKeyword(text);
  if (textMatch) {
    log.info(`Category Match: Found keyword "${textMatch}" in deal text content. Routing to Beauty & Lifestyle.`);
    return { shouldRoute: true, matchedKeyword: textMatch, source: 'text' };
  }

  // 2. If no text match and we have URLs, scrape the first URL to check product page details
  if (urls && urls.length > 0) {
    const { isMatch, keyword } = await checkProductPage(urls[0]);
    if (isMatch) {
      return { shouldRoute: true, matchedKeyword: keyword, source: 'html' };
    }
  }

  return { shouldRoute: false, matchedKeyword: null, source: null };
}

module.exports = {
  BEAUTY_LIFESTYLE_KEYWORDS,
  findMatchingKeyword,
  stripHtml,
  shouldRouteToBeautyLifestyle
};
