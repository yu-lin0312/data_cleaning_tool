// Data Configuration
const projectVendors = ['松佑', '尚閔', '龍霖', '銘棋', '高盛', '龍圓', '采邑', '鴻德', '祐安', '和榕', '協和', '上德', '高誠', '公庭', '福祥', '出云', '恆善蔡嘉薇', '群豐東昇', '南華靜觀', '南都', '榮祥', '南華'];
const locationTypoFixes = { '人本': '仁本', '橋殯': '橋頭殯儀館', '會館': '龍巖會館', '光門': '光之門' };
const vendorTypoFixes = { '新光': '新光人生', '仁本': '台灣仁本' };

// 高雄專屬地名與龍巖常見駐點清單（用於自動識別高雄龍巖）
const KAOHSIUNG_LOCATIONS = [
    '高雄', '光門', '光之門', '會館', '龍巖會館', '心燈', '入殮室', '仁武', '仁殯', '大吉座', '鼎金', '覆鼎金', '橋殯', '橋頭殯儀館', '九龍',
    '第一殯儀館', '一殯', '第二殯儀館', '二殯',
    '大社', '岡山', '橋頭', '楠梓', '左營', '三民', '苓雅', '新興', '前金', '鹽埕', '鼓山', '旗津',
    '前鎮', '小港', '鳳山', '鳥松', '大寮', '林園', '大樹', '旗山', '美濃', '燕巢', '阿蓮', '路竹',
    '湖內', '梓官', '彌陀', '永安', '六龜', '甲仙', '杉林', '內門', '茂林', '桃源', '那瑪夏'
];

function isKaohsiungLocation(loc) {
    if (!loc) return false;
    return KAOHSIUNG_LOCATIONS.some(k => loc.includes(k));
}

/**
 * 智慧解析與校正地點與廠商（支援順序顛倒容錯與自動轉換高雄龍巖）
 */
function resolveLocationAndVendor(locInput, vendorInput) {
    let location = fixLocationTypo((locInput || '').trim());
    let vendor = fixVendorTypo((vendorInput || '').trim().replace(/[哥姐]/g, ''));

    // 順序容錯：若地點填了龍巖，而廠商填了高雄地名/駐點
    if (/^龍巖/.test(location) && isKaohsiungLocation(vendor)) {
        const temp = location;
        location = fixLocationTypo(vendor);
        vendor = temp;
    }

    // 龍巖公司判斷：只要公司是龍巖（非台南龍巖等其他縣市），且地點是高雄地名或光之門/會館/心燈，自動轉為高雄龍巖
    if (/^龍巖/.test(vendor) && !/台南龍巖/.test(vendor) && isKaohsiungLocation(location)) {
        vendor = '高雄龍巖';
    }

    // 聖恩簡寫預設為高雄聖恩（不影響台南聖恩）
    if (vendor === '聖恩') {
        vendor = '高雄聖恩';
    }

    return { location, vendor };
}

const nameMapping = {
    '勳': '王健勳', '健勳': '王健勳', '千': '林千智', '千智': '林千智', '黑': '郭育帆', '小黑': '郭育帆',
    '潘': '潘信安', '小潘': '潘信安', '魚': '謝瑋育', '鮪魚': '謝瑋育', '郭': '郭鴻億', '小郭': '郭鴻億',
    '邱': '邱暐傑', '暐傑': '邱暐傑', '尖': '邱暐傑', '聰': '戴耀聰', '燿聰': '戴耀聰', '耀聰': '戴耀聰', '鈞': '鄒至鈞',
    '至鈞': '鄒至鈞', '科': '何科賢', '賢': '何科賢', '風': '王德風', '玲': '蔡采玲', '小玲': '蔡采玲',
    '九': '黃湘玲', '小九': '黃湘玲', '瑩': '戴嘉瑩', '嘉瑩': '戴嘉瑩', '珼': '袁翊珼', '貝貝': '袁翊珼', '珼珼': '袁翊珼',
    '軒': '謝立軒', '立軒': '謝立軒', '文': '羅文昕', '阿文': '羅文昕', '承': '葉承恩', '恩': '葉承恩',
    '承恩': '葉承恩', '羊羊': '楊洋', '洋洋': '楊洋', '洋': '楊洋', '楊': '楊洋', '力宏': '林立宏', '立宏': '林立宏', '皮皮': '尤怡蘋',
    '靖': '周靖', '周靖': '周靖', '雨': '陳佳琳', '小雨': '陳佳琳', '陳佳琳': '陳佳琳',
    '宇': '吳庭宇', '小宇': '吳庭宇', '吳庭宇': '吳庭宇', '姸': '姸姸', '姸姸': '姸姸',
    '翠秀': '孫翠秀', '秀': '孫翠秀', '聖心': '任聖心',
    '佑盛': '張佑盛', '乃': '陳乃綺', '綺': '陳乃綺', '乃綺': '陳乃綺',
    '小尾': '李博淵', '尾': '李博淵', '玟鑛': '劉玟鑛'
};
const preservedNames = ['潘調', '勳調'];

const MAIN_FEES = {
    '入殮': 1000, '出殯': 1200, '入殮出殯': 1700, '入殮扛夫': 1700, '入殮火化': 1000,
    '禮生': 1000, '禮生出殯': 1400, '禮生扶棺': 1500, '午夜功德': 2000, '半日功德': 1000,
    '招待': 1200, '接體': 1200, '晉塔': 1000, '拼廳': 1200
};

const OTHER_FEES = {
    '頭七~滿七': 500, '女兒旬': 500, '孝男旬': 500, '接體空跑': 500, '退冰': 300, '驗屍/復驗': 500, '驗臭屍': 1000,
    '佈置': 500, '扶棺': 500, '安主/安位': 1000, '返主': 1000, '顧SPA': 500, '教會出殯': 1200, '移靈': 500,
    '移體': 500, '洗穿': 500, '更衣': 500, '燒庫': 500, '送火/火化': 1000, '扛夫': 1200, '樹葬': 1000,
    '撿骨': 1500, '特殊清潔': 2000
};

const SPECIAL_RULES = {
    '台南聖恩/龍巖 禮生出殯': 1500,
    '高雄聖恩 禮生出殯': 1400,
    '高雄龍巖 禮生扶棺': 1400,
    '台南北區(新營/柳營/佳里/學甲/七股/東山) 禮生出殯/扶棺': 2000,
    '林園/大寮/岡山/東港/內埔/高樹/長治/田寮 入殮出殯': 1900,
    '婉瑜 內門/旗山/杉林 入殮出殯': 2500,
    '里港/枋寮 出殯 ／ 牡丹 出殯': '1500 / 2200',
    '龍巖 佈置 林園/大樹/美濃/心燈/圓滿館': 1000,
    '龍巖 佈置 枋寮/VIP': 1500,
    '俊士 禮生 文自路/林園/屏東/福居園': 1200,
    '林園 禮生': 1200,
    '台南山上鄉 入殮出殯/禮生': 1500,
    '接臭屍 / 臭臭入殮出殯': '2000 / 2500'
};

const COMBO_FEES = {
    '洗穿+化妝+入殮出殯': 2400,
    '洗穿+入殮出殯': 2200,
    '化妝/更衣+入殮出殯': 2200,
    '入殮出殯+回洗': 2200,
    '入殮出殯+禮生': 1900,
    '加衣/更衣+入殮': 1500,
    '出殯+回洗': 1500,
    '佈置+燒庫': 1500
};

// 外地加價地點清單（依 2024/07~2025/09 總帳統計）
const TAINAN_REMOTE_LOCATIONS = ['新營', '柳營', '佳里', '學甲', '七股', '東山'];
const SURCHARGE_1900_LOCATIONS = ['林園', '大寮', '岡山', '東港', '內埔', '高樹', '長治', '田寮'];
const WANYU_REMOTE_LOCATIONS = ['內門', '旗山', '杉林'];
const LONGYAN_DECOR_1000_LOCATIONS = ['林園', '大樹', '美濃', '心燈', '圓滿館'];
const JUNSHI_1200_LOCATIONS = ['文自路', '林園', '屏東', '福居園'];
function locationIncludesAny(loc, list) { return Boolean(loc) && list.some(k => loc.includes(k)); }

// Helper Functions
function isProjectVendor(vendor) { return vendor && projectVendors.some(pv => vendor.includes(pv)); }
function fixLocationTypo(location) {
    if (!location) return location;
    let fixed = location;
    for (const [typo, correct] of Object.entries(locationTypoFixes)) {
        if (!fixed.includes(correct)) fixed = fixed.replace(typo, correct);
    }
    return fixed;
}
function fixVendorTypo(vendor) {
    if (!vendor) return vendor;
    let fixed = vendor;
    for (const [typo, correct] of Object.entries(vendorTypoFixes)) {
        if (!fixed.includes(correct)) fixed = fixed.replace(typo, correct);
    }
    return fixed;
}
function convertName(name) { const trimmed = name.trim(); return preservedNames.includes(trimmed) ? trimmed : (nameMapping[trimmed] || trimmed); }
function formatTime(timeStr) { let cleaned = timeStr.replace(/」/g, '0').replace(/[:\s]/g, ''); if (cleaned.length === 1) return '0' + cleaned + '00'; if (cleaned.length === 2) return cleaned + '00'; if (cleaned.length === 3) return '0' + cleaned; if (cleaned.length === 4) return cleaned; return timeStr; }

function normalizeWorkContent(content) {
    if (!content) return content;
    let normalized = content.trim();
    normalized = normalized.replace(/入出/g, '入殮出殯');
    normalized = normalized.replace(/禮出/g, '禮生出殯');
    normalized = normalized.replace(/禮扶/g, '禮生扶棺');
    normalized = normalized.replace(/禮扛/g, '禮生扛棺');
    normalized = normalized.replace(/入冰/g, '入殮退冰');
    normalized = normalized.replace(/午夜(?!功德)/g, '午夜功德');
    normalized = normalized.replace(/布置/g, '佈置');
    normalized = normalized.replace(/拚廳|拼聽|拚聽/g, '拼廳');
    normalized = normalized.replace(/反主/g, '返主');
    normalized = normalized.replace(/(?<!入殮)出殯\+?禮生/g, '禮生出殯');
    normalized = normalized.replace(/禮生\+出殯/g, '禮生出殯');
    normalized = normalized.replace(/扶棺禮生/g, '禮生扶棺');
    return normalized;
}

/** 將手機輸入常見的全形數字與符號正規化為半形，方便解析 */
function normalizeLineChars(line) {
    if (!line) return '';
    return line
        .replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0))
        .replace(/：/g, ':')
        .replace(/／/g, '/')
        .replace(/＋/g, '+')
        .replace(/\u3000/g, ' ');
}

function buildBaseNotes(ritualist, caseName) {
    if (ritualist && caseName) return `${ritualist}；案名：${caseName}`;
    return ritualist || caseName || '';
}

// 判斷是否為「日期開頭行」(支援 YYYY/MM/DD, MM/DD, 或中文日期)
function isDateLine(line) {
    const t = line.trim();
    return /^(?:\d{4}[\/\-])?\d{1,2}[\/\-]\d{1,2}/.test(t) || /^\d{1,2}月\d{1,2}日?/.test(t);
}
function stripDatePrefix(line) {
    return line.trim()
        .replace(/^(?:\d{4}[\/\-])?\d{1,2}[\/\-]\d{1,2}\s*/, '')
        .replace(/^\d{1,2}月\d{1,2}日?\s*/, '')
        .trim();
}
function isSeparatorLine(line) { return /^[-—─]+$/.test(line.trim()) || line.trim() === ''; }
function isScheduleLine(line) {
    const trimmed = line.trim();
    // 略過星號備註行 (例：*采邑185 接體 14:30)
    if (!trimmed || trimmed.startsWith('*')) return false;
    // 格式一：時間在前 (11:00 龍圓 岡山 接體 或 06:30橋殯 邑威 出殯)
    if (/^\d{1,2}[:\s]?\d{2}(\s+|(?=[\u4e00-\u9fa5]))/.test(trimmed)) return true;
    if (/^\d{1,2}[:\s]?\d{0,2}\s+/.test(trimmed)) return true;
    // 格式二：時間在後 (龍圓 岡山 接體 11:00)
    if (/\s\d{1,2}[:\s]?\d{2}\s*$/.test(trimmed)) return true;
    // 格式三：廠商→時間→地點→工作 (松佑 13:30 靜心10 半日)
    if (/^[\u4e00-\u9fa5]+\s+\d{1,2}[:\s]?\d{2}\s+/.test(trimmed)) return true;
    return false;
}
/** 判斷單行是否包含排班場次（包含「日期與場次同行」的情況） */
function hasScheduleInLine(line) {
    const normalized = normalizeLineChars(line);
    if (isScheduleLine(normalized)) return true;
    if (isDateLine(normalized)) {
        const afterDate = stripDatePrefix(normalized);
        return Boolean(afterDate && isScheduleLine(afterDate));
    }
    return false;
}
function isCaseNameLine(line) { return line.trim().startsWith('案名：') || line.trim().startsWith('案名:'); }
function isRitualistLine(line) { return line.trim().startsWith('禮儀師：') || line.trim().startsWith('禮儀師:'); }

function isNamesLine(line) {
    const trimmed = line.trim();
    if (!trimmed) return false;
    // 支援中文字、空白、常見分隔符號（如頓號、逗號、斜線等）
    if (!/^[\u4e00-\u9fa5\s、，,／/\(\)（）]+$/.test(trimmed)) return false;

    // 排除特定非人名行（案名、禮儀師、排班場次行、日期行）
    if (isCaseNameLine(line) || isRitualistLine(line) || isScheduleLine(line) || isDateLine(line)) return false;

    return true;
}

function parseScheduleLine(line) {
    const trimmed = line.trim();

    // 格式一：時間在前 → 11:00 龍圓 岡山 接體 或 06:30橋殯 邑威 出殯
    const frontMatch = trimmed.match(/^(\d{1,2}[:\s]?\d{0,2})(?:\s+|(?=[\u4e00-\u9fa5]))(.+)$/);
    if (frontMatch) {
        const time = formatTime(frontMatch[1]);
        const rest = frontMatch[2];
        // 處理時間後面緊黏地點的情況 (如 06:30橋殯 → 時間=06:30, rest=橋殯 ...)
        const parts = rest.split(/\s+/);
        if (parts.length >= 3) {
            const { location, vendor } = resolveLocationAndVendor(parts[0], parts[1]);
            return { time, location, vendor, workContent: normalizeWorkContent(parts.slice(2).join(' ')) };
        }
        if (parts.length === 2) {
            const { location, vendor } = resolveLocationAndVendor(parts[0], parts[1]);
            return { time, location, vendor, workContent: '' };
        }
        return { time, location: fixLocationTypo(rest), vendor: '', workContent: '' };
    }

    // 格式二：時間在後 → 龍圓 岡山 接體 11:00
    const backMatch = trimmed.match(/^(.+)\s+(\d{1,2}[:\s]?\d{2})\s*$/);
    if (backMatch) {
        const time = formatTime(backMatch[2]);
        const parts = backMatch[1].split(/\s+/);
        if (parts.length >= 3) {
            const { location, vendor } = resolveLocationAndVendor(parts[0], parts[1]);
            return { time, location, vendor, workContent: normalizeWorkContent(parts.slice(2).join(' ')) };
        }
        if (parts.length === 2) {
            const { location, vendor } = resolveLocationAndVendor(parts[0], parts[1]);
            return { time, location, vendor, workContent: '' };
        }
        return { time, location: fixLocationTypo(backMatch[1]), vendor: '', workContent: '' };
    }

    // 格式三：廠商→時間→地點→工作 → 松佑 13:30 靜心10 半日
    const vendorFirstMatch = trimmed.match(/^([\u4e00-\u9fa5]+)\s+(\d{1,2}[:\s]?\d{2})\s+(.+)$/);
    if (vendorFirstMatch) {
        const time = formatTime(vendorFirstMatch[2]);
        const parts = vendorFirstMatch[3].split(/\s+/);
        const { location, vendor } = resolveLocationAndVendor(parts[0], vendorFirstMatch[1]);
        const workContent = normalizeWorkContent(parts.slice(1).join(' '));
        return { time, location, vendor, workContent };
    }

    return null;
}

const calculationCache = new Map();

/** 純計算邏輯，不含 cache。由 calculateAmount 呼叫 */
function _computeAmount(workContent, vendor, location) {
    if (!workContent) return { amount: 0, needsManualCheck: true };
    const content = workContent.trim();

    // Special Rules
    if (/台南山上鄉/.test(content)) { if (/入殮出殯/.test(content)) return { amount: 1500, needsManualCheck: false }; if (/禮生/.test(content)) return { amount: 1500, needsManualCheck: false }; }
    if (/林園/.test(content) && /禮生/.test(content)) return { amount: 1200, needsManualCheck: false };
    if (/臭臭/.test(content) && /入殮出殯/.test(content)) return { amount: 2500, needsManualCheck: false };
    if (/接臭屍/.test(content)) return { amount: 2000, needsManualCheck: false };
    // 外地加價（依地點）
    if (locationIncludesAny(location, TAINAN_REMOTE_LOCATIONS) && /禮生出殯|禮生扶棺|禮生扛棺/.test(content)) return { amount: 2000, needsManualCheck: false };
    if (/婉瑜|玄妙/.test(vendor) && locationIncludesAny(location, WANYU_REMOTE_LOCATIONS) && /^入殮出殯(\+?回洗)?$/.test(content)) return { amount: 2500, needsManualCheck: false };
    if (locationIncludesAny(location, SURCHARGE_1900_LOCATIONS) && /^入殮出殯$/.test(content)) return { amount: 1900, needsManualCheck: false };
    if (/^出殯$/.test(content) && /牡丹/.test(location)) return { amount: 2200, needsManualCheck: false };
    if (/^出殯$/.test(content) && /里港|枋寮/.test(location)) return { amount: 1500, needsManualCheck: false };
    if (/龍巖/.test(vendor) && !/台南龍巖/.test(vendor) && /^佈置$/.test(content)) {
        if (/枋寮/.test(location) || /vip/i.test(location)) return { amount: 1500, needsManualCheck: false };
        if (locationIncludesAny(location, LONGYAN_DECOR_1000_LOCATIONS)) return { amount: 1000, needsManualCheck: false };
    }
    if (/俊士/.test(vendor) && /^禮生$/.test(content) && locationIncludesAny(location, JUNSHI_1200_LOCATIONS)) return { amount: 1200, needsManualCheck: false };
    if (/驗臭屍/.test(content)) return { amount: 1000, needsManualCheck: false };
    if ((/台南聖恩/.test(vendor) || /台南龍巖/.test(vendor)) && /禮生出殯/.test(content)) return { amount: 1500, needsManualCheck: false };
    if (/高雄聖恩/.test(vendor) && /禮生出殯/.test(content)) return { amount: 1400, needsManualCheck: false };
    if (/高雄龍巖/.test(vendor) && /禮生扶棺|禮生扛棺/.test(content)) return { amount: 1400, needsManualCheck: false };

    // Combinations
    if (/洗穿/.test(content) && /化妝/.test(content) && /入殮出殯/.test(content)) return { amount: 2400, needsManualCheck: false };
    if (/更衣入驗/.test(content) && /禮生出殯/.test(content)) return { amount: 2400, needsManualCheck: false };
    if (/洗穿/.test(content) && /入殮出殯/.test(content)) return { amount: 2200, needsManualCheck: false };
    if (/洗穿/.test(content) && /入殮扛夫/.test(content)) return { amount: 2200, needsManualCheck: false };
    if (/化妝/.test(content) && /入殮出殯/.test(content) && !/更衣/.test(content)) return { amount: 2200, needsManualCheck: false };
    if (/更衣/.test(content) && /入殮出殯/.test(content) && !/化妝/.test(content)) return { amount: 2200, needsManualCheck: false };
    if ((/加衣/.test(content) || /更衣/.test(content)) && /入殮/.test(content) && !/出殯/.test(content)) return { amount: 1500, needsManualCheck: false };
    if (/入殮/.test(content) && /出殯/.test(content) && /回洗/.test(content)) return { amount: 2200, needsManualCheck: false };
    if (/出殯/.test(content) && /回洗/.test(content)) return { amount: 1500, needsManualCheck: false };
    if (/入殮出殯/.test(content) && /\+禮生/.test(content)) return { amount: 1900, needsManualCheck: false };
    if (/入殮/.test(content) && /出殯/.test(content) && /禮生/.test(content)) return { amount: 1900, needsManualCheck: false };

    // Main Items
    if (/午夜功德|午夜/.test(content)) return { amount: 2000, needsManualCheck: false };
    if (/換罐樹葬/.test(content)) return { amount: 2000, needsManualCheck: false };
    if (/樹葬/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/特殊清潔/.test(content)) return { amount: 2000, needsManualCheck: false };
    if (/撿骨/.test(content)) return { amount: 1500, needsManualCheck: false };
    if (/半日功德|半日燒庫|^半日$/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/佛教藥懺/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/頭七.*燒庫|頭七\+燒庫/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/頭七|二七|三七|五七|滿七|女兒旬|女兒七|孝男旬|孝女旬/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/接體空跑/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/接體/.test(content)) return { amount: 1200, needsManualCheck: false };
    if (/入殮退冰/.test(content)) return { amount: 1300, needsManualCheck: false };
    if (/退冰/.test(content)) return { amount: 300, needsManualCheck: false };
    if (/驗屍|復驗|相相驗/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/豎靈/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/引魂/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/佈置/.test(content) && /燒庫/.test(content)) return { amount: 1500, needsManualCheck: false };
    if (/燒庫/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/佈置/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/洗穿/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/更衣/.test(content) && !/入殮|出殯/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/安主|安位/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/返主/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/晉塔|進塔/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/顧spa/i.test(content)) return { amount: 500, needsManualCheck: false };
    if (/招待/.test(content)) return { amount: 1200, needsManualCheck: false };
    if (/拼廳/.test(content)) return { amount: 1200, needsManualCheck: false };
    if (/教會出殯/.test(content)) return { amount: 1200, needsManualCheck: false };
    if (/移靈|移體/.test(content)) return { amount: 500, needsManualCheck: false };

    // Standard Items
    if (/扶棺/.test(content) && !/禮生/.test(content)) return { amount: 500, needsManualCheck: false };
    if (/入殮扛夫/.test(content) || (/入殮/.test(content) && /扛夫/.test(content))) return { amount: 1700, needsManualCheck: false };
    if (/扛夫/.test(content) && !/入殮/.test(content)) return { amount: 1200, needsManualCheck: false };
    if (/入殮火化|入殮送火/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/送火|火化/.test(content) && !/入殮|出殯/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/入殮出殯/.test(content) || (/入殮/.test(content) && /出殯/.test(content))) return { amount: 1700, needsManualCheck: false };
    if (/禮生扶棺|禮生扛棺/.test(content)) return { amount: 1500, needsManualCheck: false };
    if (/禮生出殯/.test(content)) return { amount: 1400, needsManualCheck: false };
    if (/禮生/.test(content) && !/出殯|扶棺|扛棺/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/入殮/.test(content) && !/出殯|扛夫|火化|送火/.test(content)) return { amount: 1000, needsManualCheck: false };
    if (/出殯/.test(content) && !/入殮|禮生|回洗/.test(content)) return { amount: 1200, needsManualCheck: false };

    return { amount: 0, needsManualCheck: true };
}

function calculateAmount(workContent, vendor = '', location = '') {
    const cacheKey = `${workContent}|${vendor}|${location}`;
    if (calculationCache.has(cacheKey)) return calculationCache.get(cacheKey);
    const result = _computeAmount(workContent, vendor, location);
    calculationCache.set(cacheKey, result);
    return result;
}

const WORK_KEYWORDS = [
    '入殮', '出殯', '禮生', '功德', '接體', '退冰', '驗屍', '復驗', '相驗', '豎靈', '引魂', '佈置',
    '安主', '安位', '返主', '晉塔', '進塔', '招待', '拼廳', '扶棺', '洗身', '洗穿', '化妝', '更衣',
    '燒庫', '回洗', '加衣', '火化', '扛棺', '扛夫', '半日', '午夜', '藥懺', '頭七', '二七', '三七',
    '五七', '滿七', '女兒旬', '女兒七', 'SPA', 'spa', '移靈', '移體', '教會', '送火', '入出', '禮出',
    '禮扶', '禮扛', '入冰', '換罐', '樹葬', '協助', '告別式', '調',
    '布置', '拚廳', '拼聽', '拚聽', '清潔', '撿骨', '孝男旬', '孝女旬', '反主', '臭屍'
];

function splitNamesAndWork(text, unknownNamesSet = null) {
    if (!text) return { names: [], extraWork: '' };
    // 支援以空白、頓號、逗號、斜線等拆分
    const parts = text.trim().split(/[、，,\s/／]+/).filter(Boolean);
    const names = [];
    const rest = [];

    for (const part of parts) {
        // 1. 檢查是否在既有名單或保留名單中
        const isKnownName = nameMapping[part] || Object.values(nameMapping).includes(part) || preservedNames.includes(part);
        if (isKnownName) {
            names.push(part);
            continue;
        }

        // 2. 檢查是否包含工作關鍵字
        const isWork = WORK_KEYWORDS.some(kw => part.includes(kw));
        if (isWork) {
            rest.push(part);
            continue;
        }

        // 3. 既非已知人名、亦非工作關鍵字，若符合中文名稱特徵（1~4字），視為未知人名候選
        if (/^[\u4e00-\u9fa5]{1,4}$/.test(part)) {
            names.push(part);
            if (unknownNamesSet) unknownNamesSet.add(part);
        } else {
            rest.push(part);
        }
    }
    return { names, extraWork: rest.join(' ') };
}

function parseScheduleData(text, defaultYear = new Date().getFullYear()) {
    const lines = text.split('\n');
    const results = [];
    let currentDate = '';
    let activeYear = defaultYear;
    let lastMonth = null;
    let lastSchedule = null;
    let lastScheduleLineNum = 0;
    let currentCaseName = '';
    let currentRitualist = '';
    let nextRowId = 1;

    const unknownNamesSet = new Set();
    const unrecognizedLines = [];
    const orphanSchedules = [];
    const manualAmountSchedules = [];
    const manualAmountLineSet = new Set();
    let scheduleCount = 0;

    function recordManualAmountIfNeeded(needsManualCheck) {
        if (!needsManualCheck || !lastSchedule || manualAmountLineSet.has(lastScheduleLineNum)) return;
        manualAmountLineSet.add(lastScheduleLineNum);
        manualAmountSchedules.push({
            lineNum: lastScheduleLineNum,
            date: lastSchedule.date,
            startTime: lastSchedule.startTime,
            location: lastSchedule.location,
            workContent: lastSchedule.workContent,
        });
    }

    // 輔助函式：將未分配人員的場次建立成「（未指定人員）」列（避免遺漏）
    function flushPendingSchedule(reason = '未分配人員') {
        if (!lastSchedule) return;
        orphanSchedules.push({
            lineNum: lastScheduleLineNum,
            date: lastSchedule.date,
            startTime: lastSchedule.startTime,
            location: lastSchedule.location,
            vendor: lastSchedule.vendor,
            workContent: lastSchedule.workContent,
        });

        const { amount, needsManualCheck } = calculateAmount(lastSchedule.workContent, lastSchedule.vendor, lastSchedule.location);
        recordManualAmountIfNeeded(needsManualCheck);

        let notes = buildBaseNotes(currentRitualist, currentCaseName);
        notes = (notes ? notes + '；' : '') + reason;
        if (needsManualCheck) notes = (notes ? notes + '；' : '') + '需人工確認金額';
        if (isProjectVendor(lastSchedule.vendor)) notes = (notes ? notes + '；' : '') + '專案';

        results.push({
            _id: nextRowId++,
            date: lastSchedule.date,
            name: '（未指定人員）',
            startTime: lastSchedule.startTime,
            location: lastSchedule.location,
            vendor: lastSchedule.vendor,
            workContent: lastSchedule.workContent,
            amount: amount.toString(),
            paymentStatus: '未收',
            notes: notes,
            amount2: amount.toString(),
            needsManualCheck,
            sourceLineStart: lastScheduleLineNum,
            sourceLineEnd: lastScheduleLineNum,
        });
        lastSchedule = null;
        currentCaseName = '';
        currentRitualist = '';
    }

    // 輔助函式：結束目前場次（若尚未分配人員則補列為「（未指定人員）」）
    function finalizeCurrentSchedule() {
        if (!lastSchedule) return;
        if (!lastSchedule.hasAssigned) {
            flushPendingSchedule();
        } else {
            lastSchedule = null;
            currentCaseName = '';
            currentRitualist = '';
        }
    }

    // 輔助函式：將目前場次依人員清單轉為結果列（保留場次以支援連續多行人名）
    function commitScheduleWithNames(names, endLineNum) {
        if (!lastSchedule) return;
        for (const name of names) {
            const fullName = convertName(name);
            const isUnknown = unknownNamesSet.has(name);
            const { amount, needsManualCheck } = calculateAmount(lastSchedule.workContent, lastSchedule.vendor, lastSchedule.location);
            recordManualAmountIfNeeded(needsManualCheck);

            let notes = buildBaseNotes(currentRitualist, currentCaseName);
            if (isUnknown) notes = (notes ? notes + '；' : '') + `未建檔姓名(${name})`;
            if (needsManualCheck) notes = (notes ? notes + '；' : '') + '需人工確認金額';
            if (isProjectVendor(lastSchedule.vendor)) notes = (notes ? notes + '；' : '') + '專案';

            results.push({
                _id: nextRowId++,
                date: lastSchedule.date,
                name: fullName,
                startTime: lastSchedule.startTime,
                location: lastSchedule.location,
                vendor: lastSchedule.vendor,
                workContent: lastSchedule.workContent,
                amount: amount.toString(),
                paymentStatus: '未收',
                notes: notes,
                amount2: amount.toString(),
                needsManualCheck,
                sourceLineStart: lastScheduleLineNum,
                sourceLineEnd: endLineNum,
            });
        }
        lastSchedule.hasAssigned = true;
    }

    // 統一處理單一場次字串
    function processScheduleFragment(fragment, lineNum) {
        const p = parseScheduleLine(fragment);
        if (!p) return false;
        scheduleCount++;
        const { names, extraWork } = splitNamesAndWork(p.workContent, unknownNamesSet);
        const finalWorkContent = extraWork || p.workContent;

        lastSchedule = {
            date: currentDate,
            startTime: p.time,
            location: p.location,
            vendor: p.vendor.replace(/[哥姐]/g, ''),
            workContent: normalizeWorkContent(finalWorkContent),
            hasAssigned: false,
        };
        lastScheduleLineNum = lineNum;

        if (names.length > 0) {
            commitScheduleWithNames(names, lineNum);
        }
        return true;
    }

    for (let i = 0; i < lines.length; i++) {
        const lineNum = i + 1;
        const line = lines[i];
        const rawTrimmed = line.trim();
        const normalizedLine = normalizeLineChars(line);
        const trimmed = normalizedLine.trim();

        // 空行：若目前場次已分配過人員則結束該場次區塊；否則略過以容許場次與人名間有空行
        if (trimmed === '') {
            if (lastSchedule && lastSchedule.hasAssigned) {
                finalizeCurrentSchedule();
            }
            continue;
        }
        // 橫線分隔線：明確結束目前場次
        if (/^[-—─]+$/.test(trimmed)) {
            finalizeCurrentSchedule();
            continue;
        }
        if (trimmed.startsWith('*')) continue;

        if (isDateLine(normalizedLine)) {
            finalizeCurrentSchedule();

            const fullYearMatch = trimmed.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
            const monthDayMatch = trimmed.match(/^(\d{1,2})[\/\-](\d{1,2})/);
            const chineseMatch = trimmed.match(/^(\d{1,2})月(\d{1,2})日?/);

            if (fullYearMatch) {
                activeYear = parseInt(fullYearMatch[1], 10);
                lastMonth = parseInt(fullYearMatch[2], 10);
                currentDate = `${activeYear}/${fullYearMatch[2].padStart(2, '0')}/${fullYearMatch[3].padStart(2, '0')}`;
            } else if (monthDayMatch) {
                const monthNum = parseInt(monthDayMatch[1], 10);
                if (lastMonth === 12 && monthNum === 1) activeYear += 1;
                lastMonth = monthNum;
                currentDate = `${activeYear}/${monthDayMatch[1].padStart(2, '0')}/${monthDayMatch[2].padStart(2, '0')}`;
            } else if (chineseMatch) {
                const monthNum = parseInt(chineseMatch[1], 10);
                if (lastMonth === 12 && monthNum === 1) activeYear += 1;
                lastMonth = monthNum;
                currentDate = `${activeYear}/${chineseMatch[1].padStart(2, '0')}/${chineseMatch[2].padStart(2, '0')}`;
            }

            // 判斷日期後面是否緊接工作內容 (例如 "2/1 06:30橋殯 邑威 出殯")
            const afterDate = stripDatePrefix(trimmed);
            if (afterDate && isScheduleLine(afterDate)) {
                processScheduleFragment(afterDate, lineNum);
            } else {
                currentCaseName = '';
                currentRitualist = '';
            }
            continue;
        }

        if (isScheduleLine(normalizedLine)) {
            finalizeCurrentSchedule();
            processScheduleFragment(normalizedLine, lineNum);
            continue;
        }

        if (isCaseNameLine(normalizedLine)) {
            currentCaseName = trimmed.replace(/^案名:/, '').trim();
            continue;
        }

        if (isRitualistLine(normalizedLine)) {
            currentRitualist = trimmed.replace(/^禮儀師:/, '').trim();
            continue;
        }

        if (isNamesLine(normalizedLine)) {
            if (lastSchedule) {
                const { names, extraWork } = splitNamesAndWork(trimmed, unknownNamesSet);
                if (!lastSchedule.hasAssigned && extraWork && WORK_KEYWORDS.some(kw => extraWork.includes(kw))) {
                    lastSchedule.workContent = normalizeWorkContent(lastSchedule.workContent + ' ' + extraWork);
                }

                if (names.length > 0) {
                    commitScheduleWithNames(names, lineNum);
                } else {
                    unrecognizedLines.push({ lineNum, text: rawTrimmed, reason: '未能識別出有效人員姓名' });
                }
            } else {
                unrecognizedLines.push({ lineNum, text: rawTrimmed, reason: '此行看似人名但無對應場次' });
            }
            continue;
        }

        // 非空白且未被以上任何規則匹配
        if (trimmed) {
            unrecognizedLines.push({ lineNum, text: rawTrimmed, reason: '無法辨識的格式' });
        }
    }

    // 文字結束時檢查是否有殘餘未排人場次
    finalizeCurrentSchedule();

    const hadInitialIssues = (unrecognizedLines.length + orphanSchedules.length + unknownNamesSet.size + manualAmountSchedules.length) > 0;

    results.audit = {
        totalLines: lines.length,
        scheduleCount,
        generatedCount: results.length,
        unrecognizedLines,
        orphanSchedules,
        unknownNames: Array.from(unknownNamesSet),
        manualAmountSchedules,
        hadInitialIssues,
    };

    return results;
}

// UI Logic
let parsedData = [], filteredData = [];
let filterIssuesOnly = false;

window.addEventListener('DOMContentLoaded', () => {
    lucide.createIcons();
    renderRules();
    initYearSelector();

    const input = document.getElementById('inputText');
    const parseBtn = document.getElementById('parseBtn');
    const clearBtn = document.getElementById('clearBtn');
    const nameFilter = document.getElementById('nameFilter');
    const copyBtn = document.getElementById('copyBtn');
    const downloadCsvBtn = document.getElementById('downloadCsvBtn');
    const filterIssuesBtn = document.getElementById('filterIssuesBtn');
    const yearSelect = document.getElementById('defaultYearSelect');
    const resultBody = document.getElementById('resultBody');

    input.addEventListener('input', () => {
        parseBtn.disabled = !input.value.trim();
        updateInputCount();
    });

    // Ctrl + Enter / Cmd + Enter 快速轉換
    input.addEventListener('keydown', (e) => {
        if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && !parseBtn.disabled) {
            e.preventDefault();
            parseBtn.click();
        }
    });

    parseBtn.addEventListener('click', () => {
        const startTime = performance.now();

        calculationCache.clear();

        filterIssuesOnly = false;
        const selectedYear = yearSelect ? (parseInt(yearSelect.value, 10) || new Date().getFullYear()) : new Date().getFullYear();
        parsedData = parseScheduleData(input.value, selectedYear);
        if (parsedData.audit) {
            renderAuditBanner(parsedData.audit);
        }
        filterData();

        const duration = (performance.now() - startTime).toFixed(2);
        updateUIState(duration);
    });

    clearBtn.addEventListener('click', () => {
        input.value = '';
        parsedData = [];
        filteredData = [];
        nameFilter.value = '';
        filterIssuesOnly = false;
        parseBtn.disabled = true;
        updateInputCount();
        updateUIState();
        const banner = document.getElementById('parseAuditBanner');
        if (banner) banner.classList.add('hidden');
    });

    if (filterIssuesBtn) {
        filterIssuesBtn.addEventListener('click', () => {
            filterIssuesOnly = !filterIssuesOnly;
            filterData();
        });
    }

    if (resultBody) {
        resultBody.addEventListener('input', handleTableInlineInput);
        resultBody.addEventListener('change', handleTableInlineChange);
    }

    nameFilter.addEventListener('input', filterData);
    copyBtn.addEventListener('click', handleCopyToClipboard);
    downloadCsvBtn.addEventListener('click', handleDownloadCsv);
});

function initYearSelector() {
    const select = document.getElementById('defaultYearSelect');
    if (!select) return;
    const currentYear = new Date().getFullYear();
    const years = [currentYear - 1, currentYear, currentYear + 1];
    select.innerHTML = years
        .map(y => `<option value="${y}" ${y === currentYear ? 'selected' : ''}>${y}</option>`)
        .join('');
}

function renderRules() {
    // Name Mapping
    const nameList = document.getElementById('nameMappingList');
    nameList.innerHTML = Object.entries(nameMapping).map(([k, v]) => `<span>${escapeHtml(k)} → ${escapeHtml(v)}</span>`).join('');

    const renderFeeRows = (entries) => Object.entries(entries).map(([k, v]) =>
        `<div class="flex justify-between items-center gap-2"><span>${escapeHtml(k)}</span><span class="font-semibold text-slate-800 bg-slate-100 px-2 py-0.5 rounded whitespace-nowrap">${escapeHtml(String(v))}</span></div>`
    ).join('');

    // Main Fees
    document.getElementById('mainFeeList').innerHTML = renderFeeRows(MAIN_FEES);

    // Other Fees
    document.getElementById('otherFeeList').innerHTML = renderFeeRows(OTHER_FEES);

    // Special Rules & Combo Fees
    const specialList = document.getElementById('specialRulesList');
    if (specialList) {
        specialList.innerHTML =
            renderFeeRows(SPECIAL_RULES) +
            '<div class="border-t border-slate-200/70 my-2 pt-2 text-[11px] font-medium text-slate-400">常見組合價</div>' +
            renderFeeRows(COMBO_FEES);
    }

    // Project Vendors
    const vendorList = document.getElementById('projectVendorList');
    vendorList.innerHTML = projectVendors.map(v =>
        `<span class="px-2 py-1 bg-slate-100 rounded text-slate-600 border border-slate-200">${escapeHtml(v)}</span>`
    ).join('');
}

function updateInputCount() {
    const text = document.getElementById('inputText').value;
    const lines = text.split('\n');
    const count = lines.filter(line => hasScheduleInLine(line)).length;
    const badge = document.getElementById('inputCountBadge');

    if (count > 0) {
        badge.textContent = `${count} 筆`;
        badge.classList.remove('hidden');
    } else {
        badge.classList.add('hidden');
    }
}

function isIssueRow(r) {
    return r.name === '（未指定人員）' ||
        Boolean(r.needsManualCheck) ||
        (r.notes && (r.notes.includes('未建檔姓名') || r.notes.includes('需人工確認金額')));
}

function updateFilterIssuesBtn() {
    const btn = document.getElementById('filterIssuesBtn');
    const btnText = document.getElementById('filterIssuesBtnText');
    if (!btn || !btnText) return;

    const issueCount = parsedData.filter(isIssueRow).length;
    if (issueCount === 0) {
        btn.classList.add('hidden');
        filterIssuesOnly = false;
        return;
    }

    btn.classList.remove('hidden');
    if (filterIssuesOnly) {
        btn.className = 'py-2 px-3 rounded-lg text-xs font-semibold border border-amber-500 bg-amber-500 text-white transition-colors flex items-center gap-1.5 shadow-sm cursor-pointer';
        btnText.textContent = `顯示全部 (已篩出 ${filteredData.length} 筆)`;
    } else {
        btn.className = 'py-2 px-3 rounded-lg text-xs font-medium border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100 transition-colors flex items-center gap-1.5 shadow-sm cursor-pointer';
        btnText.textContent = `只看需確認 (${issueCount})`;
    }
}

function quickFilterByName(name) {
    const filterInput = document.getElementById('nameFilter');
    if (!filterInput) return;
    filterInput.value = name;
    filterData();
}

function filterData() {
    const query = (document.getElementById('nameFilter')?.value || '').trim().toLowerCase();
    filteredData = parsedData.filter(r => {
        const matchesQuery = !query || [r.name, r.location, r.vendor, r.workContent, r.notes]
            .some(val => String(val || '').toLowerCase().includes(query));
        const matchesIssue = !filterIssuesOnly || isIssueRow(r);
        return matchesQuery && matchesIssue;
    });
    // 僅依日期排序，同一天內維持原本貼上的先後順序
    filteredData.sort((a, b) => {
        const dateDiff = String(a.date || '').localeCompare(String(b.date || ''));
        if (dateDiff !== 0) return dateDiff;
        return (a._id || 0) - (b._id || 0);
    });
    renderTable();
    updateUIState();
}

function updateTotalAmountBadge() {
    const totalBadge = document.getElementById('totalAmountBadge');
    if (!totalBadge) return;
    if (parsedData.length === 0) {
        totalBadge.classList.add('hidden');
        return;
    }
    const total = filteredData.reduce((sum, r) => sum + (parseInt(r.amount, 10) || 0), 0);
    totalBadge.textContent = `合計 $${total.toLocaleString('zh-TW')}`;
    totalBadge.classList.remove('hidden');
}

function updateUIState(duration = null) {
    const hasData = parsedData.length > 0;
    document.getElementById('emptyState').classList.toggle('hidden', hasData);
    document.getElementById('resultContainer').classList.toggle('hidden', !hasData);
    document.getElementById('actionButtons').classList.toggle('hidden', !hasData);

    const badge = document.getElementById('countBadge');
    badge.classList.toggle('hidden', !hasData);

    const nameFilterEl = document.getElementById('nameFilter');
    const isFiltered = (nameFilterEl && nameFilterEl.value.trim() !== '') || filterIssuesOnly;
    let badgeText = isFiltered ? `${filteredData.length} / ${parsedData.length} 筆` : `${parsedData.length} 筆`;
    if (duration) {
        badgeText += ` (${duration}ms)`;
    }
    badge.textContent = badgeText;

    updateTotalAmountBadge();
    updateFilterIssuesBtn();
}

function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

function buildLiveAudit() {
    const baseAudit = parsedData.audit || {};
    const unknownNamesSet = new Set();
    const orphanSchedules = [];
    const orphanLineSet = new Set();
    const manualAmountSchedules = [];
    const manualLineSet = new Set();

    for (const r of parsedData) {
        if (r.notes) {
            const unknownMatch = r.notes.match(/未建檔姓名\(([^)]+)\)/);
            if (unknownMatch) unknownNamesSet.add(unknownMatch[1]);
        }
        if (r.name === '（未指定人員）' && !orphanLineSet.has(r.sourceLineStart)) {
            orphanLineSet.add(r.sourceLineStart);
            orphanSchedules.push({
                lineNum: r.sourceLineStart,
                date: r.date,
                startTime: r.startTime,
                location: r.location,
                vendor: r.vendor,
                workContent: r.workContent,
            });
        }
        const isManual = Boolean(r.needsManualCheck || (r.notes && r.notes.includes('需人工確認金額')));
        if (isManual && !manualLineSet.has(r.sourceLineStart)) {
            manualLineSet.add(r.sourceLineStart);
            manualAmountSchedules.push({
                lineNum: r.sourceLineStart,
                date: r.date,
                startTime: r.startTime,
                location: r.location,
                workContent: r.workContent,
            });
        }
    }

    return {
        totalLines: baseAudit.totalLines || 0,
        scheduleCount: baseAudit.scheduleCount || 0,
        generatedCount: parsedData.length,
        unrecognizedLines: baseAudit.unrecognizedLines || [],
        orphanSchedules,
        unknownNames: Array.from(unknownNamesSet),
        manualAmountSchedules,
        hadInitialIssues: Boolean(baseAudit.hadInitialIssues),
    };
}

function renderAuditBanner(audit, options = {}) {
    const banner = document.getElementById('parseAuditBanner');
    const titleContainer = document.getElementById('auditTitleContainer');
    const toggleBtn = document.getElementById('auditToggleBtn');
    const details = document.getElementById('auditDetails');
    const toggleIcon = document.getElementById('auditToggleIcon');
    if (!banner || !titleContainer || !details) return;

    const preserveToggleState = Boolean(options.preserveToggleState);
    const wasDetailsVisible = !details.classList.contains('hidden');

    const issueCount = (audit.unrecognizedLines?.length || 0) +
        (audit.orphanSchedules?.length || 0) +
        (audit.unknownNames?.length || 0) +
        (audit.manualAmountSchedules?.length || 0);

    if (issueCount === 0) {
        banner.className = 'mx-5 mt-4 p-3.5 rounded-xl border bg-emerald-50/80 border-emerald-200 text-emerald-800 transition-all';
        const message = audit.hadInitialIssues
            ? `所有需確認項目已處理完畢，共識別 ${audit.scheduleCount} 個場次，生成 ${audit.generatedCount} 筆排班明細。`
            : `共識別 ${audit.scheduleCount} 個場次，生成 ${audit.generatedCount} 筆排班明細，無遺漏或未辨識項目。`;
        titleContainer.innerHTML = `
            <svg class="w-5 h-5 text-emerald-600 flex-shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path>
                <polyline points="22 4 12 14.01 9 11.01"></polyline>
            </svg>
            <div class="text-xs">
                <span class="font-semibold text-emerald-900">${audit.hadInitialIssues ? '已全部確認完成：' : '解析檢查正常：'}</span>
                <span class="text-slate-600">${message}</span>
            </div>
        `;
        toggleBtn.classList.add('hidden');
        details.classList.add('hidden');
        banner.classList.remove('hidden');
    } else {
        banner.className = 'mx-5 mt-4 p-4 rounded-xl border bg-amber-50/90 border-amber-200 text-amber-900 shadow-sm transition-all';
        titleContainer.innerHTML = `
            <svg class="w-5 h-5 text-amber-600 flex-shrink-0" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"></path>
                <line x1="12" y1="9" x2="12" y2="13"></line>
                <line x1="12" y1="17" x2="12.01" y2="17"></line>
            </svg>
            <div class="text-xs">
                <span class="font-semibold text-amber-950">比對檢查提醒：</span>
                <span class="text-slate-700">生成 ${audit.generatedCount} 筆，發現 <strong class="text-amber-700 font-bold">${issueCount} 個需確認項目</strong>（點擊右側可展開/收合）</span>
            </div>
        `;
        toggleBtn.classList.remove('hidden');

        let detailsHtml = '';

        if (audit.unknownNames && audit.unknownNames.length > 0) {
            detailsHtml += `
                <div class="p-2.5 bg-white/80 rounded-lg border border-amber-200/80">
                    <div class="font-semibold text-amber-900 flex items-center gap-1.5 mb-1">
                        <svg class="w-4 h-4 text-amber-600" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                            <path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"></path>
                            <circle cx="9" cy="7" r="4"></circle>
                        </svg>
                        未建檔姓名（共 ${audit.unknownNames.length} 位）
                    </div>
                    <p class="text-slate-600 mb-1.5 leading-relaxed">已暫先為其產生成員資料（防止漏算），但因不在姓名對照表中，請確認是否為新同仁（點擊名字可在表格中篩選，或直接在表格內修改）：</p>
                    <div class="flex flex-wrap gap-1.5">
                        ${audit.unknownNames.map(n => `<button type="button" onclick="quickFilterByName('${escapeHtml(n)}')" class="px-2 py-0.5 bg-amber-100 hover:bg-amber-200 text-amber-800 rounded font-medium border border-amber-300/60 cursor-pointer transition-colors text-xs" title="點擊在表格中篩選 ${escapeHtml(n)}">${escapeHtml(n)}</button>`).join('')}
                    </div>
                </div>
            `;
        }

        if (audit.manualAmountSchedules && audit.manualAmountSchedules.length > 0) {
            detailsHtml += `
                <div class="p-2.5 bg-white/80 rounded-lg border border-amber-200/80">
                    <div class="font-semibold text-amber-900 flex items-center gap-1.5 mb-1">
                        <svg class="w-4 h-4 text-amber-600" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                            <circle cx="12" cy="12" r="10"></circle>
                            <path d="M12 8v4"></path>
                            <path d="M12 16h.01"></path>
                        </svg>
                        需人工確認金額（共 ${audit.manualAmountSchedules.length} 場）
                    </div>
                    <p class="text-slate-600 mb-1.5 leading-relaxed">以下場次的工作內容不在計費規則內，金額暫列為 0 元，請直接於表格內填入正確金額：</p>
                    <ul class="space-y-1 text-slate-700 text-xs">
                        ${audit.manualAmountSchedules.map(s => `
                            <li class="flex items-center gap-2">
                                <button type="button" onclick="scrollToSource(${s.lineNum})" class="text-xs font-mono bg-amber-100 hover:bg-amber-200 text-amber-800 px-1.5 py-0.5 rounded border border-amber-300/80 transition-colors flex items-center gap-1 flex-shrink-0 cursor-pointer" title="點擊跳轉到第 ${s.lineNum} 行">
                                    <svg class="w-3 h-3 text-amber-700" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M12 2v4"/><path d="M12 18v4"/><path d="M2 12h4"/><path d="M18 12h4"/></svg>
                                    第 ${s.lineNum} 行
                                </button>
                                <span class="truncate">${escapeHtml(s.date)} ${escapeHtml(s.startTime || '')} ${escapeHtml(s.location || '')} ${escapeHtml(s.workContent || '（無工作內容）')}</span>
                            </li>
                        `).join('')}
                    </ul>
                </div>
            `;
        }

        if (audit.orphanSchedules && audit.orphanSchedules.length > 0) {
            detailsHtml += `
                <div class="p-2.5 bg-white/80 rounded-lg border border-red-200">
                    <div class="font-semibold text-red-800 flex items-center gap-1.5 mb-1">
                        <svg class="w-4 h-4 text-red-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                            <circle cx="12" cy="12" r="10"></circle>
                            <line x1="12" y1="8" x2="12" y2="12"></line>
                            <line x1="12" y1="16" x2="12.01" y2="16"></line>
                        </svg>
                        未分配人員場次（共 ${audit.orphanSchedules.length} 場）
                    </div>
                    <p class="text-slate-600 mb-1.5 leading-relaxed">以下場次有工作時間與內容，但下方未找到人員姓名，已暫列為「（未指定人員）」避免漏算：</p>
                    <ul class="space-y-1 text-slate-700 text-xs">
                        ${audit.orphanSchedules.map(s => `
                            <li class="flex items-center gap-2">
                                <button type="button" onclick="scrollToSource(${s.lineNum})" class="text-xs font-mono bg-red-100 hover:bg-red-200 text-red-700 px-1.5 py-0.5 rounded border border-red-300/80 transition-colors flex items-center gap-1 flex-shrink-0 cursor-pointer" title="點擊跳轉到第 ${s.lineNum} 行">
                                    <svg class="w-3 h-3 text-red-600" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M12 2v4"/><path d="M12 18v4"/><path d="M2 12h4"/><path d="M18 12h4"/></svg>
                                    第 ${s.lineNum} 行
                                </button>
                                <span class="truncate">${escapeHtml(s.date)} ${escapeHtml(s.startTime || '')} ${escapeHtml(s.location || '')} ${escapeHtml(s.workContent || '')}</span>
                            </li>
                        `).join('')}
                    </ul>
                </div>
            `;
        }

        if (audit.unrecognizedLines && audit.unrecognizedLines.length > 0) {
            detailsHtml += `
                <div class="p-2.5 bg-white/80 rounded-lg border border-slate-200">
                    <div class="font-semibold text-slate-700 flex items-center gap-1.5 mb-1">
                        <svg class="w-4 h-4 text-slate-500" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                            <circle cx="12" cy="12" r="10"></circle>
                            <line x1="4.93" y1="4.93" x2="19.07" y2="19.07"></line>
                        </svg>
                        未辨識或格式不符的文字行（共 ${audit.unrecognizedLines.length} 行）
                    </div>
                    <p class="text-slate-500 mb-1.5 leading-relaxed">以下內容不符合日期、場次或人名格式，已被略過，請確認是否有排班被漏掉：</p>
                    <ul class="space-y-1 font-mono text-slate-600 text-xs">
                        ${audit.unrecognizedLines.map(l => `
                            <li class="bg-slate-100/80 px-2 py-1.5 rounded flex items-center justify-between gap-2">
                                <div class="flex items-center gap-2 overflow-hidden">
                                    <button type="button" onclick="scrollToSource(${l.lineNum})" class="text-xs font-mono bg-amber-100 hover:bg-amber-200 text-amber-800 px-1.5 py-0.5 rounded border border-amber-300/80 transition-colors flex items-center gap-1 flex-shrink-0 cursor-pointer" title="點擊跳轉到第 ${l.lineNum} 行修改">
                                        <svg class="w-3 h-3 text-amber-700" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M12 2v4"/><path d="M12 18v4"/><path d="M2 12h4"/><path d="M18 12h4"/></svg>
                                        第 ${l.lineNum} 行
                                    </button>
                                    <span class="truncate">${escapeHtml(l.text)}</span>
                                </div>
                                <span class="text-slate-400 font-sans text-[11px] flex-shrink-0">(${escapeHtml(l.reason)})</span>
                            </li>
                        `).join('')}
                    </ul>
                </div>
            `;
        }

        details.innerHTML = detailsHtml;
        if (preserveToggleState && !wasDetailsVisible) {
            details.classList.add('hidden');
            if (toggleIcon) toggleIcon.style.transform = 'rotate(0deg)';
        } else {
            details.classList.remove('hidden');
            if (toggleIcon) toggleIcon.style.transform = 'rotate(180deg)';
        }
        banner.classList.remove('hidden');
    }
}

function toggleAuditDetails() {
    const details = document.getElementById('auditDetails');
    const icon = document.getElementById('auditToggleIcon');
    if (!details) return;
    const isHidden = details.classList.contains('hidden');
    details.classList.toggle('hidden', !isHidden);
    if (icon) {
        icon.style.transform = isHidden ? 'rotate(180deg)' : 'rotate(0deg)';
    }
}

function getRowVisualState(r) {
    const isOrphan = r.name === '（未指定人員）';
    const isUnknown = Boolean(r.notes && r.notes.includes('未建檔姓名'));
    const isManualAmount = Boolean(r.needsManualCheck || (r.notes && r.notes.includes('需人工確認金額')));
    const rowClass = isOrphan ? 'bg-red-50/50' : ((isUnknown || isManualAmount) ? 'bg-amber-50/40' : '');
    return { isOrphan, isUnknown, isManualAmount, rowClass };
}

function renderTable() {
    const tbody = document.getElementById('resultBody');
    if (filteredData.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="11" class="p-10 text-center text-slate-400 text-sm">
                    沒有符合篩選條件的資料
                </td>
            </tr>`;
        return;
    }

    tbody.innerHTML = filteredData.map((r, idx) => {
        const { isOrphan, isUnknown, isManualAmount, rowClass } = getRowVisualState(r);
        const isNewDay = idx > 0 && r.date !== filteredData[idx - 1].date;
        const dayDividerClass = isNewDay ? 'border-t-2 border-indigo-200/80' : '';

        // 定位按鈕 SVG
        const locateBtnHtml = r.sourceLineStart
            ? `<button type="button" class="locate-btn" onclick="scrollToSource(${r.sourceLineStart}, ${r.sourceLineEnd || r.sourceLineStart})" title="定位到原文第 ${r.sourceLineStart} 行">
                 <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                   <circle cx="12" cy="12" r="3"/>
                   <path d="M12 2v4"/><path d="M12 18v4"/>
                   <path d="M2 12h4"/><path d="M18 12h4"/>
                 </svg>
               </button>`
            : '';

        const nameInputClass = isOrphan
            ? 'cell-input text-red-600 font-bold text-sm min-w-[110px]'
            : (isUnknown
                ? 'cell-input text-amber-900 font-medium text-sm min-w-[84px]'
                : 'cell-input text-slate-800 font-medium text-sm min-w-[84px]');

        const unknownBadge = isUnknown
            ? '<span data-role="unknown-badge" class="text-[10px] bg-amber-100 text-amber-700 px-1 py-0.5 rounded font-normal whitespace-nowrap flex-shrink-0">未建檔</span>'
            : '';

        const amountWarnClass = isManualAmount ? 'cell-input-warn' : '';

        return `
        <tr data-row-id="${r._id}" data-new-day="${isNewDay ? '1' : '0'}" class="hover:bg-indigo-50/30 transition-colors ${rowClass} ${dayDividerClass}">
            <td class="p-2 text-center">${locateBtnHtml}</td>
            <td class="p-3 text-slate-600 text-sm whitespace-nowrap">${escapeHtml(r.date)}</td>
            <td class="p-2 text-sm">
                <div class="flex items-center gap-1">
                    <input type="text" data-id="${r._id}" data-field="name" value="${escapeHtml(r.name)}" class="${nameInputClass}" aria-label="姓名">
                    ${unknownBadge}
                </div>
            </td>
            <td class="p-3 text-slate-600 font-mono text-xs whitespace-nowrap">${escapeHtml(r.startTime)}</td>
            <td class="p-3 text-slate-600 text-sm whitespace-nowrap">${escapeHtml(r.location)}</td>
            <td class="p-3 text-slate-600 text-sm whitespace-nowrap">${escapeHtml(r.vendor)}</td>
            <td class="p-3 text-slate-600 text-sm">${escapeHtml(r.workContent)}</td>
            <td class="p-2 text-sm">
                <input type="number" min="0" step="100" data-id="${r._id}" data-field="amount" value="${escapeHtml(r.amount)}" class="cell-input cell-input-num text-slate-700 font-medium text-sm ${amountWarnClass}" aria-label="金額">
            </td>
            <td class="p-2 text-sm">
                <select data-id="${r._id}" data-field="paymentStatus" class="cell-select text-slate-600 text-sm min-w-[68px]" aria-label="收款狀態">
                    <option value="未收" ${r.paymentStatus === '未收' ? 'selected' : ''}>未收</option>
                    <option value="已收" ${r.paymentStatus === '已收' ? 'selected' : ''}>已收</option>
                </select>
            </td>
            <td class="p-2 text-xs">
                <input type="text" data-id="${r._id}" data-field="notes" value="${escapeHtml(r.notes)}" class="cell-input text-slate-500 text-xs italic min-w-[120px]" aria-label="備註">
            </td>
            <td class="p-2 text-sm">
                <input type="number" min="0" step="100" data-id="${r._id}" data-field="amount2" value="${escapeHtml(r.amount2)}" class="cell-input cell-input-num text-slate-700 font-medium text-sm" aria-label="金額2">
            </td>
        </tr>`;
    }).join('');
}

function removeNoteSegments(notes, predicate) {
    if (!notes) return '';
    return notes
        .split('；')
        .map(s => s.trim())
        .filter(s => s && !predicate(s))
        .join('；');
}

function syncRowVisuals(tr, row) {
    if (!tr || !row) return;
    const { isOrphan, isUnknown, isManualAmount, rowClass } = getRowVisualState(row);
    const dayDividerClass = tr.dataset?.newDay === '1' ? 'border-t-2 border-indigo-200/80' : '';
    tr.className = `hover:bg-indigo-50/30 transition-colors ${rowClass} ${dayDividerClass}`;

    const nameInput = tr.querySelector('[data-field="name"]');
    if (nameInput) {
        nameInput.className = isOrphan
            ? 'cell-input text-red-600 font-bold text-sm min-w-[110px]'
            : (isUnknown
                ? 'cell-input text-amber-900 font-medium text-sm min-w-[84px]'
                : 'cell-input text-slate-800 font-medium text-sm min-w-[84px]');
        const badge = tr.querySelector('[data-role="unknown-badge"]');
        if (badge && !isUnknown) {
            badge.remove();
        }
    }

    const amountInput = tr.querySelector('[data-field="amount"]');
    if (amountInput) {
        amountInput.classList.toggle('cell-input-warn', isManualAmount);
    }

    const notesInput = tr.querySelector('[data-field="notes"]');
    if (notesInput && document.activeElement !== notesInput) {
        notesInput.value = row.notes || '';
    }
}

function handleTableInlineInput(e) {
    const target = e.target;
    const id = parseInt(target.dataset?.id, 10);
    const field = target.dataset?.field;
    if (!id || !field) return;

    const row = parsedData.find(r => r._id === id);
    if (!row) return;

    if (field === 'amount') {
        const oldAmount = row.amount;
        const raw = target.value.trim();
        const nextAmount = raw === '' ? '0' : String(Math.max(0, parseInt(raw, 10) || 0));
        row.amount = nextAmount;
        if (row.amount2 === oldAmount) {
            row.amount2 = nextAmount;
            const tr = target.closest('tr');
            const amount2Input = tr?.querySelector('[data-field="amount2"]');
            if (amount2Input) amount2Input.value = nextAmount;
        }
        updateTotalAmountBadge();
    } else if (field === 'amount2') {
        const raw = target.value.trim();
        row.amount2 = raw === '' ? '0' : String(Math.max(0, parseInt(raw, 10) || 0));
    } else if (field === 'notes') {
        row.notes = target.value;
    }
}

function handleTableInlineChange(e) {
    const target = e.target;
    const id = parseInt(target.dataset?.id, 10);
    const field = target.dataset?.field;
    if (!id || !field) return;

    const row = parsedData.find(r => r._id === id);
    if (!row) return;
    const tr = target.closest('tr');
    const wasFilteringIssues = filterIssuesOnly;

    if (field === 'name') {
        const trimmed = target.value.trim();
        if (!trimmed) {
            row.name = '（未指定人員）';
            target.value = row.name;
        } else {
            row.name = convertName(trimmed);
            target.value = row.name;
            if (row.name !== '（未指定人員）') {
                row.notes = removeNoteSegments(
                    row.notes,
                    seg => seg === '未分配人員' || seg.startsWith('未建檔姓名')
                );
            }
        }
        syncRowVisuals(tr, row);
        updateFilterIssuesBtn();
        renderAuditBanner(buildLiveAudit(), { preserveToggleState: true });
    } else if (field === 'amount') {
        const oldAmount = row.amount;
        const normalizedNum = Math.max(0, parseInt(target.value, 10) || 0);
        const normalizedStr = String(normalizedNum);
        target.value = normalizedStr;
        row.amount = normalizedStr;
        if (row.amount2 === oldAmount) {
            row.amount2 = normalizedStr;
            const amount2Input = tr?.querySelector('[data-field="amount2"]');
            if (amount2Input) amount2Input.value = normalizedStr;
        }
        if (normalizedNum > 0) {
            row.needsManualCheck = false;
            row.notes = removeNoteSegments(row.notes, seg => seg === '需人工確認金額');
        }
        syncRowVisuals(tr, row);
        updateTotalAmountBadge();
        updateFilterIssuesBtn();
        renderAuditBanner(buildLiveAudit(), { preserveToggleState: true });
    } else if (field === 'amount2') {
        const normalizedNum = Math.max(0, parseInt(target.value, 10) || 0);
        const normalizedStr = String(normalizedNum);
        target.value = normalizedStr;
        row.amount2 = normalizedStr;
    } else if (field === 'paymentStatus') {
        row.paymentStatus = target.value;
    } else if (field === 'notes') {
        row.notes = target.value.trim();
        target.value = row.notes;
        if (!row.notes.includes('需人工確認金額')) {
            row.needsManualCheck = false;
        }
        syncRowVisuals(tr, row);
        updateFilterIssuesBtn();
        renderAuditBanner(buildLiveAudit(), { preserveToggleState: true });
    }

    // 若處於「只看需確認」且最後一筆已修正完成，自動切回顯示全部資料
    if (wasFilteringIssues && parsedData.filter(isIssueRow).length === 0) {
        filterIssuesOnly = false;
        filterData();
    }
}

function handleDownloadCsv() {
    const headers = ['日期', '姓名', '開始時間', '地點', '廠商/單位', '工作內容', '金額', '收款狀態', '備註', '金額2'];
    const rows = filteredData.map(r => [
        r.date, r.name, r.startTime, r.location, r.vendor, r.workContent, r.amount, r.paymentStatus, r.notes, r.amount2
    ].map(c => `"${String(c || '').replace(/"/g, '""')}"`).join(','));

    const blob = new Blob(['\uFEFF' + [headers.join(','), ...rows].join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `排班資料_${new Date().toISOString().split('T')[0]}.csv`;
    a.click();
    URL.revokeObjectURL(url);
}

let copyBtnTimer = null;

/** 將篩選結果轉為 Tab 分隔文字，跨日期時自動插入一行空白列 */
function buildClipboardText(data) {
    const lines = [];
    for (let i = 0; i < data.length; i++) {
        const r = data[i];
        if (i > 0 && r.date !== data[i - 1].date) {
            lines.push('');
        }
        lines.push([
            r.date, r.name, r.startTime, r.location, r.vendor, r.workContent, r.amount, r.paymentStatus, r.notes, r.amount2
        ].join('\t'));
    }
    return lines.join('\n');
}

async function handleCopyToClipboard() {
    const text = buildClipboardText(filteredData);

    try {
        await navigator.clipboard.writeText(text);
        const btn = document.getElementById('copyBtn');
        const defaultHTML = `
            <svg class="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <rect width="14" height="14" x="8" y="8" rx="2" ry="2"></rect>
                <path d="M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2"></path>
            </svg>
            複製`;
        const defaultClass = 'bg-indigo-600 hover:bg-indigo-700 text-white py-2 px-4 rounded-lg text-sm flex items-center gap-1.5 transition-colors shadow-sm font-medium cursor-pointer';

        if (copyBtnTimer) clearTimeout(copyBtnTimer);

        btn.innerHTML = `
            <svg class="w-4 h-4" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <polyline points="20 6 9 17 4 12"></polyline>
            </svg>
            已複製`;
        btn.className = 'bg-emerald-600 hover:bg-emerald-700 text-white py-2 px-4 rounded-lg text-sm flex items-center gap-1.5 transition-colors shadow-sm font-medium cursor-pointer';

        copyBtnTimer = setTimeout(() => {
            btn.innerHTML = defaultHTML;
            btn.className = defaultClass;
            copyBtnTimer = null;
        }, 2000);
    } catch (e) { alert('複製失敗'); }
}

// ==================== 原文與表格定位 ====================

/**
 * 從表格跳轉回左側原文輸入框，直接反白選取對應排班區塊並自動捲動
 * @param {number} startLine - 原文場次起始行號（1-indexed）
 * @param {number} [endLine] - 原文人員結束行號（1-indexed）
 */
function scrollToSource(startLine, endLine) {
    const input = document.getElementById('inputText');
    if (!input || !input.value) return;

    endLine = endLine || startLine;
    const lines = input.value.split('\n');
    if (startLine < 1 || startLine > lines.length) return;

    // 計算目標區塊在整個文字字串中的起點字元位置
    let startIndex = 0;
    for (let i = 0; i < startLine - 1; i++) {
        startIndex += lines[i].length + 1; // +1 計入換行符號 \n
    }

    // 計算目標區塊在整個文字字串中的終點字元位置
    const safeEndLine = Math.min(endLine, lines.length);
    let endIndex = 0;
    for (let i = 0; i < safeEndLine; i++) {
        endIndex += lines[i].length + (i < lines.length - 1 ? 1 : 0);
    }

    // 原生反白聚焦選取
    input.focus();
    input.setSelectionRange(startIndex, endIndex);

    // 計算大略垂直捲動位置，使目標行置中
    const lineHeight = 21;
    const targetScrollTop = Math.max(0, (startLine - 1) * lineHeight - (input.clientHeight / 2) + lineHeight);
    input.scrollTo({
        top: targetScrollTop,
        behavior: 'smooth'
    });
}
