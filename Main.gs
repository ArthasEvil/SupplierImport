const PORTFOLIO_CONFIG = loadPortfolioConfig_();
const SUPPLIER_FEED_URL = PORTFOLIO_CONFIG.SUPPLIER_FEED_URL;
const COMM_URL = PORTFOLIO_CONFIG.COMM_URL;
const MAPPING_SHEET_ID = PORTFOLIO_CONFIG.MAPPING_SHEET_ID;
const BLACKLIST = PORTFOLIO_CONFIG.BLACKLIST;
const COLUMNS_TO_UPDATE = [8, 12, 13, 15, 16, 30, 37];
const NOTE_COLS = [8, 30];
const MIN_BUY_PRICE = PORTFOLIO_CONFIG.MIN_BUY_PRICE;
const MAX_BUY_PRICE = PORTFOLIO_CONFIG.MAX_BUY_PRICE;
const PRICING_TIERS = PORTFOLIO_CONFIG.PRICING_TIERS.map(t => ({...t, maxPrice: t.maxPrice === null ? Infinity : t.maxPrice}));

function addFeedMenu_() {
  SpreadsheetApp.getUi()
    .createMenu("🔄 Универсальный Фид")
    .addItem("Обновить остатки и цены", "updateFeed")
    .addSeparator()
    .addItem("Настроить автообновление (раз в 4 ч)", "setupTrigger")
    .addItem("Остановить автообновление", "removeTriggers")
    .addToUi();
}

function normKey_(v) {
  return String(v === null || v === undefined ? "" : v).trim().replace("/DR", "");
}

function readCol_(sheet, idx, n) {
  return n ? sheet.getRange(2, idx + 1, n, 1).getValues() : [];
}

function writeIfChanged_(sheet, col1, oldArr, newArr) {
  if (!newArr.length) return;
  if (JSON.stringify(oldArr) === JSON.stringify(newArr)) return;
  sheet.getRange(2, col1, newArr.length, 1).setValues(newArr);
}

function supplierSevenNote_(value) {
  const text = String(value === null || value === undefined ? "" : value).trim();
  if (/(?:^|[;\n])\s*постачальник\s*(?=$|[;\n])/i.test(text)) return text;
  return text ? text + "; Постачальник" : "Постачальник";
}

function markSupplierSevenNotes() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error("Дождитесь окончания обновления SupplierSeven");
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Лист1");
    if (!sheet || sheet.getRange(1, 33).getValue() !== "Особисті_нотатки") throw new Error("Колонка заметок не найдена");
    const n = sheet.getLastRow() - 1;
    if (n <= 0) return;
    const codes = sheet.getRange(2, 1, n, 1).getValues();
    const range = sheet.getRange(2, 33, n, 1);
    const values = range.getValues(), formulas = range.getFormulas();
    let changed = 0, skippedFormulas = 0;
    const output = values.map((r, i) => {
      if (formulas[i][0]) { skippedFormulas++; return [formulas[i][0]]; }
      const current = r[0];
      if (String(codes[i][0] ?? "").trim()) {
        const next = supplierSevenNote_(current);
        if (next !== String(current ?? "")) changed++;
        return [next.startsWith("=") ? "'" + next : next];
      }
      return [typeof current === "string" && current.startsWith("=") ? "'" + current : current];
    });
    range.setValues(output);
    console.log("Постачальник: отмечено строк " + changed + ", формул пропущено " + skippedFormulas);
  } finally { lock.releaseLock(); }
}

function updateFeedUnlocked_() {
  const t0 = Date.now();
  const lap = name => console.log('⏱ ' + name + ': ' + Math.round((Date.now() - t0) / 1000) + ' с');

  const warehouse = loadSupplierSevenWarehouse_();
  lap('склад загружен');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Лист1");

  const mappingMap = {};
  try {
    const mappingSpreadsheet = SpreadsheetApp.openById(MAPPING_SHEET_ID);
    const mappingSheet = mappingSpreadsheet.getSheets()[0];
    const mappingData = mappingSheet.getDataRange().getValues();
    for (let i = 1; i < mappingData.length; i++) {
      const vendorCode = String(mappingData[i][0]).trim();
      const uniqueId = String(mappingData[i][1]).trim();
      if (vendorCode) {
        mappingMap[vendorCode] = uniqueId;
      }
    }
  } catch (e) {
    console.error("Ошибка при доступе к таблице маппинга: " + e.message);
  }

  const promIdMap = {};
  lap('маппинг загружен');

  try {
    const tariffList = [];
    const commSs = SpreadsheetApp.openByUrl(COMM_URL);
    const commRaw = commSs.getSheets()[0].getDataRange().getValues();
    const stopWords = ["для", "та", "набори", "комплекти", "аксесуари", "з", "в", "на", "під", "і"];

    for (let c = 1; c < commRaw.length; c++) {
      let originalName = String(commRaw[c][7] || "").trim();
      let cleanNameArray = originalName.toLowerCase()
        .replace(/[^a-zа-яіїєґ0-9\s]/g, ' ')
        .split(/\s+/)
        .filter(word => word.length > 2 && !stopWords.includes(word));

      let rawRate = commRaw[c][9];
      let rate = 0;
      if (rawRate !== "") {
        if (typeof rawRate === 'number') {
           rate = rawRate > 1 ? rawRate / 100 : rawRate;
        } else {
           let parsed = parseFloat(String(rawRate).replace(',', '.').replace('%', ''));
           rate = parsed > 1 ? parsed / 100 : parsed;
        }
      }

      if (cleanNameArray.length > 0 && !isNaN(rate) && rate > 0) {
        tariffList.push({ keywords: cleanNameArray, rate: rate });
      }
    }
    lap('тарифы загружены');

    console.log("Загрузка основного фида поставщика...");
    const source = fetchSupplierSevenPart_(0);
    const xml = source.text.split("<offers>", 1)[0];

    const catRateMap = {};
    const catRegex = /<category id=["']([^"']+)["'][^>]*>([\s\S]*?)<\/category>/g;
    let catMatch;

    while ((catMatch = catRegex.exec(xml)) !== null) {
      let id = catMatch[1];
      let fullPath = cleanValue(catMatch[2]).toLowerCase();
      let parts = fullPath.split(/[\/>]/);
      let lastPart = parts.pop().trim();
      let xmlLeafWords = lastPart.replace(/[^a-zа-яіїєґ0-9\s]/g, ' ').split(/\s+/).filter(w => w.length > 2);
      let xmlPathWords = fullPath.replace(/[^a-zа-яіїєґ0-9\s]/g, ' ').split(/\s+/).filter(w => w.length > 2);

      let bestRate = 0.30;
      let maxScore = 0;

      for (let tariff of tariffList) {
        let score = 0, matchedWords = 0;
        for (let tWord of tariff.keywords) {
          if (xmlLeafWords.includes(tWord)) { score += 10; matchedWords++; }
          else if (xmlPathWords.includes(tWord)) { score += 3; matchedWords++; }
        }
        if (matchedWords > 0) {
          let coverage = matchedWords / tariff.keywords.length;
          let finalScore = score * coverage;
          if (finalScore > maxScore) { maxScore = finalScore; bestRate = tariff.rate; }
        }
      }
      catRateMap[id] = bestRate;
    }

    const skuCounts = new Map();
    const pendingRows = [];
    let skippedZeroPrice = 0;
    let skippedExpensive = 0;
    const headers = ["Код_товару", "Назва_позиції", "Назва_позиції_укр", "Пошукові_запити", "Пошукові_запити_укр", "Опис", "Опис_укр", "Тип_товару", "Ціна", "Валюта", "Одиниця_виміру", "Мінімальний_обсяг_замовлення", "Оптова_ціна", "Мінімальне_замовлення_опт", "Посилання_зображення", "Наявність", "Кількість", "Номер_групи", "Назва_групи", "Посилання_підрозділу", "Можливість_поставки", "Термін_поставки", "Спосіб_пакування", "Спосіб_пакування_укр", "Унікальний_ідентифікатор", "Ідентифікатор_товару", "Ідентифікатор_підрозділу", "Ідентифікатор_групи", "Виробник", "Країна_виробник", "Знижка", "ID_групи_різновидів", "Особисті_нотатки", "Продукт_на_сайті", "Термін_дії_знижки_від", "Термін_дії_знижки_до", "Ціна_від", "Ярлик", "HTML_заголовок", "HTML_заголовок_укр", "HTML_опис", "HTML_опис_укр", "Код_маркування_(GTIN)", "Номер_пристрою_(MPN)", "Вага,кг", "Ширина,см", "Висота,см", "Довжина,см", "Де_знаходиться_товар"];
    for (let i = 0; i < 24; i++) headers.push("Назва_Характеристики", "Одиниця_виміру_Характеристики", "Значення_Характеристики");

    for (const offer of supplierSevenOffers_(source)) {
      if (BLACKLIST.some(badId => offer.toLowerCase().includes(badId.toLowerCase().trim()))) continue;
      const skuMatch = offer.match(/<vendorCode>([\s\S]*?)<\/vendorCode>/);
      const supplierSku = skuMatch ? cleanValue(skuMatch[1]).trim() : '';
      if (supplierSku) skuCounts.set(supplierSku, (skuCounts.get(supplierSku) || 0) + 1);
      let idM = offer.match(/id=["']([^"']+)["']/);
      if (!idM) continue;

      const pMatch = offer.match(/<price>([\s\S]*?)<\/price>/);
      const buyPrice = pMatch ? Number(cleanValue(pMatch[1]).replace(",", ".")) : NaN;
      if (!Number.isFinite(buyPrice) || buyPrice < MIN_BUY_PRICE) {
        skippedZeroPrice++;
        continue;
      }
      if (buyPrice >= MAX_BUY_PRICE) {
        skippedExpensive++;
        continue;
      }

      const supplierOfferId = idM[1].toString().trim();
      const row = new Array(headers.length).fill("");

      let nameM = offer.match(/<name>([\s\S]*?)<\/name>/);
      if (nameM) row[1] = row[2] = cleanValue(nameM[1]);
      let descM = offer.match(/<description>([\s\S]*?)<\/description>/);
      if (descM) row[5] = cleanValue(descM[1]);
      let vendorM = offer.match(/<vendor>([\s\S]*?)<\/vendor>/);
      if (vendorM) row[28] = cleanValue(vendorM[1]);

      const pics = [];
      const picRegex = /<picture>([\s\S]*?)<\/picture>/g;
      let picM;
      while ((picM = picRegex.exec(offer)) !== null) pics.push(cleanValue(picM[1]));
      if (pics.length > 0) row[14] = pics.join(", ");

      const paramRegex = /<param[^>]*name=["']([^"']+)["'][^>]*>([\s\S]*?)<\/param>/g;
      let prmM, pIdx = 0;
      while ((prmM = paramRegex.exec(offer)) !== null && pIdx < 24) {
        row[49 + (pIdx * 3)] = cleanValue(prmM[1]);
        row[51 + (pIdx * 3)] = cleanValue(prmM[2]); pIdx++;
      }

      row[9] = "UAH"; row[10] = "шт.";

      const tier = getPricingTier(buyPrice);
      const profit = Math.max(tier.minProfit, buyPrice * tier.percent);

      let commission = 0.30;
      let catIdM = offer.match(/<categoryId>([\s\S]*?)<\/categoryId>/);
      if (catIdM) {
        row[17] = cleanValue(catIdM[1]);
        if (catRateMap[catIdM[1]]) commission = catRateMap[catIdM[1]];
      }

      let targetSellingPrice = (buyPrice + profit) / (1 - commission);
      let actual_price = Math.ceil((targetSellingPrice + 10) / 10) * 10 - 1;

      let basePrice = actual_price / 0.8;
      let old_price = Math.ceil(basePrice / 10) * 10 - 1;

      row[8] = old_price;
      row[30] = old_price - actual_price;

      row[12] = "";
      row[13] = "";

      let stock = offer.match(/<quantity_in_stock>([\s\S]*?)<\/quantity_in_stock>/) || offer.match(/<stock_quantity>([\s\S]*?)<\/stock_quantity>/) ||
                  offer.match(/<quantityInStock>([\s\S]*?)<\/quantityInStock>/);
      if (stock) row[16] = cleanValue(stock[1]);
      let avail = offer.match(/available=["']([^"']+)["']/);
      row[15] = avail && avail[1] === "true" ? "+" : "-";
      if (row[15] === "-") row[16] = 0;

      pendingRows.push({supplierOfferId, supplierSku, row, buyPrice});
    }
    console.log("SupplierSeven: parsed " + pendingRows.length + " products");

    const feedMap = new Map();
    const purchaseByCode = new Map();
    for (const {supplierOfferId, supplierSku, row, buyPrice} of pendingRows) {
      applySupplierSevenAvailability_(row, warehouse, supplierSku || supplierOfferId);
      let vendorCodeVal = supplierOfferId;
      let originalVendorCode = "";
      if (supplierSku) {
        originalVendorCode = supplierSku;
        vendorCodeVal = originalVendorCode;
        if (skuCounts.get(originalVendorCode) > 1) {
          vendorCodeVal = `${originalVendorCode}-${supplierOfferId}`;
          row[31] = generateNumericId(originalVendorCode);
        }
      }
      row[0] = vendorCodeVal;

      const promSku = String(vendorCodeVal || '').trim();
      const scopedSku = promSku ? promSku + '-K' : '';
      const finalUniqueId = scopedSku ? (promIdMap[scopedSku] || mappingMap[scopedSku] || '') : '';
      row[24] = finalUniqueId;
      row[25] = "";
      row[32] = supplierSevenNote_(row[32]);

      purchaseByCode.set(normKey_(vendorCodeVal), buyPrice);
      row[32] = supplierMarginNote_(row, buyPrice, row[32]);
      feedMap.set(normKey_(vendorCodeVal), row);
    }
    pendingRows.length = 0;
    if (!feedMap.size) throw new Error('No valid supplier products; sheet not changed');
    lap('фид обработан');

    const sheetCols0 = sheet.getLastColumn();
    const existingHeaders = sheetCols0 ? sheet.getRange(1, 1, 1, sheetCols0).getValues()[0] : [];
    const n0 = Math.max(0, sheet.getLastRow() - 1);
    const codes0 = readCol_(sheet, 0, n0);
    const externals0 = readCol_(sheet, 25, n0);
    const preNotes = NOTE_COLS.map(c => n0 ? sheet.getRange(2, c + 1, n0, 1).getNotes() : []);
    lap('таблица прочитана');

    const lastIndexByKey = new Map();
    const holes = new Set();
    codes0.forEach((r, i) => {
      const key = normKey_(supplierSevenSourceSku_(r[0], externals0[i][0]));
      if (!key) { holes.add(i); return; }
      if (lastIndexByKey.has(key)) holes.add(lastIndexByKey.get(key));
      lastIndexByKey.set(key, i);
    });
    const noteMap = new Map();
    lastIndexByKey.forEach((i, key) => {
      if (!feedMap.has(key)) holes.add(i);
      else noteMap.set(key, NOTE_COLS.map((c, k) => preNotes[k][i][0]));
    });

    let n = n0;
    let codes = codes0;
    let externals = externals0;
    const compacted = holes.size > 0;
    if (compacted) {
      const idx = Array.from(holes).sort((a, b) => a - b);
      const ranges = [];
      let s = idx[0], p = idx[0];
      for (let j = 1; j <= idx.length; j++) {
        const v = idx[j];
        if (v === p + 1) { p = v; continue; }
        ranges.push('A' + (s + 2) + ':A' + (p + 2));
        s = v; p = v;
      }
      for (let k = 0; k < ranges.length; k += 500) {
        sheet.getRangeList(ranges.slice(k, k + 500)).clearContent();
      }
      SpreadsheetApp.flush();
      sheet.getRange(2, 1, n0, sheetCols0).sort({column: 1, ascending: true});
      SpreadsheetApp.flush();
      n = n0 - holes.size;
      const tail = sheet.getRange(n + 2, 1, holes.size, sheetCols0);
      tail.clearContent();
      tail.clearNote();
      SpreadsheetApp.flush();
      codes = readCol_(sheet, 0, n);
      externals = readCol_(sheet, 25, n);
      lap('удалено строк: ' + holes.size);
    }

    const lockOld = NOTE_COLS.map(c => readCol_(sheet, c, n));
    const old24 = readCol_(sheet, 24, n);
    const old31 = readCol_(sheet, 31, n);
    const old32 = readCol_(sheet, 32, n);
    const noteFormulas = n ? sheet.getRange(2, 33, n, 1).getFormulas() : [];

    const lockVals = NOTE_COLS.map(() => []);
    const lockNotes = NOTE_COLS.map(() => []);
    const out24 = [], out31 = [], out32 = [], out1213 = [], out1516 = [], out37 = [];

    for (let i = 0; i < n; i++) {
      const key = normKey_(supplierSevenSourceSku_(codes[i][0], externals[i][0]));
      const row = feedMap.get(key);
      const notes = noteMap.get(key) || [];

      NOTE_COLS.forEach((c, k) => {
        const cur = lockOld[k][i][0];
        const curStr = String(cur === null || cur === undefined ? "" : cur).trim();
        const last = notes[k] ? String(notes[k]).trim() : "";
        if (last !== "" && curStr !== "" && curStr !== last) {
          lockVals[k].push([cur]);
          lockNotes[k].push(["manual_lock"]);
        } else {
          const val = row[c] !== "" ? row[c] : cur;
          lockVals[k].push([val]);
          lockNotes[k].push([String(val)]);
        }
      });

      const u24 = old24[i][0];
      out24.push([u24 === "" || u24 === null || u24 === undefined ? row[24] : u24]);
      const u31 = old31[i][0];
      out31.push([u31 === "" || u31 === null || u31 === undefined ? row[31] : u31]);
      const st = old32[i][0];
      const pricedRow = row.slice();
      NOTE_COLS.forEach((col, index) => { pricedRow[col] = lockVals[index][i][0]; });
      const noteText = supplierMarginNote_(pricedRow, purchaseByCode.get(key), supplierSevenNote_(st));
      out32.push([noteFormulas[i][0] || (noteText.startsWith("=") ? "'" + noteText : noteText)]);

      out1213.push([row[12], row[13]]);
      out1516.push([row[15], row[16]]);
      out37.push([row[37]]);
    }

    const newRows = [];
    feedMap.forEach((row, key) => {
      if (noteMap.has(key) || !/https?:\/\/[^\s,]+/i.test(String(row[14] || ""))) return;
      const product = row.slice();
      const rawSku = String(product[0]).trim();
      product[0] = rawSku + '-K';
      product[25] = 'supplierSeven-' + rawSku;
      newRows.push(product);
    });

    const finalHeaders = [...headers];
    for (let i = headers.length; i < existingHeaders.length; i++) finalHeaders.push(existingHeaders[i]);
    const maxCols = finalHeaders.length;

    const requiredRows = n + newRows.length + 1;
    if (sheet.getMaxColumns() < maxCols) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), maxCols - sheet.getMaxColumns());
    }
    if (sheet.getMaxRows() < requiredRows) {
      sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
    }
    sheet.getRange(1, 1, 1, maxCols).setValues([finalHeaders]).setFontWeight("bold");

    if (n) {
      updateSupplierSevenExistingCodes_(sheet, codes);
      NOTE_COLS.forEach((c, k) => writeIfChanged_(sheet, c + 1, lockOld[k], lockVals[k]));
      writeIfChanged_(sheet, 25, old24, out24);
      writeIfChanged_(sheet, 32, old31, out31);
      writeIfChanged_(sheet, 33, old32, out32);
      sheet.getRange(2, 13, n, 2).setValues(out1213);
      sheet.getRange(2, 16, n, 2).setValues(out1516);
      sheet.getRange(2, 38, n, 1).setValues(out37);
      SpreadsheetApp.flush();
      lap('существующие обновлены: ' + n);

      NOTE_COLS.forEach((c, k) => {
        if (compacted || JSON.stringify(preNotes[k]) !== JSON.stringify(lockNotes[k])) {
          sheet.getRange(2, c + 1, n, 1).setNotes(lockNotes[k]);
        }
      });
      lap('заметки обновлены');
    }

    if (newRows.length) {
      const padded = newRows.map(r => r.length === maxCols ? r : r.concat(new Array(maxCols - r.length).fill("")));
      console.log("SupplierSeven: writing " + padded.length + " new rows");
      sheet.getRange(n + 2, 1, padded.length, maxCols).setValues(padded);

      sheet.getRange(n + 2, 6, padded.length, 2).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
      sheet.setRowHeights(n + 2, padded.length, 21);
      NOTE_COLS.forEach(c => {
        sheet.getRange(n + 2, c + 1, newRows.length, 1).setNotes(newRows.map(r => [String(r[c])]));
      });
      SpreadsheetApp.flush();
      lap('новые добавлены: ' + newRows.length);
    }

    console.log("✅ Синхронизация завершена. Всего: " + (n + newRows.length) +
                ". Новых: " + newRows.length +
                ". Удалено: " + holes.size +
                ". Пропущено из-за нулевой цены: " + skippedZeroPrice +
                ". Пропущено дорогих: " + skippedExpensive);
  } catch (e) {
    if (!e.retrySupplierSevenDownload) console.error("SupplierSeven supplier update failed");
    throw e;
  }
}

function getPricingTier(buyPrice) {
  for (let i = 0; i < PRICING_TIERS.length; i++) {
    if (buyPrice <= PRICING_TIERS[i].maxPrice) return PRICING_TIERS[i];
  }
  return PRICING_TIERS[PRICING_TIERS.length - 1];
}

function cleanValue(val) {
  return val.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1")
            .replace(/&lt;/g, "<")
            .replace(/&gt;/g, ">")
            .replace(/&quot;/g, '"')
            .replace(/&#39;/g, "'")
            .replace(/&amp;/g, "&")
            .trim();
}

function generateNumericId(str) {
  let hash = 5381;
  for (let i = 0; i < str.length; i++) {
    hash = (hash * 33) ^ str.charCodeAt(i);
  }
  return Math.abs(hash >>> 0) % 1000000000;
}

function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'updateFeed') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("updateFeed").timeBased().everyHours(4).create();
  console.log("✅ Автообновление цен и остатков настроено на каждые 4 часа.");
}

function removeTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'updateFeed') ScriptApp.deleteTrigger(t); });
  console.log("⛔ Автоматические триггеры удалены.");
}

function updateFeed() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) { console.log('SupplierSeven operation already running'); return; }
  try {
    const delays = [0, 5000, 12000];
    for (let i = 0; i < delays.length; i++) {
      if (delays[i]) Utilities.sleep(delays[i]);
      try {
        return updateFeedUnlocked_();
      } catch (error) {
        if (!error.retrySupplierSevenDownload || i === delays.length - 1) throw error;
        console.warn('SupplierSeven XML: starting over from byte 0 (' + (i + 2) + '/' + delays.length + '): ' + error.message);
      }
    }
  } finally { lock.releaseLock(); }
}

function onOpen() { addFeedMenu_(); }

function retryableSupplierSevenDownloadError_(message) {
  const error = new Error(message);
  error.retrySupplierSevenDownload = true;
  return error;
}

function fetchSupplierSevenPart_(start, source) {
  const requestEnd = start + 24 * 1024 * 1024 - 1;
  const response = UrlFetchApp.fetch(SUPPLIER_FEED_URL, {
    headers: {Range: 'bytes=' + start + '-' + requestEnd, 'Accept-Encoding': 'identity'},
    muteHttpExceptions: true
  });
  const headers = Object.fromEntries(Object.entries(response.getAllHeaders()).map(([key, value]) => [key.toLowerCase(), String(value)]));
  const range = headers['content-range']?.match(/^bytes (\d+)-(\d+)\/(\d+)$/);
  const status = response.getResponseCode();
  if (status === 429 || status === 416 || status >= 500) {
    throw retryableSupplierSevenDownloadError_('SupplierSeven XML HTTP ' + status + ' at byte ' + start);
  }
  if (status !== 206 || !range || Number(range[1]) !== start) {
    throw new Error('SupplierSeven XML: invalid HTTP byte range at ' + start);
  }
  const end = Number(range[2]);
  const total = Number(range[3]);
  const version = headers.etag || headers['last-modified'] || '';
  if (end !== Math.min(requestEnd, total - 1) || (source && (source.total !== total || source.version !== version))) {
    throw retryableSupplierSevenDownloadError_('SupplierSeven XML changed during download');
  }
  console.log('SupplierSeven XML: ' + Math.round((end + 1) * 100 / total) + '% received');
  return {text: response.getContentText('UTF-8'), end, total, version};
}

function* supplierSevenOffers_(first) {
  const overlap = 1024 * 1024;
  let part = first;
  let previousOffer = '';
  let count = 0;
  while (true) {
    let text = part.text;
    if (previousOffer) {
      const position = text.indexOf(previousOffer);
      const closing = position < 0 ? -1 : text.indexOf('</offer>', position + previousOffer.length);
      if (closing < 0) throw retryableSupplierSevenDownloadError_('SupplierSeven XML: missing overlap offer at byte ' + (part.end + 1));
      text = text.slice(closing + '</offer>'.length);
    }
    const entries = /(<offer\s[^>]*>)[\s\S]*?<\/offer>/g;
    let match;
    let offset = 0;
    while ((match = entries.exec(text)) !== null) {
      if (/<offer\s/.test(match[0].slice(1))) throw new Error('SupplierSeven XML: malformed offer');
      yield match[0];
      previousOffer = match[1];
      offset = entries.lastIndex;
      count++;
    }
    const tail = text.slice(offset);
    if (part.end + 1 === part.total) {
      if (!count || /<offer\s/.test(tail) || !/<\/offers>\s*<\/shop>\s*<\/yml_catalog>\s*$/.test(tail)) throw new Error('SupplierSeven XML: incomplete catalog');
      return;
    }
    if (!offset || tail.length > overlap / 8) throw new Error('SupplierSeven XML: no offer boundary in range');
    part = fetchSupplierSevenPart_(part.end + 1 - overlap, first);
  }
}

function loadSupplierSevenWarehouse_() {
  const response = UrlFetchApp.fetch(PORTFOLIO_CONFIG.WAREHOUSE_FEED_URL);
  const xml = response.getContentText('UTF-8');
  if (!/<\/catalog>\s*$/.test(xml)) throw new Error('SupplierSeven warehouse feed incomplete');
  const result = new Map();
  for (const match of xml.matchAll(/<offer>([\s\S]*?)<\/offer>/g)) {
    const field = tag => match[1].match(new RegExp('<' + tag + '>([\\s\\S]*?)</' + tag + '>'))?.[1]?.trim();
    const sku = field('prom_kod');
    const stock = Number(field('quantity_in_stock'));
    const reserve = Number(field('reserve'));
    const remainder = Number(field('remainder'));
    if (sku && Number.isFinite(stock) && Number.isFinite(reserve) && Number.isFinite(remainder)) {
      result.set(sku, {stock:Math.max(0, stock - reserve), remainder});
    }
  }
  if (!result.size) throw new Error('SupplierSeven warehouse feed has no valid stock');
  return result;
}

function applySupplierSevenAvailability_(row, warehouse, sku) {
  const item = warehouse.get(String(sku || row[0]).replace(/\/DR$/i, '').trim());
  row[16] = '';
  row[37] = 'Склад не підтверджено';
  if (!item) { row[15] = '-'; return; }
  if (item.stock > 0) {
    row[15] = '+';
    row[16] = item.stock;
    row[37] = 'На складі SupplierSeven';
    return;
  }
  if (item.remainder <= 0) {
    row[15] = '-';
    row[16] = 0;
    row[37] = 'Немає на складі та під замовлення';
    return;
  }
  row[15] = '!';
  row[37] = 'Постачальник 1–3 дні';
}

function syncSupplierSevenWarehouse() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error('SupplierSeven update is running, retry stock sync later');
  try {
    const warehouse = loadSupplierSevenWarehouse_();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Лист1');
    const count = sheet.getLastRow() - 1;
    if (count < 1) throw new Error('SupplierSeven product sheet empty');
    const identities = sheet.getRange(2,1,count,2).getDisplayValues();
    const externalIds = sheet.getRange(2, 26, count, 1).getDisplayValues();
    const states = identities.map((row, i) => {
      applySupplierSevenAvailability_(row, warehouse, supplierSevenSourceSku_(row[0], externalIds[i][0]));
      return [row[15], row[16]];
    });
    const labels = identities.map(row => [row[37]]);
    sheet.getRange(2,16,count,2).setValues(states);
    sheet.getRange(2,38,count,1).setValues(labels);
    sheet.getRange(1,38).setValue('Ярлик');
    console.log(JSON.stringify(states.reduce((counts,row) => { counts[row[0]]=(counts[row[0]]||0)+1; return counts; },{})));
  } finally { lock.releaseLock(); }
}
function supplierMarginNote_(row, purchasePrice, currentNotes) {
  const current = String(currentNotes ?? '');
  const currency = String(row[9] || 'UAH').trim().toUpperCase();
  const price = Number(String(row[8]).trim().replace(',', '.'));
  const discountText = String(row[30] || '').trim().replace(',', '.');
  const discount = discountText.endsWith('%')
    ? price * Number(discountText.slice(0, -1)) / 100
    : Number(discountText);
  if (currency !== 'UAH' || !Number.isFinite(purchasePrice) || purchasePrice <= 0 ||
      !Number.isFinite(price) || price <= 0 || !Number.isFinite(discount)) return current;

  const amount = Number((price - discount - purchasePrice).toFixed(2));
  const generated = /^-?\d+(?:\.\d+)? uah supplierSeven$/i;
  const labels = current.split(',').map(label => label.trim())
    .filter(label => label && !generated.test(label));
  return [...new Set(labels), amount + ' uah supplierSeven'].join(', ');
}

function supplierSevenSourceSku_(value, externalId) {
  const sku = String(value ?? '').trim();
  const raw = sku.slice(0, -2);
  return sku.endsWith('-K') && raw && (!/\p{L}/u.test(raw) || String(externalId ?? '').trim() === 'supplierSeven-' + raw) ? raw : sku;
}

function addSupplierSuffixToExistingSkus() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Supplier update is running; retry migration after it finishes');
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Лист1');
    if (sheet.getRange('A1').getValue() !== 'Код_товару') throw new Error('Unexpected SKU column');
    const count = sheet.getLastRow() - 1;
    if (count < 1) return;
    const range = sheet.getRange(2, 1, count, 1);
    const values = range.getValues();
    const displayed = range.getDisplayValues();
    const formulas = range.getFormulas();
    const codes = new Set(displayed.map(([value]) => value.trim().toUpperCase()));
    let changed = 0, skippedFormulas = 0, conflicts = 0;
    const result = values.map(([value], index) => {
      const sku = displayed[index][0].trim();
      const formula = formulas[index][0];
      if (sku && /[0-9]/.test(sku) && !/\p{L}/u.test(sku) && !(value instanceof Date)) {
        if (formula) { skippedFormulas++; return [formula]; }
        const next = sku + '-K';
        if (codes.has(next.toUpperCase())) { conflicts++; return [value]; }
        codes.add(next.toUpperCase());
        changed++;
        return [next];
      }
      return [formula || (typeof value === 'string' && value.startsWith('=') ? "'" + value : value)];
    });
    if (changed) { range.setValues(result); SpreadsheetApp.flush(); }
    console.log('SKU migration -K: ' + changed + ' changed, ' + conflicts + ' collisions, ' + skippedFormulas + ' formulas skipped');
  } finally { lock.releaseLock(); }
}

function updateSupplierSevenExistingCodes_(sheet, codes) {
  const needsSuffix = value => {
    const sku = String(value ?? '').trim();
    return /[0-9]/.test(sku) && !/\p{L}/u.test(sku) && !(value instanceof Date);
  };
  if (!codes.some(([value]) => needsSuffix(value))) return;
  const range = sheet.getRange(2, 1, codes.length, 1);
  const displayed = range.getDisplayValues();
  const formulas = range.getFormulas();
  const occupied = new Set(displayed.map(([code]) => code.trim().toUpperCase()));
  const next = codes.map(([value], i) => {
    const formula = formulas[i][0];
    if (formula) return [formula];
    const candidate = displayed[i][0].trim() + '-K';
    if (needsSuffix(value) && !occupied.has(candidate.toUpperCase())) {
      occupied.add(candidate.toUpperCase());
      return [candidate];
    }
    return [typeof value === 'string' && value.startsWith('=') ? "'" + value : value];
  });
  range.setValues(next);
}
