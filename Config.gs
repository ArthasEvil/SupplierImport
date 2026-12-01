function loadPortfolioConfig_() {
  const raw = PropertiesService.getScriptProperties().getProperty('PORTFOLIO_CONFIG_JSON');
  if (!raw) throw new Error('Заповніть PORTFOLIO_CONFIG_JSON у властивостях окремого проєкту');
  const config = JSON.parse(raw);
  for (const key of ["SUPPLIER_FEED_URL", "WAREHOUSE_FEED_URL", "COMM_URL", "MAPPING_SHEET_ID"]) {
    if (!config[key] || typeof config[key] !== 'string') throw new Error('Налаштуйте ' + key);
  }
  if (!Array.isArray(config.BLACKLIST) || !Array.isArray(config.PRICING_TIERS) || !config.PRICING_TIERS.length ||
      !Number.isFinite(config.MIN_BUY_PRICE) || !Number.isFinite(config.MAX_BUY_PRICE) || config.MIN_BUY_PRICE >= config.MAX_BUY_PRICE)
    throw new Error('Налаштуйте цінові межі, BLACKLIST і PRICING_TIERS');
  let previous = -Infinity;
  config.PRICING_TIERS.forEach((tier, index) => {
    const max = tier.maxPrice === null ? Infinity : tier.maxPrice;
    if (!(max > previous) || (max === Infinity && index !== config.PRICING_TIERS.length - 1) ||
        !['percent', 'minProfit', 'wholesaleQty', 'wholesaleProfit'].every(key => Number.isFinite(tier[key]) && tier[key] >= 0))
      throw new Error('Некоректний PRICING_TIERS');
    previous = max;
  });
  return config;
}
