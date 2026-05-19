import fs from "node:fs/promises";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";
import { dataset, lookupMaps } from "./dataset.mjs";

const maps = lookupMaps(dataset);
const workbook = Workbook.create();

function colLabel(n) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function writeSheet(name, headers, rows, widths = []) {
  const sheet = workbook.worksheets.add(name);
  const matrix = [headers, ...rows.map((row) => headers.map((h) => row[h] ?? ""))];
  const end = `${colLabel(headers.length)}${matrix.length}`;
  sheet.getRange(`A1:${end}`).values = matrix;
  const header = sheet.getRange(`A1:${colLabel(headers.length)}1`);
  header.format.fill.color = "#1e2849";
  header.format.font.color = "#ffffff";
  header.format.font.bold = true;
  header.format.wrapText = true;
  sheet.getRange(`A1:${end}`).format.wrapText = true;
  widths.forEach((w, idx) => {
    sheet.getRange(`${colLabel(idx + 1)}:${colLabel(idx + 1)}`).format.columnWidthPx = w;
  });
  sheet.freezePanes.freezeRows(1);
  return sheet;
}

const salesRows = dataset.sales.map(([partnerId, clientId, period, source, productId, status, revenueM, marginM, direction, comment], idx) => {
  const product = maps.products[productId];
  const vendor = maps.vendors[product.vendorId];
  return {
    deal_id: `d${String(idx + 1).padStart(3, "0")}`,
    partner_id: partnerId,
    partner: maps.partners[partnerId].name,
    client_id: clientId,
    client: maps.clients[clientId].name,
    industry: maps.clients[clientId].industry,
    period,
    source,
    vendor: vendor.name,
    product: product.name,
    category: product.category,
    status,
    revenue_m_rub: revenueM,
    margin_m_rub: marginM,
    direction,
    comment
  };
});

function scoreHypothesis(h) {
  const potentialScore = Math.min(5, Math.max(1, Math.round(h.potentialM / 6)));
  const probabilityScore = h.source.includes("Воронка") ? 5 : h.source.includes("Axoft") ? 4 : h.source.includes("партнёр") || h.source.includes("Партнёр") ? 3 : 4;
  const urgencyScore = h.reason.includes("КИИ") || h.reason.includes("пилот") || h.reason.includes("Открытая") ? 5 : h.priority === 1 ? 4 : 3;
  const simplicityScore = h.role === "partner" ? 5 : h.role === "security" ? 4 : h.role === "infra" ? 4 : 3;
  const strategicScore = h.role === "industry" || h.reason.includes("КИИ") || h.reason.includes("DevSecOps") ? 5 : 4;
  const score = Math.round((potentialScore * 0.3 + probabilityScore * 0.25 + urgencyScore * 0.2 + simplicityScore * 0.1 + strategicScore * 0.15) * 20);
  return { potentialScore, probabilityScore, urgencyScore, simplicityScore, strategicScore, score };
}

const productRows = dataset.products.map((p) => ({
  product_id: p.id,
  vendor_id: p.vendorId,
  vendor: maps.vendors[p.vendorId].name,
  product: p.name,
  category: p.category,
  primary_role: maps.roles[p.role]?.name || p.role,
  source_id: maps.vendors[p.vendorId].sourceId,
  source_url: maps.sources[maps.vendors[p.vendorId].sourceId]?.url || ""
}));

const vendorRows = dataset.vendors.map((v) => ({
  vendor_id: v.id,
  vendor: v.name,
  area: v.area,
  source_id: v.sourceId,
  source_title: maps.sources[v.sourceId]?.title || "",
  source_url: maps.sources[v.sourceId]?.url || ""
}));

const promoRows = dataset.promotions.map((p) => ({
  promo_id: p.id,
  role: maps.roles[p.role].name,
  vendor: maps.vendors[p.vendorId].name,
  product: maps.products[p.productId].name,
  type: p.type,
  title: p.title,
  valid_to: p.validTo,
  condition: p.condition,
  ask_vendor: p.askVendor,
  business_value: p.value
}));

const hypothesisRows = dataset.hypotheses.map((h) => ({
  hypothesis_id: h.id,
  partner: maps.partners[h.partnerId].name,
  role: maps.roles[h.role].name,
  client: maps.clients[h.clientId].name,
  industry: maps.clients[h.clientId].industry,
  vendor: maps.vendors[maps.products[h.productId].vendorId].name,
  product: maps.products[h.productId].name,
  priority: h.priority,
  potential_m_rub: h.potentialM,
  score_total: scoreHypothesis(h).score,
  score_potential: scoreHypothesis(h).potentialScore,
  score_probability: scoreHypothesis(h).probabilityScore,
  score_urgency: scoreHypothesis(h).urgencyScore,
  score_simplicity: scoreHypothesis(h).simplicityScore,
  score_strategic: scoreHypothesis(h).strategicScore,
  source: h.source,
  reason: h.reason,
  use_case: h.useCase || "",
  trigger: h.trigger || "",
  decision_maker: h.decisionMaker || "",
  first_step: h.firstStep || "",
  why_partner_can_sell: h.whyPartner || "",
  why_client_ready: h.whyClient || "",
  avoid: h.avoid || ""
}));

const qualityRows = dataset.partners.map((p) => {
  const deals = salesRows.filter((d) => d.partner_id === p.id);
  const sourceTypes = new Set(deals.map((d) => d.source)).size;
  const clientIds = new Set(deals.map((d) => d.client_id));
  const productCompleteness = Math.round(deals.filter((d) => d.vendor && d.product && d.category).length / Math.max(1, deals.length) * 100);
  const sourceCoverage = Math.round(sourceTypes / 4 * 100);
  const partnerFileCoverage = Math.round(deals.filter((d) => d.source === "Партнёр").length / Math.max(1, deals.length) * 100);
  const pipelineCoverage = Math.round(deals.filter((d) => d.status !== "Закрыта").length / Math.max(1, deals.length) * 100);
  const overall = Math.round(productCompleteness * 0.35 + sourceCoverage * 0.2 + partnerFileCoverage * 0.2 + pipelineCoverage * 0.25);
  return {
    partner_id: p.id,
    partner: p.name,
    records: deals.length,
    unique_clients: clientIds.size,
    product_completeness_pct: productCompleteness,
    source_coverage_pct: sourceCoverage,
    partner_file_coverage_pct: partnerFileCoverage,
    pipeline_coverage_pct: pipelineCoverage,
    overall_quality_pct: overall,
    recommendation: overall >= 75 ? "Можно использовать для встречи" : "Нужна ручная сверка ключевых клиентов"
  };
});

const reconciliationRows = dataset.partners.flatMap((p) => {
  const deals = salesRows.filter((d) => d.partner_id === p.id);
  const byClient = {};
  deals.forEach((d) => (byClient[d.client_id] ||= []).push(d));
  return Object.entries(byClient).map(([clientId, items]) => {
    const axoft = items.filter((d) => d.source === "Axoft").reduce((s, d) => s + d.revenue_m_rub, 0);
    const partner = items.filter((d) => d.source === "Партнёр").reduce((s, d) => s + d.revenue_m_rub, 0);
    const external = items.filter((d) => d.source === "Внешний источник").reduce((s, d) => s + d.revenue_m_rub, 0);
    const pipeline = items.filter((d) => !["Axoft", "Партнёр", "Внешний источник"].includes(d.source)).reduce((s, d) => s + d.revenue_m_rub, 0);
    let status = "Совпадает частично";
    if (partner > 0 && axoft === 0) status = "Есть у партнёра, нет у Axoft";
    if (axoft > 0 && partner === 0 && external === 0) status = "Есть у Axoft, нет файла партнёра";
    if (external > 0) status = "Есть внешний сигнал";
    return {
      partner: p.name,
      client: maps.clients[clientId].name,
      industry: maps.clients[clientId].industry,
      axoft_m_rub: axoft,
      partner_file_m_rub: partner,
      external_signal_m_rub: external,
      pipeline_m_rub: pipeline,
      reconciliation_status: status,
      suggested_action: status === "Есть у партнёра, нет у Axoft" ? "Обсудить возврат оборота через Axoft" : status === "Есть внешний сигнал" ? "Проверить тендер/новость и назначить владельца" : "Подтвердить актуальность на встрече"
    };
  });
});

const partnerSummary = dataset.partners.map((p) => {
  const deals = salesRows.filter((d) => d.partner_id === p.id);
  const closed = deals.filter((d) => d.status === "Закрыта");
  const pipeline = deals.filter((d) => d.status !== "Закрыта");
  const hypotheses = dataset.hypotheses.filter((h) => h.partnerId === p.id);
  return {
    partner_id: p.id,
    partner: p.name,
    city: p.city,
    type: p.type,
    manager: p.manager,
    focus: p.focus,
    total_partner_revenue_m_rub: p.revenueM,
    axoft_share_pct: p.axoftSharePct,
    closed_axoft_revenue_m_rub: closed.filter((d) => d.source === "Axoft").reduce((s, d) => s + d.revenue_m_rub, 0),
    partner_other_sources_m_rub: deals.filter((d) => d.source === "Партнёр").reduce((s, d) => s + d.revenue_m_rub, 0),
    pipeline_m_rub: pipeline.reduce((s, d) => s + d.revenue_m_rub, 0),
    hypothesis_potential_m_rub: hypotheses.reduce((s, h) => s + h.potentialM, 0)
  };
});

writeSheet("00_Сводка", [
  "partner_id", "partner", "city", "type", "manager", "focus",
  "total_partner_revenue_m_rub", "axoft_share_pct", "closed_axoft_revenue_m_rub",
  "partner_other_sources_m_rub", "pipeline_m_rub", "hypothesis_potential_m_rub"
], partnerSummary, [70, 220, 120, 150, 150, 260, 130, 110, 140, 140, 120, 140]);

writeSheet("01_Партнёры", [
  "id", "name", "city", "type", "revenueM", "axoftSharePct", "manager", "focus"
], dataset.partners, [70, 220, 130, 160, 110, 110, 160, 280]);

writeSheet("02_Клиенты", [
  "id", "name", "industry", "city", "employees", "tags"
], dataset.clients, [70, 240, 140, 140, 100, 260]);

writeSheet("03_Сделки_и_воронка", [
  "deal_id", "partner", "client", "industry", "period", "source", "vendor", "product",
  "category", "status", "revenue_m_rub", "margin_m_rub", "direction", "comment"
], salesRows, [70, 220, 240, 130, 90, 120, 180, 220, 160, 110, 100, 100, 130, 320]);

writeSheet("04_Вендоры", [
  "vendor_id", "vendor", "area", "source_id", "source_title", "source_url"
], vendorRows, [90, 190, 190, 110, 280, 420]);

writeSheet("05_Продукты", [
  "product_id", "vendor", "product", "category", "primary_role", "source_url"
], productRows, [110, 190, 240, 180, 180, 420]);

writeSheet("06_Спецакции", [
  "promo_id", "role", "vendor", "product", "type", "title", "valid_to", "condition", "ask_vendor", "business_value"
], promoRows, [80, 180, 170, 230, 120, 300, 100, 300, 240, 260]);

writeSheet("07_Гипотезы", [
  "hypothesis_id", "partner", "role", "client", "industry", "vendor", "product",
  "priority", "potential_m_rub", "score_total", "score_potential", "score_probability",
  "score_urgency", "score_simplicity", "score_strategic", "source", "reason",
  "use_case", "trigger", "decision_maker", "first_step", "why_partner_can_sell",
  "why_client_ready", "avoid"
], hypothesisRows, [90, 220, 180, 240, 130, 170, 220, 80, 110, 90, 90, 90, 90, 90, 90, 150, 420, 300, 280, 220, 300, 320, 320, 280]);

writeSheet("08_Источники", [
  "id", "title", "url"
], dataset.sources, [110, 420, 520]);

writeSheet("09_Качество_данных", [
  "partner_id", "partner", "records", "unique_clients", "product_completeness_pct",
  "source_coverage_pct", "partner_file_coverage_pct", "pipeline_coverage_pct",
  "overall_quality_pct", "recommendation"
], qualityRows, [90, 220, 90, 100, 130, 130, 140, 130, 130, 280]);

writeSheet("10_Сверка_источников", [
  "partner", "client", "industry", "axoft_m_rub", "partner_file_m_rub",
  "external_signal_m_rub", "pipeline_m_rub", "reconciliation_status", "suggested_action"
], reconciliationRows, [220, 240, 130, 100, 120, 140, 110, 190, 280]);

const outDir = "data";
await fs.mkdir(outDir, { recursive: true });
await fs.writeFile(`${outDir}/meeting_prep_dataset.js`, `window.AX_DATA = ${JSON.stringify(dataset, null, 2)};\n`, "utf8");
await fs.writeFile(`${outDir}/meeting_prep_dataset.json`, `${JSON.stringify(dataset, null, 2)}\n`, "utf8");
const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(`${outDir}/axoft_meeting_prep_dataset.xlsx`);

console.log("Generated data/meeting_prep_dataset.js, data/meeting_prep_dataset.json, data/axoft_meeting_prep_dataset.xlsx");
