import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const output = resolve(root, "src/data/pharmacy-scenarios.json");
const asOf = "2026-12-03";
const categories = [
  "Pain relief", "Vitamins", "Cold & flu", "Digestive health",
  "First aid", "Personal care", "Prescription", "Wellness",
];
const suppliers = ["MediCore", "Northstar Health", "Everwell Labs", "Cedar Pharmacy Supply", "Asterion Medical", "Brightleaf Distribution"];
const medicineNames = [
  "Paracetamol 500 mg", "Ibuprofen 200 mg", "Cetirizine 10 mg", "Vitamin C 1000 mg",
  "Daily Multivitamin", "Zinc 25 mg", "Cough Relief Syrup", "Throat Lozenges",
  "Saline Nasal Spray", "Antacid Tablets", "Probiotic Capsules", "Oral Rehydration Salts",
  "Adhesive Bandages", "Antiseptic Solution", "Digital Thermometer", "Medical Face Masks",
  "Prescription A", "Prescription B", "Prescription C", "Prescription D",
  "Aloe Skin Gel", "Moisturizing Lotion", "Hand Sanitizer", "Sunscreen SPF 50",
  "Omega 3 Softgels", "Sleep Support", "Magnesium 250 mg", "Iron 18 mg",
  "Cold Compress Pack", "Elastic Support Wrap", "Eye Drops", "Hydration Electrolytes",
];
const scenarioSettings = {
  steady: { label: "Steady demand", demand: 1, stock: 1, description: "A stable operating month with normal replenishment." },
  surge: { label: "Demand surge", demand: 1.55, stock: 0.82, description: "Higher demand increases sales and lowers available stock." },
  delay: { label: "Supplier delay", demand: 1.08, stock: 0.62, description: "Delayed replenishment creates stock pressure across key items." },
};

function random(seed) {
  let state = seed >>> 0;
  return () => {
    state += 0x6D2B79F5;
    let value = state;
    value = Math.imul(value ^ value >>> 15, value | 1);
    value ^= value + Math.imul(value ^ value >>> 7, value | 61);
    return ((value ^ value >>> 14) >>> 0) / 4294967296;
  };
}

function dateRange(start, end) {
  const days = [];
  for (const cursor = new Date(`${start}T12:00:00Z`); cursor <= new Date(`${end}T12:00:00Z`); cursor.setUTCDate(cursor.getUTCDate() + 1)) {
    days.push(cursor.toISOString().slice(0, 10));
  }
  return days;
}

function buildScenario(key, setting) {
  const seed = Array.from(key).reduce((sum, char) => sum + char.charCodeAt(0), 913);
  const next = random(seed);
  const products = medicineNames.map((name, index) => ({
    sku: `MED-${String(index + 1).padStart(4, "0")}`,
    name,
    category: categories[Math.floor(index / 4)],
    supplier: suppliers[index % suppliers.length],
    unitPrice: Number((5 + next() * 80).toFixed(2)),
    reorderLevel: 18 + Math.floor(next() * 18),
    openingStock: 65 + Math.floor(next() * 120),
    expiryDate: index % 9 === 0
      ? `2026-${String(8 + index % 4).padStart(2, "0")}-${String(4 + index % 22).padStart(2, "0")}`
      : `2027-${String(1 + index % 12).padStart(2, "0")}-${String(5 + index % 22).padStart(2, "0")}`,
  }));
  const productBySku = new Map(products.map(product => [product.sku, product]));
  const sales = [];
  const stockBySku = new Map(products.map(product => [product.sku, Math.max(0, Math.round(product.openingStock * setting.stock))]));
  let saleNumber = 1;

  for (const date of dateRange("2026-07-01", asOf)) {
    const weekday = new Date(`${date}T12:00:00Z`).getUTCDay();
    const transactions = date === asOf ? 2 : 4 + Math.floor(next() * 6);
    for (let count = 0; count < transactions; count += 1) {
      const product = products[Math.floor(next() * products.length)];
      const quantity = 1 + Math.floor(next() * 3 * setting.demand);
      const totalPrice = Number((quantity * product.unitPrice).toFixed(2));
      const hour = 8 + Math.floor(next() * 13);
      sales.push({
        id: `RX-${String(saleNumber++).padStart(6, "0")}`,
        date,
        time: `${String(hour).padStart(2, "0")}:${String(Math.floor(next() * 60)).padStart(2, "0")}`,
        productSku: product.sku,
        productName: product.name,
        category: product.category,
        quantity,
        unitPrice: product.unitPrice,
        totalPrice,
        payment: ["Card", "Cash", "UPI"][Math.floor(next() * 3)],
        weekday,
      });
      stockBySku.set(product.sku, Math.max(0, stockBySku.get(product.sku) - quantity));
    }
  }

  if (key === "delay") {
    for (const product of products.filter((_, index) => index % 4 === 0)) {
      stockBySku.set(product.sku, Math.max(0, Math.round(stockBySku.get(product.sku) * 0.35)));
    }
  }

  const inventory = products.map(product => ({
    sku: product.sku,
    name: product.name,
    category: product.category,
    supplier: product.supplier,
    stock: stockBySku.get(product.sku),
    reorderLevel: product.reorderLevel,
    expiryDate: product.expiryDate,
    unitPrice: product.unitPrice,
  }));
  const monthKeys = [...new Set(sales.map(sale => sale.date.slice(0, 7)))];
  const monthlyInventory = monthKeys.map((month, monthIndex) => {
    const monthSales = sales.filter(sale => sale.date.startsWith(month));
    const monthsLeft = monthKeys.length - monthIndex - 1;
    const expected = products.map(product => {
      const productSales = monthSales.filter(sale => sale.productSku === product.sku).reduce((sum, sale) => sum + sale.quantity, 0);
      const currentStock = stockBySku.get(product.sku);
      return Math.max(0, currentStock + Math.round(productSales * monthsLeft / Math.max(1, setting.demand)));
    });
    const availableCategories = new Set(products.filter((_, index) => expected[index] > 0).map(product => product.category)).size;
    return {
      month,
      sales: Number(monthSales.reduce((sum, sale) => sum + sale.totalPrice, 0).toFixed(2)),
      availableCategories,
      lowStock: products.filter((product, index) => expected[index] > 0 && expected[index] <= product.reorderLevel).length,
      expired: products.filter(product => product.expiryDate < `${month}-01`).length,
      stockUnits: expected.reduce((sum, stock) => sum + stock, 0),
    };
  });

  return {
    label: setting.label,
    description: setting.description,
    asOf,
    categories,
    products,
    inventory,
    sales,
    monthlyInventory,
    suppliers: suppliers.map((name, index) => ({ id: `SUP-${String(index + 1).padStart(3, "0")}`, name })),
    users: Array.from({ length: 24 }, (_, index) => ({ id: `USR-${String(index + 1).padStart(3, "0")}`, role: index < 5 ? "Manager" : "Pharmacy team" })),
  };
}

await mkdir(dirname(output), { recursive: true });
const dataset = {
  datasetType: "generated-scenario-preview",
  currency: "USD",
  asOf,
  scenarios: Object.fromEntries(Object.entries(scenarioSettings).map(([key, setting]) => [key, buildScenario(key, setting)])),
};
await writeFile(output, `${JSON.stringify(dataset)}\n`, "utf8");
console.log(`Wrote ${output} with ${Object.values(dataset.scenarios).reduce((sum, scenario) => sum + scenario.sales.length, 0)} sales rows across three scenarios.`);
