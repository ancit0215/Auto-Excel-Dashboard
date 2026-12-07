import type { RawTableInput } from './types';

export interface SampleDatasetEntry {
  id: string;
  name: string;
  description: string;
  rowCountLabel: string;
  build: () => RawTableInput;
}

/** Deterministic PRNG (Mulberry32) so sample datasets and unit tests are 100% reproducible */
function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return function () {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export function generateSalesSampleDataset(): RawTableInput {
  const rand = mulberry32(202601);
  const regions = ['North America', 'Europe', 'Asia Pacific', 'Latin America', 'Middle East'];
  const regionWeights = [1.38, 1.12, 1.24, 0.72, 0.58];
  const categories = ['Enterprise Software', 'Cloud Analytics', 'Hardware Systems', 'Advisory Services'];
  const channels = ['Direct Sales', 'Partner Network', 'Self-Serve Web'];
  const products = [
    'Atlas Core Suite',
    'Meridian BI Server',
    'Pulse Telemetry Edge',
    'Vertex Data Mesh',
    'Nimbus Cold Vault',
    'Cobalt API Gateway',
    'Horizon Ledger Pro',
    'Vector Query Engine',
    'Prism Audit Module',
    'Summit Compute Node',
    'Kestrel Sync Bridge',
    'Strata Backup Kit',
    'Forge CLI License',
    'Beacon Alerting',
    'Orbit Connector Pack',
    'Delta Legacy Support',
  ];

  const rows: Record<string, unknown>[] = [];
  const startYear = 2025;
  let orderCounter = 10001;

  for (let month = 0; month < 12; month++) {
    const seasonalFactor = 1 + month * 0.045 + (month >= 9 ? 0.14 : 0);
    for (let i = 0; i < 15; i++) {
      const day = Math.min(28, 1 + Math.floor(rand() * 27));
      const dateStr = `${startYear}-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      const regionIdx = Math.floor(rand() * regions.length);
      const categoryIdx = Math.floor(rand() * categories.length);
      const channelIdx = Math.floor(rand() * channels.length);
      // Skew product distribution so Top 10 + Others looks realistic
      const productRoll = Math.pow(rand(), 1.65);
      const productIdx = Math.min(products.length - 1, Math.floor(productRoll * products.length));

      const unitsSold = Math.max(1, Math.round((4 + rand() * 32) * regionWeights[regionIdx]));
      const unitPrice = 180 + (products.length - productIdx) * 42 + rand() * 95;
      const discountRate = rand() < 0.12 ? null : Number((0.02 + rand() * 0.14).toFixed(3));
      const effectiveDiscount = discountRate ?? 0;
      const grossRevenue = unitsSold * unitPrice * seasonalFactor;
      const revenue = Number((grossRevenue * (1 - effectiveDiscount)).toFixed(2));
      const marginRate = 0.28 + rand() * 0.26;
      const profit = Number((revenue * marginRate).toFixed(2));

      rows.push({
        order_id: `ORD-${orderCounter++}`,
        order_date: dateStr,
        region: rand() < 0.015 ? null : regions[regionIdx],
        category: categories[categoryIdx],
        sales_channel: channels[channelIdx],
        product_name: products[productIdx],
        units_sold: unitsSold,
        revenue_usd: revenue,
        profit_usd: profit,
        discount_pct: discountRate,
      });
    }
  }

  return {
    fileName: 'sample_sales_data.xlsx',
    sheetName: 'Sales_Transactions',
    headers: [
      'order_id',
      'order_date',
      'region',
      'category',
      'sales_channel',
      'product_name',
      'units_sold',
      'revenue_usd',
      'profit_usd',
      'discount_pct',
    ],
    rows,
  };
}

export function generateSaasMetricsSampleDataset(): RawTableInput {
  const rand = mulberry32(99412);
  const plans = ['Enterprise', 'Growth', 'Business', 'Starter'];
  const planMrrBase = [4200, 1450, 680, 190];
  const segments = ['FinTech', 'Healthcare', 'Manufacturing', 'Logistics', 'Retail Tech', 'Energy'];
  const accountManagers = [
    'Elena Vance',
    'Marcus Reid',
    'Priya Nair',
    'David Kim',
    'Sofia Conti',
    'Jonas Lind',
    'Hannah Brooks',
    'Tariq Al-Mansoor',
    'Claire Dubois',
    'Liam O-Connor',
    'Kenji Sato',
    'Maya Patel',
    'Owen Gallagher',
  ];

  const rows: Record<string, unknown>[] = [];
  let subId = 5000;

  for (let month = 0; month < 12; month++) {
    const growthMultiplier = 1 + month * 0.055;
    for (let i = 0; i < 12; i++) {
      const day = Math.min(28, 2 + Math.floor(rand() * 25));
      const dateStr = `2025-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      const planIdx = Math.floor(Math.pow(rand(), 1.25) * plans.length);
      const segIdx = Math.floor(rand() * segments.length);
      const amIdx = Math.min(accountManagers.length - 1, Math.floor(Math.pow(rand(), 1.4) * accountManagers.length));
      const seats = Math.max(5, Math.round((8 + rand() * 60) * (4 - planIdx) * 0.5));
      const mrr = Number((planMrrBase[planIdx] * growthMultiplier * (0.85 + rand() * 0.45)).toFixed(2));
      const nrr = Number((0.96 + rand() * 0.24).toFixed(3));
      const supportTickets = Math.round(rand() * 14);

      rows.push({
        subscription_id: `SUB-${subId++}`,
        billing_date: dateStr,
        plan_tier: plans[planIdx],
        industry_segment: segments[segIdx],
        account_owner: accountManagers[amIdx],
        active_seats: seats,
        mrr_usd: mrr,
        net_retention_pct: nrr,
        support_tickets: supportTickets,
      });
    }
  }

  return {
    fileName: 'saas_revenue_ledger.csv',
    sheetName: 'Subscriptions',
    headers: [
      'subscription_id',
      'billing_date',
      'plan_tier',
      'industry_segment',
      'account_owner',
      'active_seats',
      'mrr_usd',
      'net_retention_pct',
      'support_tickets',
    ],
    rows,
  };
}

export function generateSupplyChainSampleDataset(): RawTableInput {
  const rand = mulberry32(77315);
  const warehouses = ['Chicago Hub', 'Rotterdam Port', 'Singapore Depot', 'Dallas South', 'Frankfurt Air'];
  const modes = ['Ocean Freight', 'Air Express', 'Rail Intermodal', 'Regional Truck'];
  const carriers = [
    'Maersk Line',
    'DHL Global',
    'Kuehne+Nagel',
    'DB Schenker',
    'FedEx Freight',
    'UPS Supply',
    'CMA CGM',
    'Hapag-Lloyd',
    'Expeditors',
    'C.H. Robinson',
    'Nippon Express',
    'DSV Air & Sea',
    'Geodis Cargo',
    'XPO Logistics',
  ];

  const rows: Record<string, unknown>[] = [];
  let shipId = 80001;

  for (let month = 0; month < 10; month++) {
    for (let i = 0; i < 14; i++) {
      const day = Math.min(28, 1 + Math.floor(rand() * 27));
      const dateStr = `2025-${String(month + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
      const whIdx = Math.floor(rand() * warehouses.length);
      const modeIdx = Math.floor(rand() * modes.length);
      const carrierIdx = Math.min(carriers.length - 1, Math.floor(Math.pow(rand(), 1.45) * carriers.length));
      const weightKg = Number((120 + rand() * 2400).toFixed(1));
      const freightCost = Number((weightKg * (1.2 + modeIdx * 0.9) * (0.9 + rand() * 0.35)).toFixed(2));
      const transitDays = Math.max(1, Math.round(2 + (3 - modeIdx) * 4 + rand() * 5));
      const onTimeRate = Number((0.82 + rand() * 0.17).toFixed(3));

      rows.push({
        shipment_id: `SHP-${shipId++}`,
        dispatch_date: dateStr,
        warehouse: warehouses[whIdx],
        transport_mode: modes[modeIdx],
        carrier_name: carriers[carrierIdx],
        weight_kg: weightKg,
        freight_cost_usd: freightCost,
        transit_days: transitDays,
        on_time_pct: onTimeRate,
      });
    }
  }

  return {
    fileName: 'global_logistics_ops.xlsx',
    sheetName: 'Shipments',
    headers: [
      'shipment_id',
      'dispatch_date',
      'warehouse',
      'transport_mode',
      'carrier_name',
      'weight_kg',
      'freight_cost_usd',
      'transit_days',
      'on_time_pct',
    ],
    rows,
  };
}

export const SAMPLE_DATASETS: SampleDatasetEntry[] = [
  {
    id: 'sales',
    name: 'Global Retail Sales',
    description: '180 multi-region orders with 16 products, revenue, profit, and discounts',
    rowCountLabel: '180 rows · 10 columns',
    build: generateSalesSampleDataset,
  },
  {
    id: 'saas',
    name: 'SaaS Subscription Metrics',
    description: '144 recurring billing records with MRR, plan tiers, seats, and NRR',
    rowCountLabel: '144 rows · 9 columns',
    build: generateSaasMetricsSampleDataset,
  },
  {
    id: 'logistics',
    name: 'Global Supply Chain',
    description: '140 freight dispatches across 5 hubs, 14 carriers, costs, and SLA rates',
    rowCountLabel: '140 rows · 9 columns',
    build: generateSupplyChainSampleDataset,
  },
];
