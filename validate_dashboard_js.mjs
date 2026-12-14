import fs from 'node:fs';
import vm from 'node:vm';
const file = new URL('./outputs/wayfair_inventory_dashboard.html', import.meta.url);
if (!fs.existsSync(file)) {
  const server = fs.readFileSync(new URL('./dashboard_server.py', import.meta.url), 'utf8');
  for (const invariant of ['def dashboard_html_bytes()', '订单明细 CSV 导入', 'def month_key(value):', 'ws.reset_dimensions()', '/api/health', 'saved=save_store(store)']) {
    if (!server.includes(invariant)) throw new Error('Missing server invariant: ' + invariant);
  }
  console.log('Wayfair server-side dashboard UI patch and data-access invariants: PASS');
  process.exit(0);
}
const html = fs.readFileSync(file, 'utf8');
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(x => x[1]).join('\n');
new vm.Script(scripts, { filename: 'wayfair-dashboard-inline.js' });
const views = ['overview','inventory','aging','sales','monthly','advertising','price','orders','refunds','imports','audit'];
for (const view of views) if (!html.includes('data-view="' + view + '"')) throw new Error('Missing view: ' + view);
const importSources = ['inventory_orders','advertising','price_change','refunds','incident_return','price_competitiveness'];
for (const src of importSources) if (!html.includes('data-source="' + src + '"')) throw new Error('Missing import: ' + src);
for (const invariant of ['data-filter-field','data-sort','data-export','SPU / WEL','Total Deduction Amount','Wholesale ROAS','MultiChannelManualEntry']) {
  if (!html.includes(invariant)) throw new Error('Missing invariant: ' + invariant);
}
console.log('Wayfair dashboard JS syntax and required view/import/filter invariants: PASS');
