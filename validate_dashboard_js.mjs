import fs from 'node:fs';
import vm from 'node:vm';
const file = new URL('./outputs/wayfair_inventory_dashboard.html', import.meta.url);
const html = fs.readFileSync(file, 'utf8');
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(x => x[1]).join('\n');
new vm.Script(scripts, { filename: 'wayfair-dashboard-inline.js' });
const views = ['overview','inventory','aging','sales','monthly','advertising','price','orders','refunds','imports','audit'];
for (const view of views) if (!html.includes(`data-view="${view}"`)) throw new Error(`Missing view: ${view}`);
const importSources = ['inventory_orders','orders_csv','advertising','price_change','refunds','incident_return','price_competitiveness'];
for (const src of importSources) if (!html.includes(`data-source="${src}"`)) throw new Error(`Missing import: ${src}`);
for (const invariant of ['data-filter-field','data-sort','data-export','SPU / WEL','订单数据.csv 导入','Total Deduction Amount','Wholesale ROAS','MultiChannelManualEntry']) {
  if (!html.includes(invariant)) throw new Error(`Missing invariant: ${invariant}`);
}
console.log('Wayfair dashboard JS syntax and required view/import/filter invariants: PASS');
