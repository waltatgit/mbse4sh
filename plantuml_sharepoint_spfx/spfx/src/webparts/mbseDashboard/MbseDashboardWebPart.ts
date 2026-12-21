import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';

export interface IMbseDashboardWebPartProps {
  configUrl: string;
}
interface Chart {
  list: string; type: string; field: string; title: string;
  aggregation?: string; lookupTarget?: string; lookupKey?: string;
  lookupDisplay?: string;
  parentField?: string; idField?: string; labelField?: string;
  layout?: string; orientation?: string; expandLevel?: number;
  allowExpandCollapse?: boolean; showRoot?: boolean; showNodeCount?: boolean;
  showSearch?: boolean; showTooltip?: boolean; tooltipFields?: string[];
  allowMultipleRoots?: boolean; allowOrphans?: boolean; maxDepth?: number;
}
interface Config { schemaVersion: number; charts: Chart[]; }
type Row = Record<string, unknown>;

/** SharePoint-native dashboard, no Power BI or external charting libraries. */
export default class MbseDashboardWebPart extends BaseClientSideWebPart<IMbseDashboardWebPartProps> {
  private readonly cache = new Map<string, Promise<Row[]>>();

  private async getJson(url: string): Promise<any> {
    const response = await this.context.spHttpClient.get(
      url, SPHttpClient.configurations.v1,
      { headers: [['accept', 'application/json;odata.metadata=none']] });
    if (!response.ok) {
      throw new Error(`SharePoint HTTP ${response.status}: ${url}`);
    }
    return response.json();
  }

  private async listRows(list: string): Promise<Row[]> {
    if (!this.cache.has(list)) {
      this.cache.set(list, this.fetchRows(list));
    }
    return this.cache.get(list)!;
  }

  private async fetchRows(list: string): Promise<Row[]> {
    const site = this.context.pageContext.web.absoluteUrl;
    const escaped = list.replace(/'/g, "''");
    let url: string | undefined = `${site}/_api/web/lists/getbytitle('${escaped}')/items?$top=5000`;
    const rows: Row[] = [];
    while (url) {
      const response = await this.getJson(url);
      rows.push(...(response.value || response.d?.results || []));
      url = response['@odata.nextLink'] || response['odata.nextLink'] || response.d?.__next;
      if (rows.length > 100000) throw new Error(`List ${list} exceeds dashboard limit of 100,000 items`);
    }
    return rows;
  }

  private async labels(chart: Chart, rows: Row[]): Promise<string[]> {
    const raw = rows.map(row => row[chart.field]);
    if (!chart.lookupTarget) return raw.map(v => v == null ? '' : String(v));
    const targets = await this.listRows(chart.lookupTarget);
    const byId = new Map<string, string>();
    for (const target of targets) {
      const display = chart.lookupDisplay && target[chart.lookupDisplay] != null
        ? String(target[chart.lookupDisplay]) : String(target[chart.lookupKey || 'Title'] || target.Id);
      byId.set(String(target.Id || target.ID), display);
    }
    return rows.map((row, i) => {
      const id = row[chart.field + 'Id'] || row[chart.field + 'ID'];
      return id != null ? (byId.get(String(id)) || `Unknown (${id})`) : String(raw[i] || '');
    });
  }

  private bucket(value: string, unit: string): string {
    const d = new Date(value);
    if (isNaN(d.getTime())) return '';
    const year = d.getUTCFullYear();
    const month = d.getUTCMonth() + 1;
    if (unit === 'year') return String(year);
    if (unit === 'quarter') return `${year}-Q${Math.floor((month - 1) / 3) + 1}`;
    if (unit === 'day') return d.toISOString().slice(0, 10);
    if (unit === 'week') {
      const day = new Date(Date.UTC(year, d.getUTCMonth(), d.getUTCDate()));
      day.setUTCDate(day.getUTCDate() + 4 - (day.getUTCDay() || 7));
      const first = new Date(Date.UTC(day.getUTCFullYear(), 0, 1));
      const week = Math.ceil((((day.getTime() - first.getTime()) / 86400000) + 1) / 7);
      return `${day.getUTCFullYear()}-W${String(week).padStart(2, '0')}`;
    }
    return `${year}-${String(month).padStart(2, '0')}`;
  }

  private element(tag: string, text?: string): HTMLElement {
    const el = document.createElement(tag);
    if (text !== undefined) el.textContent = text;
    return el;
  }

  private svg(tag: string): SVGElement {
    return document.createElementNS('http://www.w3.org/2000/svg', tag);
  }

  private pie(section: HTMLElement, entries: Array<[string, number]>): void {
    const total = entries.reduce((n, entry) => n + entry[1], 0);
    if (!total) return;
    const svg = this.svg('svg');
    svg.setAttribute('viewBox', '0 0 240 240');
    svg.setAttribute('role', 'img');
    svg.setAttribute('aria-label', 'Pie chart; exact counts and percentages in the table below');
    const palette = ['#2166ac', '#ef8a62', '#4dac26', '#7b3294', '#f1a340', '#018571'];
    let start = 0;
    entries.forEach((entry, index) => {
      const fraction = entry[1] / total;
      const a = start * 2 * Math.PI - Math.PI / 2;
      const b = (start + fraction) * 2 * Math.PI - Math.PI / 2;
      const x1 = 120 + 100 * Math.cos(a), y1 = 120 + 100 * Math.sin(a);
      const x2 = 120 + 100 * Math.cos(b), y2 = 120 + 100 * Math.sin(b);
      const path = this.svg('path');
      path.setAttribute('d', fraction === 1
        ? 'M120 20 A100 100 0 1 1 119.99 20 Z'
        : `M120 120 L${x1} ${y1} A100 100 0 ${fraction > 0.5 ? 1 : 0} 1 ${x2} ${y2} Z`);
      path.setAttribute('fill', palette[index % palette.length]);
      svg.appendChild(path);
      start += fraction;
    });
    svg.style.maxWidth = '300px';
    section.appendChild(svg);
  }

  private async renderHierarchy(chart: Chart, rows: Row[]): Promise<HTMLElement> {
    const section = this.element('section');
    section.style.cssText = 'padding:18px;margin:14px 0;border:1px solid #ddd;border-radius:8px;background:white';
    section.appendChild(this.element('h2', chart.title));
    const idField = chart.idField || chart.list + '_ID';
    const parentField = chart.parentField || '';
    const labelField = chart.labelField || 'Title';
    const nodes = new Map<string, Row>();
    const nativeToBusiness = new Map<string, string>();
    for (const row of rows) {
      const key = String(row[idField] ?? '').trim();
      if (!key || nodes.has(key)) throw new Error(`Missing/duplicate hierarchy ID: ${key}`);
      nodes.set(key, row);
      nativeToBusiness.set(String(row.Id ?? row.ID), key);
    }
    const parents = new Map<string, string | null>();
    const children = new Map<string, string[]>();
    nodes.forEach((_row, key) => children.set(key, []));
    const roots: string[] = [];
    nodes.forEach((row, key) => {
      const raw = row[parentField + 'Id'] ?? row[parentField + 'ID'];
      const parent = raw === null || raw === undefined || raw === 0 || raw === ''
        ? null : nativeToBusiness.get(String(raw));
      if (raw && !parent) throw new Error(`Missing parent item ${raw} for ${key}`);
      if (parent === key) throw new Error(`Self-parent relationship: ${key}`);
      parents.set(key, parent || null);
      if (parent) children.get(parent)!.push(key);
      else roots.push(key);
    });
    if (roots.length > 1 && chart.allowMultipleRoots === false) {
      throw new Error('Multiple roots are not permitted');
    }
    const state = new Map<string, number>();
    const depths = new Map<string, number>();
    const visit = (key: string, depth: number): void => {
      if (state.get(key) === 1) throw new Error(`Hierarchy cycle involving ${key}`);
      if (state.get(key) === 2) return;
      if (depth > (chart.maxDepth ?? 20)) throw new Error(`Maximum hierarchy depth exceeded at ${key}`);
      state.set(key, 1); depths.set(key, depth);
      (children.get(key) || []).forEach(child => visit(child, depth + 1));
      state.set(key, 2);
    };
    roots.forEach(root => visit(root, 0));
    if (state.size !== nodes.size) throw new Error('Hierarchy contains a cycle or disconnected records');
    const list = this.element('ul');
    list.style.cssText = 'list-style:none;padding-left:12px';
    const allItems = new Map<string, HTMLElement>();
    const createNode = (key: string): HTMLElement => {
      const row = nodes.get(key)!;
      const li = this.element('li');
      li.style.cssText = 'padding:5px 0 5px 12px;border-left:2px solid #cbd5e1';
      const label = String(row[labelField] ?? key);
      const count = (children.get(key) || []).length;
      const text = label + (chart.showNodeCount === false ? '' : ` (${count})`);
      const childList = this.element('ul');
      childList.style.cssText = 'list-style:none;padding-left:16px';
      if (chart.showTooltip !== false && chart.tooltipFields?.length) {
        li.title = chart.tooltipFields.map(f => `${f}: ${String(row[f] ?? '')}`).join('\n');
      }
      if (count && chart.allowExpandCollapse !== false) {
        const toggle = this.element('button', text) as HTMLButtonElement;
        toggle.type = 'button';
        toggle.style.cssText = 'cursor:pointer;background:#e8f0fc;border:1px solid #94a3b8;border-radius:4px;padding:5px';
        toggle.setAttribute('aria-expanded', String((depths.get(key) || 0) < (chart.expandLevel ?? 2)));
        toggle.addEventListener('click', () => {
          childList.hidden = !childList.hidden;
          toggle.setAttribute('aria-expanded', String(!childList.hidden));
        });
        li.appendChild(toggle);
        childList.hidden = (depths.get(key) || 0) >= (chart.expandLevel ?? 2);
      } else {
        li.appendChild(this.element('span', text));
      }
      (children.get(key) || []).forEach(child => childList.appendChild(createNode(child)));
      li.appendChild(childList);
      allItems.set(key, li);
      return li;
    };
    roots.sort().forEach(root => {
      const item = createNode(root);
      if (chart.showRoot === false) {
        const nested = item.querySelector('ul');
        if (nested) {
          while (nested.firstChild) list.appendChild(nested.firstChild);
        }
      } else list.appendChild(item);
    });
    if (chart.showSearch !== false) {
      const input = this.element('input') as HTMLInputElement;
      input.type = 'search'; input.placeholder = 'Search hierarchy';
      input.setAttribute('aria-label', 'Search hierarchy');
      input.style.cssText = 'padding:8px;max-width:100%;margin:10px 0';
      input.addEventListener('input', () => {
        const term = input.value.trim().toLocaleLowerCase();
        const keep = new Set<string>();
        nodes.forEach((row, key) => {
          if (!term || String(row[labelField] ?? '').toLocaleLowerCase().includes(term)) {
            let cursor: string | null = key;
            while (cursor !== null && !keep.has(cursor)) {
              keep.add(cursor); cursor = parents.get(cursor) || null;
            }
          }
        });
        allItems.forEach((li, key) => {
          li.hidden = !keep.has(key);
          if (term && keep.has(key)) {
            const nested = li.querySelector('ul');
            if (nested) nested.hidden = false;
          }
        });
      });
      section.appendChild(input);
    }
    if (chart.layout === 'Tree') {
      list.style.borderTop = '2px solid #94a3b8';
      if (chart.orientation === 'LeftRight') list.style.borderLeft = '3px solid #2166ac';
    }
    section.appendChild(list);
    return section;
  }

  private renderChart(chart: Chart, rows: Row[]): Promise<HTMLElement> {
    return this.labels(chart, rows).then(labels => {
      const section = this.element('section');
      section.style.cssText = 'padding:18px;margin:14px 0;border:1px solid #ddd;border-radius:8px;background:white';
      section.appendChild(this.element('h2', chart.title));
      if (chart.type === 'kpi') {
        section.appendChild(this.element('strong', String(rows.length)));
        return section;
      }
      const counts = new Map<string, number>();
      labels.forEach(label => {
        const key = chart.type.toLowerCase() === 'time'
          ? this.bucket(label, chart.aggregation || 'month') : label;
        if (key) counts.set(key, (counts.get(key) || 0) + 1);
      });
      const entries = [...counts.entries()].sort((a, b) => a[0].localeCompare(b[0]));
      if (chart.type.toLowerCase() === 'pie') this.pie(section, entries);
      const table = this.element('table');
      table.style.cssText = 'border-collapse:collapse;width:100%';
      const head = this.element('tr');
      ['Category / Period', 'Count', 'Percentage'].forEach(v => head.appendChild(this.element('th', v)));
      table.appendChild(head);
      const total = entries.reduce((n, entry) => n + entry[1], 0);
      entries.forEach(([label, count]) => {
        const tr = this.element('tr');
        [label, String(count), total ? `${(100 * count / total).toFixed(1)}%` : '0%']
          .forEach(value => {
            const td = this.element('td', value);
            td.style.cssText = 'border-bottom:1px solid #ddd;padding:6px;text-align:left';
            tr.appendChild(td);
          });
        table.appendChild(tr);
        if (['bar', 'column', 'time'].includes(chart.type.toLowerCase())) {
          const bar = this.element('div');
          bar.style.cssText = `height:14px;background:#2166ac;margin:4px 0;width:${total ? 100 * count / Math.max(...entries.map(e => e[1])) : 0}%`;
          bar.setAttribute('aria-label', `${label}: ${count}`);
          section.appendChild(bar);
        }
      });
      section.appendChild(table);
      return section;
    });
  }

  public async render(): Promise<void> {
    this.cache.clear();
    this.domElement.replaceChildren(this.element('p', 'Loading MBSE dashboards...'));
    try {
      const site = this.context.pageContext.web.absoluteUrl;
      const path = this.properties.configUrl || 'SiteAssets/mbse-dashboard-config.json';
      const configUrl = new URL(path, site + '/');
      if (configUrl.origin !== new URL(site).origin) throw new Error('Configuration must be hosted on the same SharePoint origin');
      const config = await this.getJson(configUrl.href) as Config;
      if (config.schemaVersion !== 2 || !Array.isArray(config.charts)) throw new Error('Unsupported dashboard configuration');
      const panels: HTMLElement[] = [];
      for (const chart of config.charts) {
        const rows = await this.listRows(chart.list);
        panels.push(chart.type.toLowerCase() === 'hierarchy'
          ? await this.renderHierarchy(chart, rows)
          : await this.renderChart(chart, rows));
      }
      this.domElement.replaceChildren(...panels);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.domElement.replaceChildren(this.element('p', `Unable to load MBSE dashboards: ${message}`));
    }
  }
}
