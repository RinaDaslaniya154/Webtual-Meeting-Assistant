const XLSX = require('xlsx');
const axios = require('axios');
require('dotenv').config();

/**
 * Deterministic Excel/CSV parser + statistical aggregator + Azure OpenAI report generator.
 */
class ExcelAnalyzer {
  constructor() {
    this.azureEndpoint = (process.env.AZURE_OPENAI_ENDPOINT || '').replace(/\/+$/, '').trim();
    this.azureKey = (process.env.AZURE_OPENAI_KEY || '').trim();
    this.azureDeployment = (process.env.AZURE_OPENAI_DEPLOYMENT || 'gpt-4.1-mini').trim();
    this.azureApiVersion = (process.env.AZURE_OPENAI_API_VERSION || '2024-10-21').trim();
    this.isAzureOpenAI = Boolean(this.azureEndpoint && this.azureKey && this.azureDeployment);
  }

  async _callAzureOpenAI(messages, options = {}) {
    if (!this.isAzureOpenAI) return null;
    const url = `${this.azureEndpoint}/openai/deployments/${encodeURIComponent(this.azureDeployment)}/chat/completions?api-version=${encodeURIComponent(this.azureApiVersion)}`;
    const payload = { messages, temperature: options.temperature ?? 0.2 };
    if (options.response_format) payload.response_format = options.response_format;
    const res = await axios.post(url, payload, {
      headers: { 'Content-Type': 'application/json', 'api-key': this.azureKey },
      timeout: options.timeout || 20000,
    });
    return res.data?.choices?.[0]?.message || null;
  }

  _toNumber(val) {
    if (typeof val === 'number' && Number.isFinite(val)) return val;
    if (typeof val !== 'string') return NaN;
    const cleaned = val.replace(/[₹$,€£,\s]/g, '').trim();
    if (!cleaned || isNaN(Number(cleaned))) return NaN;
    return Number(cleaned);
  }

  _fmtNum(n) {
    if (!Number.isFinite(n)) return '0';
    if (Math.abs(n) >= 1e7) return `${(n / 1e7).toFixed(2)} Cr`;
    if (Math.abs(n) >= 1e5) return `${(n / 1e5).toFixed(2)} L`;
    return Number.isInteger(n)
      ? n.toLocaleString('en-IN')
      : n.toLocaleString('en-IN', { maximumFractionDigits: 2 });
  }

  _formatCell(val) {
    if (val instanceof Date && !Number.isNaN(val.getTime())) {
      return val.toISOString().slice(0, 10);
    }
    if (val === null || val === undefined) return '';
    return String(val);
  }

  parseWorkbook(buffer, requestedSheet = '') {
    const wb = XLSX.read(buffer, { type: 'buffer', cellDates: true });
    const sheets = wb.SheetNames || [];
    if (!sheets.length) throw new Error('No worksheets found in this file.');

    let activeSheet = requestedSheet && sheets.includes(requestedSheet) ? requestedSheet : '';
    let rows = [];
    if (activeSheet) {
      rows = XLSX.utils.sheet_to_json(wb.Sheets[activeSheet], { defval: '' });
    } else {
      for (const s of sheets) {
        const candidate = XLSX.utils.sheet_to_json(wb.Sheets[s], { defval: '' });
        if (candidate.length) {
          activeSheet = s;
          rows = candidate;
          break;
        }
      }
      if (!activeSheet) activeSheet = sheets[0];
    }

    const cleanRows = rows.map((r) => {
      const obj = {};
      for (const [k, v] of Object.entries(r)) {
        obj[String(k).trim()] = v instanceof Date ? this._formatCell(v) : v;
      }
      return obj;
    });

    const columns = cleanRows.length ? Object.keys(cleanRows[0]) : [];
    return { sheets, activeSheet, columns, rows: cleanRows };
  }

  computeStats(columns, rows) {
    const numericCols = [];
    const categoricalCols = [];
    const dateCols = [];

    for (const col of columns) {
      const vals = rows.map((r) => r[col]).filter((v) => v !== '' && v !== null && v !== undefined);
      if (!vals.length) continue;

      let numCount = 0;
      let dateCount = 0;
      const nums = [];

      for (const v of vals) {
        const n = this._toNumber(v);
        if (Number.isFinite(n)) {
          numCount++;
          nums.push(n);
        } else if (/^\d{4}-\d{2}-\d{2}/.test(String(v)) || !Number.isNaN(Date.parse(String(v)))) {
          if (String(v).length >= 6 && /\d/.test(String(v))) dateCount++;
        }
      }

      if (numCount / vals.length >= 0.7 && !/^(id|sr|no|s\.no|index|phone|mobile|zip|pin|year)$/i.test(col)) {
        const sum = nums.reduce((a, b) => a + b, 0);
        const min = Math.min(...nums);
        const max = Math.max(...nums);
        numericCols.push({
          name: col,
          count: nums.length,
          sum: Math.round(sum * 100) / 100,
          avg: Math.round((sum / nums.length) * 100) / 100,
          min,
          max,
        });
      } else if (dateCount / vals.length >= 0.6 || /date|month|time|day|period/i.test(col)) {
        dateCols.push({ name: col, uniqueCount: new Set(vals.map(String)).size });
      } else {
        const freq = new Map();
        for (const v of vals) {
          const key = String(v).trim();
          freq.set(key, (freq.get(key) || 0) + 1);
        }
        const top = Array.from(freq.entries())
          .sort((a, b) => b[1] - a[1])
          .slice(0, 8)
          .map(([label, count]) => ({ label, count }));
        categoricalCols.push({ name: col, uniqueCount: freq.size, top });
      }
    }

    const charts = [];
    const primaryNum = numericCols[0] || null;
    const primaryCat = categoricalCols.find((c) => c.uniqueCount >= 2 && c.uniqueCount <= 25) || categoricalCols[0] || null;

    // Chart 1: Bar chart — Primary Numeric by Primary Category (or Category counts)
    if (primaryCat) {
      if (primaryNum) {
        const grouped = new Map();
        for (const r of rows) {
          const key = String(r[primaryCat.name] || 'Other').trim() || 'Other';
          const n = this._toNumber(r[primaryNum.name]);
          if (Number.isFinite(n)) grouped.set(key, (grouped.get(key) || 0) + n);
        }
        const sorted = Array.from(grouped.entries()).sort((a, b) => b[1] - a[1]).slice(0, 8);
        if (sorted.length) {
          charts.push({
            id: 'bar-primary',
            type: 'bar',
            title: `${primaryNum.name} by ${primaryCat.name}`,
            valueLabel: primaryNum.name,
            labels: sorted.map(([k]) => k),
            values: sorted.map(([, v]) => Math.round(v * 100) / 100),
          });
        }
      } else {
        charts.push({
          id: 'bar-counts',
          type: 'bar',
          title: `Records by ${primaryCat.name}`,
          valueLabel: 'Count',
          labels: primaryCat.top.map((t) => t.label),
          values: primaryCat.top.map((t) => t.count),
        });
      }
    }

    // Chart 2: Doughnut — Secondary Category (or Primary Category distribution)
    const pieCat = categoricalCols.find((c) => c !== primaryCat && c.uniqueCount >= 2 && c.uniqueCount <= 12) || primaryCat;
    if (pieCat && pieCat.top.length >= 2) {
      charts.push({
        id: 'doughnut-dist',
        type: 'doughnut',
        title: `Distribution by ${pieCat.name}`,
        valueLabel: 'Count',
        labels: pieCat.top.slice(0, 6).map((t) => t.label),
        values: pieCat.top.slice(0, 6).map((t) => t.count),
      });
    }

    // Chart 3: Line trend — if date column + numeric column exist
    if (dateCols.length && primaryNum) {
      const dCol = dateCols[0].name;
      const byDate = new Map();
      for (const r of rows) {
        const dKey = String(r[dCol] || '').trim().slice(0, 10);
        const n = this._toNumber(r[primaryNum.name]);
        if (dKey && Number.isFinite(n)) byDate.set(dKey, (byDate.get(dKey) || 0) + n);
      }
      const sortedDates = Array.from(byDate.entries()).sort((a, b) => a[0].localeCompare(b[0])).slice(0, 20);
      if (sortedDates.length >= 2) {
        charts.push({
          id: 'line-trend',
          type: 'line',
          title: `${primaryNum.name} Trend (${dCol})`,
          valueLabel: primaryNum.name,
          labels: sortedDates.map(([k]) => k),
          values: sortedDates.map(([, v]) => Math.round(v * 100) / 100),
        });
      }
    } else if (numericCols.length >= 2 && primaryCat) {
      const secNum = numericCols[1];
      const grouped = new Map();
      for (const r of rows) {
        const key = String(r[primaryCat.name] || 'Other').trim() || 'Other';
        const n = this._toNumber(r[secNum.name]);
        if (Number.isFinite(n)) grouped.set(key, (grouped.get(key) || 0) + n);
      }
      const sorted = Array.from(grouped.entries()).sort((a, b) => b[1] - a[1]).slice(0, 8);
      if (sorted.length) {
        charts.push({
          id: 'bar-secondary',
          type: 'bar',
          title: `${secNum.name} by ${primaryCat.name}`,
          valueLabel: secNum.name,
          labels: sorted.map(([k]) => k),
          values: sorted.map(([, v]) => Math.round(v * 100) / 100),
        });
      }
    }

    return {
      rowCount: rows.length,
      colCount: columns.length,
      numericCols,
      categoricalCols: categoricalCols.map((c) => ({ name: c.name, uniqueCount: c.uniqueCount, top: c.top.slice(0, 5) })),
      dateCols,
      charts,
    };
  }

  _buildFallbackReport(fileName, activeSheet, stats) {
    const kpis = [
      { label: 'Total Records', value: this._fmtNum(stats.rowCount), sub: `Sheet: ${activeSheet}`, tone: 'indigo' },
      { label: 'Columns Analyzed', value: String(stats.colCount), sub: `${stats.numericCols.length} numeric, ${stats.categoricalCols.length} text`, tone: 'blue' },
    ];
    if (stats.numericCols[0]) {
      const n = stats.numericCols[0];
      kpis.push({ label: `Total ${n.name}`, value: this._fmtNum(n.sum), sub: `Avg: ${this._fmtNum(n.avg)}`, tone: 'emerald' });
      kpis.push({ label: `Highest ${n.name}`, value: this._fmtNum(n.max), sub: `Min: ${this._fmtNum(n.min)}`, tone: 'amber' });
    } else if (stats.categoricalCols[0]?.top?.[0]) {
      const c = stats.categoricalCols[0];
      kpis.push({ label: `Unique ${c.name}`, value: String(c.uniqueCount), sub: `Top: ${c.top[0].label}`, tone: 'emerald' });
      kpis.push({ label: `Top ${c.name} Share`, value: `${c.top[0].count} rows`, sub: c.top[0].label, tone: 'amber' });
    }

    const insights = [
      `Analyzed ${stats.rowCount} rows and ${stats.colCount} columns from "${activeSheet}" in ${fileName}.`,
      ...stats.numericCols.slice(0, 2).map((n) => `${n.name}: Total ${this._fmtNum(n.sum)}, Average ${this._fmtNum(n.avg)} (Range ${this._fmtNum(n.min)} – ${this._fmtNum(n.max)}).`),
      ...stats.categoricalCols.slice(0, 2).map((c) => `${c.name} has ${c.uniqueCount} unique values; top is "${c.top[0]?.label}" (${c.top[0]?.count} records).`),
    ];

    return {
      title: `${fileName} — Executive Analysis`,
      kpis: kpis.slice(0, 4),
      insights,
      recommendations: [
        'Review the top-performing segments highlighted in the bar chart to prioritize high-impact actions.',
        'Use the "Ask AI about this Excel" box to drill into specific rows, totals, or comparisons.',
      ],
    };
  }

  async analyzeBuffer(buffer, fileName = 'data.xlsx', requestedSheet = '') {
    const { sheets, activeSheet, columns, rows } = this.parseWorkbook(buffer, requestedSheet);
    if (!rows.length) {
      throw new Error(`Worksheet "${activeSheet}" is empty.`);
    }

    const rawStats = this.computeStats(columns, rows);
    const previewRows = rows.slice(0, 10);
    const fallback = this._buildFallbackReport(fileName, activeSheet, rawStats);

    let report = fallback;
    if (this.isAzureOpenAI) {
      try {
        const prompt = `You are a Senior Data & Business Analyst AI.
Analyze this Excel file summary and return ONLY valid JSON (no markdown fences):
File: ${fileName} (Sheet: ${activeSheet})
Computed Exact Statistics:
${JSON.stringify({
  rowCount: rawStats.rowCount,
  colCount: rawStats.colCount,
  numericCols: rawStats.numericCols.slice(0, 6),
  categoricalCols: rawStats.categoricalCols.slice(0, 5),
  charts: rawStats.charts.map((c) => ({ title: c.title, labels: c.labels, values: c.values })),
})}
Sample Rows (first 6):
${JSON.stringify(rows.slice(0, 6))}

Return JSON:
{
  "title": "Crisp 4-7 word executive report title",
  "kpis": [
    { "label": "Short KPI label", "value": "Exact formatted number/metric", "sub": "Short 2-5 word context", "tone": "indigo|emerald|amber|blue" }
  ],
  "insights": ["4 to 5 crisp data-backed executive insights using ONLY exact numbers from Computed Statistics"],
  "recommendations": ["2 to 3 actionable business recommendations based on the data"]
}
Rules:
- Populate 4 KPIs in "kpis".
- NEVER invent numbers; use only values from Computed Statistics.`;
        const msg = await this._callAzureOpenAI(
          [
            { role: 'system', content: 'You are an executive Excel analytics AI. Return ONLY valid JSON.' },
            { role: 'user', content: prompt },
          ],
          { response_format: { type: 'json_object' }, timeout: 20000 }
        );
        const parsed = JSON.parse((msg?.content || '').replace(/```json|```/gi, '').trim());
        if (parsed && Array.isArray(parsed.kpis) && parsed.kpis.length) {
          report = {
            title: parsed.title || fallback.title,
            kpis: parsed.kpis.slice(0, 4),
            insights: Array.isArray(parsed.insights) && parsed.insights.length ? parsed.insights : fallback.insights,
            recommendations: Array.isArray(parsed.recommendations) && parsed.recommendations.length ? parsed.recommendations : fallback.recommendations,
          };
        }
      } catch (err) {
        console.warn('Azure OpenAI Excel analysis failed, using deterministic fallback:', err.message);
      }
    }

    return {
      fileName,
      sheets,
      activeSheet,
      rowCount: rawStats.rowCount,
      colCount: rawStats.colCount,
      columns,
      previewRows,
      kpis: report.kpis,
      title: report.title,
      insights: report.insights,
      recommendations: report.recommendations,
      charts: rawStats.charts,
      rawStats,
    };
  }

  async answerQuestion({ question, fileName, activeSheet, columns, rawStats, sampleRows }) {
    if (!question) return 'Please enter a question about your Excel data.';
    if (!this.isAzureOpenAI) {
      return `Analyzed ${rawStats?.rowCount || 0} rows in "${activeSheet}". Top numeric metric: ${rawStats?.numericCols?.[0]?.name || 'N/A'} (Sum: ${this._fmtNum(rawStats?.numericCols?.[0]?.sum || 0)}).`;
    }
    const prompt = `You are a helpful Excel Data Analyst. Answer the user's question concisely using ONLY the provided statistics and sample rows from "${fileName}" (Sheet: "${activeSheet}").
Columns: ${JSON.stringify(columns || [])}
Computed Statistics: ${JSON.stringify(rawStats || {})}
Sample Rows: ${JSON.stringify((sampleRows || []).slice(0, 10))}

User Question: ${question}`;
    const msg = await this._callAzureOpenAI([{ role: 'user', content: prompt }], { temperature: 0.2, timeout: 15000 });
    return (msg?.content || '').trim() || 'Could not analyze that question.';
  }
}

module.exports = new ExcelAnalyzer();
