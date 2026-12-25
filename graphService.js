const msal = require('@azure/msal-node');
const axios = require('axios');
const { findIana } = require('windows-iana');
require('dotenv').config();

const IST_OFFSET_MS = 5.5 * 60 * 60 * 1000;
const DEFAULT_TZ = process.env.DEFAULT_TIMEZONE || 'Asia/Kolkata';

const WINDOWS_TO_IANA = {
  'India Standard Time': 'Asia/Kolkata',
  'Sri Lanka Standard Time': 'Asia/Colombo',
  'Eastern Standard Time': 'America/New_York',
  'US Eastern Standard Time': 'America/New_York',
  'Central Standard Time': 'America/Chicago',
  'Mountain Standard Time': 'America/Denver',
  'Pacific Standard Time': 'America/Los_Angeles',
  'GMT Standard Time': 'Europe/London',
  'UTC': 'UTC',
  'W. Europe Standard Time': 'Europe/Berlin',
  'Romance Standard Time': 'Europe/Paris',
  'Central European Standard Time': 'Europe/Warsaw',
  'Arabian Standard Time': 'Asia/Dubai',
  'Arab Standard Time': 'Asia/Riyadh',
  'Singapore Standard Time': 'Asia/Singapore',
  'Tokyo Standard Time': 'Asia/Tokyo',
  'AUS Eastern Standard Time': 'Australia/Sydney',
};

function toIanaZone(tzName) {
  const raw = String(tzName || '').trim();
  if (!raw) return DEFAULT_TZ;
  if (WINDOWS_TO_IANA[raw]) return WINDOWS_TO_IANA[raw];
  try {
    const mapped = findIana(raw);
    if (Array.isArray(mapped) && mapped.length) return mapped[0];
  } catch (_) {}
  try {
    new Intl.DateTimeFormat('en-US', { timeZone: raw }).format(new Date());
    return raw;
  } catch (_) {
    return DEFAULT_TZ;
  }
}

function getTzOffsetMs(ianaZone, refDate = new Date()) {
  const tz = toIanaZone(ianaZone);
  try {
    const parts = new Intl.DateTimeFormat('en-US', { timeZone: tz, timeZoneName: 'shortOffset' }).formatToParts(refDate);
    const val = parts.find((p) => p.type === 'timeZoneName')?.value || 'GMT+5:30';
    if (val === 'GMT' || val === 'UTC') return 0;
    const m = val.match(/^GMT([+-])(\d{1,2})(?::(\d{2}))?$/);
    if (!m) return IST_OFFSET_MS;
    const sign = m[1] === '-' ? -1 : 1;
    const hrs = parseInt(m[2], 10);
    const mins = parseInt(m[3] || '0', 10);
    return sign * (hrs * 60 + mins) * 60 * 1000;
  } catch (_) {
    return IST_OFFSET_MS;
  }
}

function getTzShortLabel(ianaZone, refDate = new Date()) {
  const tz = toIanaZone(ianaZone);
  if (tz === 'Asia/Kolkata' || tz === 'Asia/Calcutta' || tz === 'Asia/Colombo') return 'IST';
  if (tz === 'Asia/Dubai') return 'GST';
  try {
    const val = new Intl.DateTimeFormat('en-US', { timeZone: tz, timeZoneName: 'short' })
      .formatToParts(refDate)
      .find((p) => p.type === 'timeZoneName')?.value;
    return val || tz;
  } catch (_) {
    return 'IST';
  }
}

function zonedDateTimeToUtcMs(dateStr, timeStr, ianaZone) {
  const tz = toIanaZone(ianaZone);
  const cleanTime = String(timeStr || '00:00:00').slice(0, 8);
  const naiveUtcMs = Date.parse(`${dateStr}T${cleanTime}Z`);
  if (Number.isNaN(naiveUtcMs)) return NaN;
  const off1 = getTzOffsetMs(tz, new Date(naiveUtcMs));
  const estMs = naiveUtcMs - off1;
  const off2 = getTzOffsetMs(tz, new Date(estMs));
  return naiveUtcMs - off2;
}

/**
 * Microsoft Graph Calendar & Teams Meeting Service.
 * Runs live against Microsoft Graph when TENANT_ID / CLIENT_ID / CLIENT_SECRET are configured,
 * and falls back to realistic in-memory Simulation Mode for instant local/UI testing.
 */
class GraphService {
  constructor() {
    this.tenantId = (process.env.TENANT_ID || '').trim();
    this.clientId = (process.env.CLIENT_ID || '').trim();
    this.clientSecret = (process.env.CLIENT_SECRET || '').trim();
    this.defaultOrganizer = (process.env.DEFAULT_ORGANIZER_EMAIL || 'ankit@webtual.com').trim();

    this.isConfigured = Boolean(this.tenantId && this.clientId && this.clientSecret);
    if (this.isConfigured) {
      this.cca = new msal.ConfidentialClientApplication({
        auth: {
          clientId: this.clientId,
          authority: `https://login.microsoftonline.com/${this.tenantId}`,
          clientSecret: this.clientSecret,
        },
      });
      console.log('✅ Microsoft Graph Service initialized (Live Mode)');
    } else {
      console.log('ℹ️ Microsoft Graph credentials not set — running in Demo Simulation Mode');
    }

    this.demoEmployees = [
      { displayName: 'Ankit Shah', mail: 'ankit@webtual.com', jobTitle: 'CEO', managerMail: null },
      { displayName: 'Bhargav Mistri', mail: 'bhargav@webtual.com', jobTitle: 'Tech Lead', managerMail: 'ankit@webtual.com' },
      { displayName: 'Amit Shah', mail: 'amit@webtual.com', jobTitle: 'Project Manager', managerMail: 'ankit@webtual.com' },
      { displayName: 'Rina Patel', mail: 'rina@webtual.com', jobTitle: 'Senior Dynamics Developer', managerMail: 'bhargav@webtual.com' },
      { displayName: 'Avani Shah', mail: 'avani@webtual.com', jobTitle: 'Business Analyst', managerMail: 'amit@webtual.com' },
    ];
    this.demoEvents = this._seedDemoEvents();
  }

  _seedDemoEvents() {
    const today = this.getDateString(0);
    const tomorrow = this.getDateString(1);
    return [
      {
        id: 'demo-evt-1',
        subject: 'Sprint Planning & Architecture Review',
        organizer: 'Amit Shah',
        organizerEmail: 'amit@webtual.com',
        attendees: ['ankit@webtual.com', 'amit@webtual.com', 'rina@webtual.com', 'bhargav@webtual.com', 'avani@webtual.com'],
        start: `${today}T11:30:00+05:30`,
        end: `${today}T12:30:00+05:30`,
        joinUrl: 'https://teams.microsoft.com/l/meetup-join/demo-sprint-planning',
      },
      {
        id: 'demo-evt-2',
        subject: 'Dynamics 365 AI Client Demo',
        organizer: 'Rina Patel',
        organizerEmail: 'rina@webtual.com',
        attendees: ['ankit@webtual.com', 'rina@webtual.com'],
        start: `${today}T15:30:00+05:30`,
        end: `${today}T16:15:00+05:30`,
        joinUrl: 'https://teams.microsoft.com/l/meetup-join/demo-client-demo',
      },
      {
        id: 'demo-evt-3',
        subject: 'CRM Integration Sync',
        organizer: 'Bhargav Mistri',
        organizerEmail: 'bhargav@webtual.com',
        attendees: ['bhargav@webtual.com', 'rina@webtual.com'],
        start: `${tomorrow}T14:00:00+05:30`,
        end: `${tomorrow}T15:00:00+05:30`,
        joinUrl: 'https://teams.microsoft.com/l/meetup-join/demo-crm-sync',
      },
    ];
  }

  getDateString(offsetDays = 0, tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const offMs = getTzOffsetMs(iana);
    const localNow = new Date(Date.now() + offMs);
    localNow.setUTCDate(localNow.getUTCDate() + offsetDays);
    return localNow.toISOString().slice(0, 10);
  }

  resolveDateInput(dateInput, tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const offMs = getTzOffsetMs(iana);
    const raw = (dateInput || '').trim().toLowerCase();
    if (!raw || raw === 'today' || raw === 'aaje') return this.getDateString(0, iana);
    if (/^(tomorrow|tommorow|tomorow|tommoro|tmrw|kale)$/.test(raw)) return this.getDateString(1, iana);
    if (raw === 'day after tomorrow' || raw === 'parmadivse') return this.getDateString(2, iana);

    // "after 3 days", "in 3 days", "3 days later", "3 divs pachi"
    const relMatch = raw.match(/(?:after|in)?\s*(\d+)\s*(?:day|days|divs|divas)/i);
    if (relMatch) {
      return this.getDateString(parseInt(relMatch[1], 10), iana);
    }

    // Weekday names e.g. "friday", "next monday"
    const weekdays = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
    const dayIdx = weekdays.findIndex((w) => raw.includes(w));
    if (dayIdx !== -1) {
      const nowLocal = new Date(Date.now() + offMs);
      const currentDay = nowLocal.getUTCDay();
      let diff = (dayIdx - currentDay + 7) % 7;
      if (diff === 0 || raw.includes('next')) diff = diff === 0 ? 7 : diff;
      return this.getDateString(diff, iana);
    }

    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return raw;

    // DD/MM/YYYY or DD-MM-YYYY
    const dmy = raw.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
    if (dmy) {
      const dd = dmy[1].padStart(2, '0');
      const mm = dmy[2].padStart(2, '0');
      const yyyy = dmy[3].length === 2 ? `20${dmy[3]}` : dmy[3];
      return `${yyyy}-${mm}-${dd}`;
    }

    const parsed = new Date(dateInput);
    if (!isNaN(parsed.getTime())) {
      const yr = parsed.getFullYear();
      if (yr < 2020) {
        parsed.setFullYear(new Date(Date.now() + offMs).getUTCFullYear());
      }
      return new Date(parsed.getTime() + offMs).toISOString().slice(0, 10);
    }
    return this.getDateString(0, iana);
  }

  parseIstDate(isoStr, tz = DEFAULT_TZ) {
    if (isoStr instanceof Date) return isoStr;
    const raw = String(isoStr || '').trim();
    if (!raw) return new Date(NaN);
    const hasTz = /(?:[zZ]|[+-]\d{2}:?\d{2})$/.test(raw);
    if (hasTz) return new Date(raw);
    const [dPart, tPart = '00:00:00'] = raw.split('T');
    return new Date(zonedDateTimeToUtcMs(dPart, tPart, tz));
  }

  formatTimeIst(isoStr, tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const d = this.parseIstDate(isoStr, iana);
    return d.toLocaleTimeString('en-US', {
      timeZone: iana,
      hour: '2-digit',
      minute: '2-digit',
      hour12: true,
    }).toLowerCase();
  }

  getTzLabel(tz = DEFAULT_TZ) {
    return getTzShortLabel(tz);
  }

  async getGraphToken() {
    if (!this.isConfigured) throw new Error('Microsoft Graph credentials not configured');
    const result = await this.cca.acquireTokenByClientCredential({
      scopes: ['https://graph.microsoft.com/.default'],
    });
    return result.accessToken;
  }

  async findEmployees(query = '') {
    const q = (query || '').trim().toLowerCase();
    if (!this.isConfigured) {
      if (!q) return this.demoEmployees;
      return this.demoEmployees.filter(
        (u) => u.displayName.toLowerCase().includes(q) || u.mail.toLowerCase().includes(q)
      );
    }

    const token = await this.getGraphToken();
    const headers = { Authorization: `Bearer ${token}` };
    if (q) {
      const url = `https://graph.microsoft.com/v1.0/users?$filter=startswith(displayName,'${encodeURIComponent(query)}') or startswith(mail,'${encodeURIComponent(query)}')&$select=id,displayName,mail,userPrincipalName,jobTitle&$top=25`;
      const res = await axios.get(url, { headers });
      return (res.data.value || []).map((u) => ({
        displayName: u.displayName,
        mail: u.mail || u.userPrincipalName,
        jobTitle: u.jobTitle || 'Employee',
      }));
    }

    // Cache full company directory for 5 minutes so every employee (A-Z) resolves accurately
    if (this._userCache && Date.now() - this._userCacheAt < 5 * 60 * 1000) {
      return this._userCache;
    }

    const all = [];
    let nextUrl = `https://graph.microsoft.com/v1.0/users?$select=id,displayName,mail,userPrincipalName,jobTitle,userType&$top=999`;
    while (nextUrl) {
      const res = await axios.get(nextUrl, { headers });
      for (const u of res.data.value || []) {
        all.push({
          displayName: u.displayName,
          mail: u.mail || u.userPrincipalName,
          jobTitle: u.jobTitle || 'Employee',
          isInternal: u.userType !== 'Guest' && !String(u.userPrincipalName || '').includes('#EXT#'),
        });
      }
      nextUrl = res.data['@odata.nextLink'] || null;
    }
    all.sort((a, b) => Number(b.isInternal) - Number(a.isInternal));
    this._userCache = all;
    this._userCacheAt = Date.now();
    return all;
  }

  _phoneticNorm(str) {
    return String(str || '')
      .toLowerCase()
      .replace(/ee|ea/g, 'i')
      .replace(/oo/g, 'u')
      .replace(/ph/g, 'f')
      .replace(/v/g, 'w')
      .replace(/(.)\1+/g, '$1')
      .trim();
  }

  _editDistance(a, b) {
    const m = a.length, n = b.length;
    const dp = Array.from({ length: m + 1 }, (_, i) => [i]);
    for (let j = 1; j <= n; j++) dp[0][j] = j;
    for (let i = 1; i <= m; i++) {
      for (let j = 1; j <= n; j++) {
        dp[i][j] = a[i - 1] === b[j - 1]
          ? dp[i - 1][j - 1]
          : 1 + Math.min(dp[i - 1][j], dp[i][j - 1], dp[i - 1][j - 1]);
      }
    }
    return dp[m][n];
  }

  async resolveEmployeeEmails(namesOrEmails = []) {
    const allUsers = await this.findEmployees('');
    const resolved = [];
    for (const item of namesOrEmails) {
      const clean = String(item || '').trim().toLowerCase();
      if (!clean) continue;
      if (clean.includes('@')) {
        let match = allUsers.find((u) => (u.mail || '').toLowerCase() === clean);
        if (!match) {
          const localNorm = clean.split('@')[0].replace(/[._-]+/g, ' ').trim();
          const parts = localNorm.split(/\s+/).filter(Boolean);
          match =
            allUsers.find((u) => (u.displayName || '').toLowerCase() === localNorm) ||
            (parts.length >= 2 && allUsers.find((u) => {
              const dp = (u.displayName || '').toLowerCase().split(/\s+/);
              return dp[0] === parts[0] && dp[1] && dp[1].startsWith(parts[1]);
            }));
        }
        resolved.push(match || { displayName: item, mail: item });
        continue;
      }
      const pClean = this._phoneticNorm(clean);
      const orgDomain = (String(this.defaultOrganizer || '').split('@')[1] || '').toLowerCase();
      const isSameDomain = (u) => u.isInternal !== false && (!orgDomain || String(u.mail || '').toLowerCase().endsWith(`@${orgDomain}`));
      const isInt = (u) => u.isInternal !== false;
      const findBest = (pred) =>
        allUsers.find((u) => isSameDomain(u) && pred(u)) ||
        allUsers.find((u) => isInt(u) && pred(u)) ||
        allUsers.find(pred);
      let match =
        findBest((u) => (u.displayName || '').toLowerCase() === clean) ||
        findBest((u) => (u.displayName || '').toLowerCase().startsWith(`${clean} `)) ||
        findBest((u) => (u.displayName || '').toLowerCase().includes(clean)) ||
        findBest((u) => (u.mail || '').toLowerCase().split('@')[0].includes(clean)) ||
        findBest((u) => this._phoneticNorm(u.displayName).includes(pClean));

      if (!match && clean.length >= 4) {
        let bestDist = 4;
        for (const u of allUsers) {
          const full = (u.displayName || '').toLowerCase().trim();
          const fullDist = this._editDistance(clean, full);
          if (fullDist <= 2 && fullDist < bestDist) {
            bestDist = fullDist;
            match = u;
          }
        }
        if (!match) {
          bestDist = 3;
          const cleanFirst = clean.split(/\s+/)[0];
          for (const u of allUsers) {
            const tokens = (u.displayName || '').toLowerCase().split(/\s+/).filter(Boolean);
            for (const tok of tokens) {
              const d1 = this._editDistance(clean, tok);
              const d2 = cleanFirst.length >= 4 ? this._editDistance(cleanFirst, tok) : 99;
              const d = Math.min(d1, d2);
              if (d < bestDist && d <= (Math.min(clean.length, tok.length) >= 6 ? 2 : 1)) {
                bestDist = d;
                match = u;
              }
            }
          }
        }
      }

      if (match && !resolved.some((r) => (r.mail || '').toLowerCase() === (match.mail || '').toLowerCase())) {
        resolved.push(match);
      }
    }
    return resolved;
  }

  /**
   * Recursively fetch all employees reporting under userEmail (Org Hierarchy).
   */
  async getSubordinates(userEmail) {
    const root = (userEmail || this.defaultOrganizer).trim().toLowerCase();
    const visited = new Set([root]);
    const subordinates = [];

    if (!this.isConfigured) {
      const queue = [root];
      while (queue.length > 0) {
        const mgr = queue.shift();
        const directs = this.demoEmployees.filter((u) => (u.managerMail || '').toLowerCase() === mgr);
        for (const emp of directs) {
          const mailLower = emp.mail.toLowerCase();
          if (!visited.has(mailLower)) {
            visited.add(mailLower);
            subordinates.push(emp);
            queue.push(mailLower);
          }
        }
      }
      return subordinates;
    }

    if (!this._subCache) this._subCache = new Map();
    const cached = this._subCache.get(root);
    if (cached && Date.now() - cached.at < 5 * 60 * 1000) {
      return cached.data;
    }

    const token = await this.getGraphToken();
    const headers = { Authorization: `Bearer ${token}` };
    let frontier = [root];

    while (frontier.length > 0) {
      const nextFrontier = [];
      await Promise.all(
        frontier.map(async (mgr) => {
          try {
            const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(mgr)}/directReports?$select=id,displayName,mail,userPrincipalName,jobTitle`;
            const res = await axios.get(url, { headers });
            for (const u of res.data.value || []) {
              const mail = (u.mail || u.userPrincipalName || '').trim();
              const mailLower = mail.toLowerCase();
              if (mailLower && !visited.has(mailLower)) {
                visited.add(mailLower);
                subordinates.push({
                  displayName: u.displayName,
                  mail,
                  jobTitle: u.jobTitle || 'Employee',
                });
                nextFrontier.push(mailLower);
              }
            }
          } catch (err) {
            console.warn(`directReports lookup skipped for ${mgr}:`, err.message);
          }
        })
      );
      frontier = nextFrontier;
    }
    this._subCache.set(root, { data: subordinates, at: Date.now() });
    return subordinates;
  }

  /**
   * Verify that callerEmail is allowed to view/book for every target employee (self or under hierarchy).
   */
  async checkHierarchyAccess(callerEmail, targetEmployees = []) {
    const callerLower = (callerEmail || this.defaultOrganizer).trim().toLowerCase();
    const subordinates = await this.getSubordinates(callerLower);
    const allowedSet = new Set([callerLower, ...subordinates.map((s) => s.mail.toLowerCase())]);

    const unauthorized = [];
    for (const target of targetEmployees) {
      const emailLower = (typeof target === 'string' ? target : target.mail || '').trim().toLowerCase();
      if (emailLower && !allowedSet.has(emailLower)) {
        unauthorized.push(typeof target === 'string' ? target : (target.displayName || emailLower));
      }
    }

    return {
      allowed: unauthorized.length === 0,
      unauthorized,
      subordinates,
    };
  }

  async getTeamAvailability(organizerEmail, { teamOwnerName = '', tz = DEFAULT_TZ } = {}) {
    const iana = toIanaZone(tz);
    const tzLabel = this.getTzLabel(iana);
    const dateStr = this.getDateString(0, iana);
    const org = (organizerEmail || this.defaultOrganizer).trim();

    let targetPeople = [];
    let scopeLabel = 'Team';

    if (teamOwnerName && teamOwnerName.trim()) {
      const owners = await this.resolveEmployeeEmails([teamOwnerName.trim()]);
      if (owners.length) {
        const owner = owners[0];
        const subs = await this.getSubordinates(owner.mail);
        if (subs.length) {
          scopeLabel = `${owner.displayName}'s Team`;
          targetPeople = subs;
        } else if (owner.mail.toLowerCase() !== org.toLowerCase()) {
          scopeLabel = `${owner.displayName}'s Team`;
          targetPeople = [owner];
        }
      }
    }

    if (!targetPeople.length) {
      const subs = await this.getSubordinates(org);
      if (subs.length) {
        targetPeople = subs;
        scopeLabel = 'My Team';
      } else {
        return {
          scopeLabel: 'My Team',
          date: dateStr,
          timeZone: tzLabel,
          totalCount: 0,
          availableCount: 0,
          busyCount: 0,
          leaveCount: 0,
          members: [],
          noSubordinates: true,
        };
      }
    }

    const isSystemAccount = (p) => {
      const mailLocal = String(p.mail || '').split('@')[0].toLowerCase();
      const disp = String(p.displayName || '').trim().toLowerCase();
      if (/^(bounce|hello|hr|licenses|closingcall|connectwebtualglobal|contact|contactus|kirc_.*|marketing|marketplace|mscopilot|mt|noreply|sales|salesagent|support|svcautomation|webtualseo|webtualtechnologiespvtltd|zohoaccount)$/i.test(mailLocal)) {
        return true;
      }
      if (/^(bounce@|closing call|connect webtual|contact|contactus|hello$|hr webtual|kirc_|licenses|marketing|marketplace|ms copilot|migration test|noreply|sales$|sales agent|24x7support|svc automation|webtual seo|webtual technologies|zohoaccount)/i.test(disp)) {
        return true;
      }
      return false;
    };

    // Deduplicate & cap at 100 real employees (Graph getSchedule batches 20 per call)
    const seen = new Set();
    const list = [];
    for (const p of targetPeople) {
      if (isSystemAccount(p)) continue;
      const mail = String(p.mail || '').trim();
      const low = mail.toLowerCase();
      if (!low || seen.has(low)) continue;
      seen.add(low);
      list.push({ displayName: p.displayName || mail.split('@')[0], mail, jobTitle: p.jobTitle || '' });
      if (list.length >= 100) break;
    }

    if (!this.isConfigured) {
      const members = list.map((p, idx) => ({
        name: p.displayName,
        email: p.mail,
        jobTitle: p.jobTitle,
        status: idx % 4 === 3 ? 'leave' : idx % 3 === 2 ? 'busy' : 'available',
        badge: idx % 4 === 3 ? '🏖️ On Leave' : idx % 3 === 2 ? '🔴 In Meeting' : '🟢 Available',
        detail: idx % 4 === 3 ? 'Out of Office today' : idx % 3 === 2 ? 'In meeting now' : '09:00–18:00 IST',
      }));
      return {
        date: dateStr,
        scopeLabel,
        tzLabel,
        total: members.length,
        counts: {
          available: members.filter((m) => m.status === 'available').length,
          busy: members.filter((m) => m.status === 'busy').length,
          leave: members.filter((m) => m.status === 'leave').length,
          offhours: 0,
        },
        members,
      };
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.timezone="UTC"',
      'Content-Type': 'application/json',
    };
    const nowMs = Date.now();
    const queryStartIso = new Date(zonedDateTimeToUtcMs(dateStr, '00:00:00', iana) - 12 * 3600 * 1000).toISOString().slice(0, 19);
    const queryEndIso = new Date(zonedDateTimeToUtcMs(dateStr, '23:59:59', iana) + 12 * 3600 * 1000).toISOString().slice(0, 19);
    const dayNames = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];

    const scheduleMap = new Map();
    for (let i = 0; i < list.length; i += 20) {
      const batch = list.slice(i, i + 20).map((p) => p.mail);
      try {
        const res = await axios.post(
          `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(org)}/calendar/getSchedule`,
          {
            schedules: batch,
            startTime: { dateTime: queryStartIso, timeZone: 'UTC' },
            endTime: { dateTime: queryEndIso, timeZone: 'UTC' },
            availabilityViewInterval: 15,
          },
          { headers }
        );
        for (const sch of res.data.value || []) {
          scheduleMap.set(String(sch.scheduleId || '').toLowerCase(), sch);
        }
      } catch (err) {
        console.warn('getTeamAvailability batch error:', err.message);
      }
    }

    const members = list.map((p) => {
      const sch = scheduleMap.get(p.mail.toLowerCase());
      const items = (sch?.scheduleItems || []).filter((it) => it.status && it.status !== 'free');
      const activeItems = items.filter((it) => {
        const sMs = new Date(`${String(it.start?.dateTime || '').replace(/Z$/i, '')}Z`).getTime();
        const eMs = new Date(`${String(it.end?.dateTime || '').replace(/Z$/i, '')}Z`).getTime();
        return Number.isFinite(sMs) && Number.isFinite(eMs) && sMs <= nowMs && nowMs < eMs;
      });

      const oofNow = activeItems.find((it) => String(it.status).toLowerCase() === 'oof');
      const busyNow = activeItems[0];

      const wh = sch?.workingHours;
      const whIana = toIanaZone(wh?.timeZone?.name || iana);
      const whTzLabel = getTzShortLabel(whIana);
      const localDateStr = this.getDateString(0, whIana);
      const localDayName = dayNames[new Date(`${localDateStr}T12:00:00Z`).getUTCDay()];
      const days = Array.isArray(wh?.daysOfWeek) ? wh.daysOfWeek.map((d) => String(d).toLowerCase()) : null;
      const isWorkingDay = !days || !days.length || days.includes(localDayName);
      const whStart = wh?.startTime ? String(wh.startTime).slice(0, 5) : '09:00';
      const whEnd = wh?.endTime ? String(wh.endTime).slice(0, 5) : '18:00';
      const whLabel = `${whStart}–${whEnd} ${whTzLabel}`;

      const sMs = zonedDateTimeToUtcMs(localDateStr, `${whStart}:00`, whIana);
      const eMs = zonedDateTimeToUtcMs(localDateStr, `${whEnd}:00`, whIana);
      const withinHours = Number.isFinite(sMs) && Number.isFinite(eMs) && nowMs >= sMs && nowMs < eMs;

      let status = 'available';
      let badge = '🟢 Available';
      let detail = whLabel;

      if (oofNow) {
        status = 'leave';
        badge = '🏖️ On Leave';
        const endIso = `${String(oofNow.end?.dateTime || '').replace(/Z$/i, '')}Z`;
        detail = `Out of Office until ${this.formatTimeIst(endIso, iana)}`;
      } else if (!isWorkingDay) {
        status = 'leave';
        badge = '🌙 Off-day';
        detail = `Off-day today (${whLabel})`;
      } else if (busyNow) {
        status = 'busy';
        badge = '🔴 In Meeting';
        const endIso = `${String(busyNow.end?.dateTime || '').replace(/Z$/i, '')}Z`;
        detail = `Busy until ${this.formatTimeIst(endIso, iana)}`;
      } else if (!withinHours) {
        status = 'offhours';
        badge = `🌙 Off-hours`;
        detail = whLabel;
      }

      return {
        name: p.displayName,
        email: p.mail,
        jobTitle: p.jobTitle,
        status,
        badge,
        detail,
      };
    });

    const rank = { available: 0, busy: 1, leave: 2, offhours: 3 };
    members.sort((a, b) => (rank[a.status] ?? 9) - (rank[b.status] ?? 9) || a.name.localeCompare(b.name));

    return {
      date: dateStr,
      scopeLabel,
      tzLabel,
      total: members.length,
      counts: {
        available: members.filter((m) => m.status === 'available').length,
        busy: members.filter((m) => m.status === 'busy').length,
        leave: members.filter((m) => m.status === 'leave').length,
        offhours: members.filter((m) => m.status === 'offhours').length,
      },
      members,
    };
  }

  async canUseMeetingPrep(userEmail) {
    const clean = String(userEmail || '').trim().toLowerCase();
    if (!clean) return false;
    try {
      const subs = await this.getSubordinates(clean);
      if (subs.length > 0) return true;
      const resolved = await this.resolveEmployeeEmails([clean]);
      const title = String(resolved?.[0]?.jobTitle || '');
      return /\b(ceo|founder|co-founder|director|vp|manager|head|lead)\b/i.test(title);
    } catch (_) {
      return false;
    }
  }

  async getUserPhoto(email) {
    const clean = String(email || '').trim().toLowerCase();
    if (!clean || !this.isConfigured) return null;
    if (!this._photoCache) this._photoCache = new Map();
    const cached = this._photoCache.get(clean);
    if (cached && Date.now() - cached.at < 30 * 60 * 1000) {
      return cached.data;
    }
    try {
      const token = await this.getGraphToken();
      const res = await axios.get(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(clean)}/photo/$value`, {
        headers: { Authorization: `Bearer ${token}` },
        responseType: 'arraybuffer',
      });
      const data = { contentType: res.headers['content-type'] || 'image/jpeg', buffer: Buffer.from(res.data) };
      this._photoCache.set(clean, { data, at: Date.now() });
      return data;
    } catch (err) {
      this._photoCache.set(clean, { data: null, at: Date.now() });
      return null;
    }
  }

  isActualMeeting(e) {
    if (!e || e.isCancelled) return false;
    const subj = String(e.subject || '').trim();
    if (subj.toLowerCase().startsWith('canceled:')) return false;
    if (String(e.showAs || '').toLowerCase() === 'oof') return false;
    const hasAttendees = Array.isArray(e.attendees) && e.attendees.length > 0;
    const hasOnlineLink = Boolean(e.isOnlineMeeting || this.extractMeetingJoinUrl(e));
    if (!hasAttendees && !hasOnlineLink) return false;
    const isPersonalBreakOrLeave = /\b(lunch(\s*break)?|tea\s*break|coffee\s*break|break\s*time|out\s*of\s*office|ooo|half[- ]?day|unpaid\s*leave|paid\s*leave|sick\s*leave|casual\s*leave|annual\s*leave|leave)\b/i.test(subj);
    if (!hasAttendees && !e.isOnlineMeeting && isPersonalBreakOrLeave) return false;
    return true;
  }

  async getUserMeetings(userEmail, dateInput = 'today', tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const tzLabel = this.getTzLabel(iana);
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    const dateStr = this.resolveDateInput(dateInput, iana);
    const startDateTime = new Date(zonedDateTimeToUtcMs(dateStr, '00:00:00', iana)).toISOString();
    const endDateTime = new Date(zonedDateTimeToUtcMs(dateStr, '23:59:59', iana)).toISOString();

    if (!this.isConfigured) {
      const events = this.demoEvents
        .filter((e) => e.start.startsWith(dateStr) && (e.attendees.includes(targetEmail.toLowerCase()) || e.organizerEmail === targetEmail.toLowerCase()))
        .sort((a, b) => new Date(a.start) - new Date(b.start))
        .map((e) => ({
          id: e.id,
          subject: e.subject,
          organizer: e.organizer,
          organizerEmail: e.organizerEmail || targetEmail,
          attendeesCount: e.attendees.length,
          start: e.start,
          end: e.end,
          timeLabel: `${this.formatTimeIst(e.start, iana)} – ${this.formatTimeIst(e.end, iana)} (${tzLabel})`,
          joinUrl: e.joinUrl,
        }));
      return { date: dateStr, userEmail: targetEmail, timeZone: iana, events, mode: 'demo' };
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.timezone="UTC"',
    };
    const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendarView?startDateTime=${encodeURIComponent(startDateTime)}&endDateTime=${encodeURIComponent(endDateTime)}&$select=id,subject,start,end,organizer,attendees,isOnlineMeeting,onlineMeeting,onlineMeetingUrl,location,isCancelled,showAs,bodyPreview&$orderby=start/dateTime&$top=25`;
    const res = await axios.get(url, { headers });
    const orgDomain = (String(this.defaultOrganizer || 'webtual.com').split('@')[1] || 'webtual.com').toLowerCase();
    const events = (res.data.value || [])
      .filter((e) => this.isActualMeeting(e))
      .map((e) => {
        const attendeesList = (e.attendees || [])
          .map((a) => ({
            name: a.emailAddress?.name || a.emailAddress?.address || '',
            email: a.emailAddress?.address || '',
          }))
          .filter((a) => a.email || a.name);
        const startIso = e.start?.dateTime ? `${String(e.start.dateTime).replace(/Z$/i, '')}Z` : '';
        const endIso = e.end?.dateTime ? `${String(e.end.dateTime).replace(/Z$/i, '')}Z` : '';
        const allParticipants = [e.organizer?.emailAddress?.address, ...attendeesList.map((a) => a.email)].filter(Boolean);
        const hasExternalAttendee = allParticipants.some((em) => {
          const dom = String(em).split('@')[1]?.toLowerCase();
          return dom && dom !== orgDomain;
        });
        return {
          id: e.id,
          subject: e.subject || 'Untitled Meeting',
          organizer: e.organizer?.emailAddress?.name || targetEmail,
          organizerEmail: e.organizer?.emailAddress?.address || targetEmail,
          attendeesCount: attendeesList.length || 1,
          attendees: attendeesList,
          hasExternalAttendee,
          bodyPreview: String(e.bodyPreview || '').replace(/\s+/g, ' ').trim().slice(0, 400),
          start: startIso,
          end: endIso,
          timeLabel: `${this.formatTimeIst(startIso, iana)} – ${this.formatTimeIst(endIso, iana)} (${tzLabel})`,
          joinUrl: this.extractMeetingJoinUrl(e),
        };
      });
    return { date: dateStr, userEmail: targetEmail, timeZone: iana, events, mode: 'live' };
  }

  /** Extract Teams, Google Meet, or Zoom join link from onlineMeeting, location, or bodyPreview. */
  extractMeetingJoinUrl(e) {
    if (!e) return null;
    if (e.onlineMeeting?.joinUrl) return e.onlineMeeting.joinUrl;
    const text = [
      e.onlineMeetingUrl,
      e.location?.displayName,
      e.location?.uniqueId,
      e.bodyPreview,
      e.body?.content,
    ]
      .filter(Boolean)
      .join(' ');
    const match = text.match(/https?:\/\/(?:teams\.microsoft\.com\/l\/meetup-join\/|teams\.live\.com\/meet\/|meet\.google\.com\/|[\w.-]*zoom\.us\/(?:j|my|wc)\/)[^\s<>"')]+/i);
    return match ? match[0].replace(/[.,;]+$/, '') : null;
  }

  async findCommonFreeSlots(attendeeEmails = [], dateInput = 'today', durationMinutes = 15, organizerEmail = null, includeOrganizer = false, tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const dateStr = this.resolveDateInput(dateInput, iana);
    const org = (organizerEmail || this.defaultOrganizer).trim();
    const baseList = includeOrganizer ? [org, ...attendeeEmails] : [...attendeeEmails];
    const schedulesList = Array.from(new Set(baseList.filter(Boolean)));
    if (!schedulesList.length && org) schedulesList.push(org);
    const busyIntervals = [];
    const workingWindows = [];
    const workingHoursInfo = [];

    const dayNames = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
    const targetDayName = dayNames[new Date(`${dateStr}T12:00:00Z`).getUTCDay()];
    const defaultStartMs = zonedDateTimeToUtcMs(dateStr, '09:30:00', iana);
    const defaultEndMs = zonedDateTimeToUtcMs(dateStr, '18:00:00', iana);

    if (!this.isConfigured) {
      for (const evt of this.demoEvents) {
        if (!evt.start.startsWith(dateStr)) continue;
        const involvesSomeone = schedulesList.some(
          (em) => evt.attendees.includes(em.toLowerCase()) || evt.organizerEmail === em.toLowerCase()
        );
        if (involvesSomeone) {
          busyIntervals.push({ start: new Date(evt.start).getTime(), end: new Date(evt.end).getTime(), subject: evt.subject });
        }
      }
      workingWindows.push({ startMs: defaultStartMs, endMs: defaultEndMs });
    } else {
      const token = await this.getGraphToken();
      const headers = {
        Authorization: `Bearer ${token}`,
        Prefer: 'outlook.timezone="UTC"',
        'Content-Type': 'application/json',
      };
      const queryStartIso = new Date(zonedDateTimeToUtcMs(dateStr, '00:00:00', iana) - 12 * 3600 * 1000).toISOString().slice(0, 19);
      const queryEndIso = new Date(zonedDateTimeToUtcMs(dateStr, '23:59:59', iana) + 12 * 3600 * 1000).toISOString().slice(0, 19);
      const res = await axios.post(
        `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(org)}/calendar/getSchedule`,
        {
          schedules: schedulesList,
          startTime: { dateTime: queryStartIso, timeZone: 'UTC' },
          endTime: { dateTime: queryEndIso, timeZone: 'UTC' },
          availabilityViewInterval: 15,
        },
        { headers }
      );
      for (const sch of res.data.value || []) {
        for (const item of sch.scheduleItems || []) {
          if (item.status && item.status !== 'free') {
            const sIso = `${String(item.start.dateTime).replace(/Z$/i, '')}Z`;
            const eIso = `${String(item.end.dateTime).replace(/Z$/i, '')}Z`;
            busyIntervals.push({
              start: new Date(sIso).getTime(),
              end: new Date(eIso).getTime(),
              subject: item.subject || 'Busy',
            });
          }
        }
        const wh = sch.workingHours;
        if (wh && wh.startTime && wh.endTime) {
          const whIana = toIanaZone(wh.timeZone?.name || iana);
          const days = Array.isArray(wh.daysOfWeek) ? wh.daysOfWeek.map((d) => String(d).toLowerCase()) : null;
          const whStart = String(wh.startTime).slice(0, 5);
          const whEnd = String(wh.endTime).slice(0, 5);
          workingHoursInfo.push({
            user: sch.scheduleId,
            startTime: whStart,
            endTime: whEnd,
            timeZone: whIana,
            tzLabel: getTzShortLabel(whIana),
            isWorkingDay: !days || days.includes(targetDayName),
          });
          if (days && !days.includes(targetDayName)) {
            workingWindows.push({ startMs: 0, endMs: 0 }); // non-working day
          } else {
            const sMs = zonedDateTimeToUtcMs(dateStr, wh.startTime, whIana);
            const eMs = zonedDateTimeToUtcMs(dateStr, wh.endTime, whIana);
            if (!Number.isNaN(sMs) && !Number.isNaN(eMs) && eMs > sMs) {
              workingWindows.push({ startMs: sMs, endMs: eMs });
            }
          }
        }
      }
    }

    // Intersect all participants' Outlook working hours (fall back to organizer's local 09:30-18:00 if none set)
    let dayStartMs = workingWindows.length ? Math.max(...workingWindows.map((w) => w.startMs)) : defaultStartMs;
    let dayEndMs = workingWindows.length ? Math.min(...workingWindows.map((w) => w.endMs)) : defaultEndMs;
    if (dayEndMs <= dayStartMs) {
      return { date: dateStr, timeZone: iana, checkedUsers: schedulesList, workingHoursInfo, freeSlots: [], busyIntervals };
    }

    const isToday = dateStr === this.getDateString(0, iana);
    const minStartMs = isToday ? Math.max(dayStartMs, Date.now()) : dayStartMs;
    const stepMs = 15 * 60 * 1000;
    const minDurMs = (durationMinutes || 15) * 60 * 1000;

    const mergedRanges = [];
    for (let t = dayStartMs; t + stepMs <= dayEndMs; t += stepMs) {
      if (t < minStartMs) continue;
      const slotEnd = t + stepMs;
      const hasConflict = busyIntervals.some((b) => t < b.end && slotEnd > b.start);
      if (!hasConflict) {
        const last = mergedRanges[mergedRanges.length - 1];
        if (last && last.endMs === t) {
          last.endMs = slotEnd;
        } else {
          mergedRanges.push({ startMs: t, endMs: slotEnd });
        }
      }
    }

    const freeSlots = mergedRanges
      .filter((r) => r.endMs - r.startMs >= minDurMs)
      .map((r) => {
        const startIso = new Date(r.startMs).toISOString();
        const endIso = new Date(r.endMs).toISOString();
        return {
          startIso,
          endIso,
          label: `${this.formatTimeIst(startIso, iana)} – ${this.formatTimeIst(endIso, iana)}`,
        };
      });

    return { date: dateStr, timeZone: iana, checkedUsers: schedulesList, workingHoursInfo, freeSlots, busyIntervals };
  }

  async bookTeamsMeeting({ organizerEmail, attendeeEmails = [], subject, startIso, endIso, agenda = '', force = false, includeOrganizer = true }) {
    const callerOrg = (organizerEmail || this.defaultOrganizer).trim();
    const effectiveOrg = !includeOrganizer && attendeeEmails.length >= 1 ? attendeeEmails[0] : callerOrg;
    const effectiveAttendees = !includeOrganizer && attendeeEmails.length >= 1 ? attendeeEmails.slice(1) : attendeeEmails;
    const startMs = new Date(startIso).getTime();
    const endMs = new Date(endIso).getTime();
    const dateStr = new Date(startMs + IST_OFFSET_MS).toISOString().slice(0, 10);

    if (!force) {
      const { busyIntervals, freeSlots } = await this.findCommonFreeSlots(attendeeEmails, dateStr, Math.round((endMs - startMs) / 60000), callerOrg, includeOrganizer);
      const conflict = busyIntervals.find((b) => startMs < b.end && endMs > b.start);
      if (conflict) {
        return {
          success: false,
          conflict: true,
          conflictSubject: conflict.subject,
          suggestedSlots: freeSlots.slice(0, 4),
        };
      }
    }

    if (!this.isConfigured) {
      const newEvt = {
        id: 'demo-evt-' + Date.now(),
        subject: subject || 'Team Sync',
        organizer: effectiveOrg,
        organizerEmail: effectiveOrg.toLowerCase(),
        attendees: Array.from(new Set([effectiveOrg.toLowerCase(), ...effectiveAttendees.map((e) => e.toLowerCase())])),
        start: startIso,
        end: endIso,
        joinUrl: `https://teams.microsoft.com/l/meetup-join/webtual-${Date.now()}`,
      };
      this.demoEvents.push(newEvt);
      return { success: true, event: newEvt, mode: 'demo' };
    }

    const token = await this.getGraphToken();
    const headers = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };
    const payload = {
      subject: subject || 'Teams Meeting',
      body: { contentType: 'HTML', content: agenda || 'Scheduled via Webtual Meeting Assistant' },
      start: { dateTime: new Date(startIso).toISOString(), timeZone: 'UTC' },
      end: { dateTime: new Date(endIso).toISOString(), timeZone: 'UTC' },
      attendees: effectiveAttendees.map((email) => ({ emailAddress: { address: email }, type: 'required' })),
      isOnlineMeeting: true,
      onlineMeetingProvider: 'teamsForBusiness',
    };
    const res = await axios.post(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(effectiveOrg)}/events`, payload, { headers });
    return {
      success: true,
      event: {
        id: res.data.id,
        calendarOwner: effectiveOrg,
        subject: res.data.subject,
        start: startIso,
        end: endIso,
        attendees: attendeeEmails,
        joinUrl: res.data.onlineMeeting?.joinUrl || res.data.webLink,
      },
      mode: 'live',
    };
  }

  async rescheduleMeeting(organizerEmail, eventId, newStartIso, newEndIso) {
    const org = (organizerEmail || this.defaultOrganizer).trim();
    if (!this.isConfigured) {
      const evt = this.demoEvents.find((e) => e.id === eventId);
      if (!evt) return { success: false, error: 'Meeting not found' };
      evt.start = newStartIso;
      evt.end = newEndIso;
      return { success: true, event: evt, mode: 'demo' };
    }
    const token = await this.getGraphToken();
    const headers = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };
    const payload = {
      start: { dateTime: new Date(newStartIso).toISOString(), timeZone: 'UTC' },
      end: { dateTime: new Date(newEndIso).toISOString(), timeZone: 'UTC' },
    };
    const res = await axios.patch(
      `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(org)}/events/${encodeURIComponent(eventId)}`,
      payload,
      { headers }
    );
    return {
      success: true,
      event: {
        id: res.data.id || eventId,
        subject: res.data.subject,
        start: newStartIso,
        end: newEndIso,
        joinUrl: res.data.onlineMeeting?.joinUrl || res.data.webLink || null,
      },
      mode: 'live',
    };
  }

  async cancelMeeting(organizerEmail, eventId) {
    const org = (organizerEmail || this.defaultOrganizer).trim();
    if (!this.isConfigured) {
      const idx = this.demoEvents.findIndex((e) => e.id === eventId);
      if (idx === -1) return { success: false, error: 'Meeting not found' };
      const [removed] = this.demoEvents.splice(idx, 1);
      return { success: true, subject: removed.subject };
    }
    const token = await this.getGraphToken();
    await axios.delete(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(org)}/events/${eventId}`, {
      headers: { Authorization: `Bearer ${token}` },
    });
    return { success: true };
  }

  async updateMeetingAttendees(organizerEmail, eventId, addEmails = [], removeEmails = []) {
    const org = (organizerEmail || this.defaultOrganizer).trim();
    const addSet = addEmails.map((e) => String(e).trim().toLowerCase()).filter(Boolean);
    const remSet = new Set(removeEmails.map((e) => String(e).trim().toLowerCase()).filter(Boolean));

    if (!this.isConfigured) {
      const evt = this.demoEvents.find((e) => e.id === eventId);
      if (!evt) return { success: false, error: 'Meeting not found' };
      const merged = new Set((evt.attendees || []).map((e) => e.toLowerCase()).filter((e) => !remSet.has(e)));
      addSet.forEach((e) => merged.add(e));
      evt.attendees = Array.from(merged);
      return { success: true, attendees: evt.attendees.map((em) => ({ name: em.split('@')[0], email: em })), mode: 'demo' };
    }

    const token = await this.getGraphToken();
    const headers = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };
    const eventUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(org)}/events/${encodeURIComponent(eventId)}`;
    const existingRes = await axios.get(`${eventUrl}?$select=attendees,subject`, { headers });
    const current = (existingRes.data.attendees || []).filter(
      (a) => !remSet.has(String(a.emailAddress?.address || '').toLowerCase())
    );
    const seen = new Set(current.map((a) => String(a.emailAddress?.address || '').toLowerCase()));
    for (const email of addSet) {
      if (!seen.has(email)) {
        seen.add(email);
        current.push({ emailAddress: { address: email }, type: 'required' });
      }
    }
    const patchRes = await axios.patch(eventUrl, { attendees: current }, { headers });
    const updatedList = (patchRes.data.attendees || current).map((a) => ({
      name: a.emailAddress?.name || a.emailAddress?.address || '',
      email: a.emailAddress?.address || '',
    }));
    return { success: true, attendees: updatedList, mode: 'live' };
  }

  _cleanVttTranscript(vttText) {
    return String(vttText || '')
      .replace(/^WEBVTT\s*/i, '')
      .replace(/\d{2}:\d{2}:\d{2}\.\d+\s*-->\s*\d{2}:\d{2}:\d{2}\.\d+[^\n]*/g, '')
      .replace(/<v\s+([^>]+)>/gi, '$1: ')
      .replace(/<\/v>/gi, '')
      .replace(/<[^>]+>/g, '')
      .split('\n')
      .map((l) => l.trim())
      .filter((l) => l && !/^[0-9a-f-]{16,}$/i.test(l) && !/^\d+$/.test(l))
      .join('\n')
      .trim();
  }

  async getMeetingTranscriptText(userEmail, { subject = '', joinUrl = '', organizerEmail = '' } = {}) {
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    if (!this.isConfigured) {
      return {
        available: true,
        transcriptText: 'Avani Shah: Please review multi-timezone slots and Excel PDF/HTML export.\nRina Patel: Multi-timezone slots and Excel export are live for testing.',
      };
    }

    const token = await this.getGraphToken();
    const headers = { Authorization: `Bearer ${token}` };

    let resolvedJoinUrl = String(joinUrl || '').trim();
    let lookupUser = (organizerEmail || targetEmail).trim();

    // If no joinUrl or we want the most recent completed meeting matching subject
    if (subject) {
      try {
        const nowMs = Date.now();
        const twoWeeksAgo = new Date(nowMs - 14 * 24 * 60 * 60 * 1000).toISOString();
        const nowIso = new Date(nowMs).toISOString();
        const calUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendarView?startDateTime=${encodeURIComponent(twoWeeksAgo)}&endDateTime=${encodeURIComponent(nowIso)}&$select=subject,organizer,onlineMeeting,isOnlineMeeting,end&$orderby=end/dateTime desc&$top=30`;
        const calRes = await axios.get(calUrl, { headers });
        const subjLower = subject.trim().toLowerCase();
        const pastMatch = (calRes.data.value || []).find(
          (e) => e.onlineMeeting?.joinUrl && String(e.subject || '').trim().toLowerCase() === subjLower
        );
        if (pastMatch) {
          resolvedJoinUrl = pastMatch.onlineMeeting.joinUrl;
          lookupUser = pastMatch.organizer?.emailAddress?.address || lookupUser;
        }
      } catch (_) {}
    }

    if (!resolvedJoinUrl) {
      return {
        available: false,
        reason: 'no_meeting_link',
        message: 'No Microsoft Teams online meeting link was found for this meeting.',
      };
    }

    const candidateUsers = Array.from(new Set([lookupUser, targetEmail].filter(Boolean)));
    for (const u of candidateUsers) {
      try {
        const escapedUrl = resolvedJoinUrl.replace(/'/g, "''");
        const omUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(u)}/onlineMeetings?$filter=${encodeURIComponent(`JoinWebUrl eq '${escapedUrl}'`)}`;
        const omRes = await axios.get(omUrl, { headers });
        const meeting = (omRes.data.value || [])[0];
        if (!meeting?.id) continue;

        const trUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(u)}/onlineMeetings/${encodeURIComponent(meeting.id)}/transcripts`;
        const trRes = await axios.get(trUrl, { headers });
        const transcripts = trRes.data.value || [];
        if (!transcripts.length) {
          return {
            available: false,
            reason: 'no_transcript',
            message: 'No call transcript was found. Please make sure Transcription or Recording was turned ON during the previous Teams call.',
          };
        }
        const latest = transcripts[transcripts.length - 1];
        const contentUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(u)}/onlineMeetings/${encodeURIComponent(meeting.id)}/transcripts/${encodeURIComponent(latest.id)}/content?$format=text/vtt`;
        const contentRes = await axios.get(contentUrl, { headers, responseType: 'text' });
        const cleanText = this._cleanVttTranscript(contentRes.data);
        if (!cleanText) {
          return {
            available: false,
            reason: 'no_transcript',
            message: 'Transcript file was empty for the previous call.',
          };
        }
        return { available: true, transcriptText: cleanText.slice(0, 12000) };
      } catch (err) {
        const status = err.response?.status;
        if (status === 403 || status === 401) {
          return {
            available: false,
            reason: 'permission_required',
            message: 'Microsoft Teams Call Transcript access requires OnlineMeetingTranscript.Read.All Admin Consent + CsApplicationAccessPolicy (Teams PowerShell) from your IT Admin.',
          };
        }
      }
    }

    return {
      available: false,
      reason: 'no_transcript',
      message: 'No call transcript found for the previous session (Transcription must be ON during the Teams call).',
    };
  }

  async getLastCompletedMeeting(userEmail) {
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    const nowMs = Date.now();
    const weekAgoIso = new Date(nowMs - 7 * 24 * 60 * 60 * 1000).toISOString();
    const nowIso = new Date(nowMs).toISOString();

    if (!this.isConfigured) {
      const past = this.demoEvents
        .filter((e) => new Date(e.end).getTime() <= nowMs)
        .sort((a, b) => new Date(b.end) - new Date(a.end));
      const e = past[0] || this.demoEvents[0];
      if (!e) return null;
      return {
        id: e.id,
        subject: e.subject,
        organizer: e.organizer,
        organizerEmail: e.organizerEmail || targetEmail,
        attendeesCount: e.attendees.length,
        attendees: e.attendees.map((em) => ({ name: em.split('@')[0], email: em })),
        start: e.start,
        end: e.end,
        timeLabel: `${this.formatTimeIst(e.start)} – ${this.formatTimeIst(e.end)} (IST)`,
        joinUrl: e.joinUrl,
        notes: 'Demo meeting agenda & sprint discussion.',
      };
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.timezone="India Standard Time"',
    };
    const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendarView?startDateTime=${encodeURIComponent(weekAgoIso)}&endDateTime=${encodeURIComponent(nowIso)}&$select=id,subject,start,end,organizer,attendees,bodyPreview,location,onlineMeetingUrl,isCancelled,onlineMeeting&$orderby=end/dateTime desc&$top=15`;
    const res = await axios.get(url, { headers });
    const completed = (res.data.value || []).filter(
      (e) =>
        !e.isCancelled &&
        !String(e.subject || '').toLowerCase().startsWith('canceled:') &&
        this.parseIstDate(e.end?.dateTime).getTime() <= nowMs
    );
    const e = completed[0];
    if (!e) return null;

    const attendeesList = (e.attendees || [])
      .map((a) => ({
        name: a.emailAddress?.name || a.emailAddress?.address || '',
        email: a.emailAddress?.address || '',
      }))
      .filter((a) => a.email || a.name);
    const rawNotes = String(e.bodyPreview || '').split(/_{5,}|Microsoft Teams (?:Need help\?|meeting)/i)[0].replace(/\s+/g, ' ').trim();
    const cleanNotes = rawNotes ? rawNotes.slice(0, 260) : '';
    const dateStr = String(e.start?.dateTime || '').slice(0, 10);

    return {
      id: e.id,
      subject: e.subject || 'Untitled Meeting',
      organizer: e.organizer?.emailAddress?.name || targetEmail,
      organizerEmail: e.organizer?.emailAddress?.address || targetEmail,
      attendeesCount: attendeesList.length || 1,
      attendees: attendeesList,
      start: e.start?.dateTime,
      end: e.end?.dateTime,
      date: dateStr,
      timeLabel: `${dateStr}, ${this.formatTimeIst(e.start?.dateTime)} – ${this.formatTimeIst(e.end?.dateTime)} (IST)`,
      joinUrl: this.extractMeetingJoinUrl(e),
      notes: cleanNotes,
    };
  }

  async getRecentEmails(userEmail, top = 20) {
    const targetEmail = (userEmail || this.defaultOrganizer).trim();

    if (!this.isConfigured) {
      return {
        mode: 'demo',
        emails: [
          {
            id: 'demo-mail-1',
            subject: 'Action Required: Upload Required Documents for Ln-103',
            fromName: 'Urvashi Kamani',
            fromEmail: 'urvashi.kamani@webtual.com',
            receivedAt: new Date(Date.now() - 2 * 60 * 60 * 1000).toISOString(),
            receivedLabel: '10:15 AM',
            importance: 'high',
            isRead: false,
            isDirectTo: true,
            preview: 'You were requested to upload required documents for Application ID: Ln-103. Please complete this today.',
            webLink: 'https://outlook.office.com/mail/',
          },
          {
            id: 'demo-mail-2',
            subject: 'Your Product Brochure & Sales Kit - CloudScale Solutions',
            fromName: 'CloudScale Sales AI',
            fromEmail: 'sales@cloudscale.example.com',
            receivedAt: new Date(Date.now() - 26 * 60 * 60 * 1000).toISOString(),
            receivedLabel: 'Yesterday',
            importance: 'normal',
            isRead: true,
            isDirectTo: true,
            preview: 'Attached is the product catalog and pricing guide for AI and Dynamics 365 solutions for client review.',
            webLink: 'https://outlook.office.com/mail/',
          },
          {
            id: 'demo-mail-3',
            subject: 'Q4 Sprint Review Notes & Deployment Timeline',
            fromName: 'Bhargav Mistri',
            fromEmail: 'BMistri@webtual.com',
            receivedAt: new Date(Date.now() - 28 * 60 * 60 * 1000).toISOString(),
            receivedLabel: 'Yesterday',
            importance: 'normal',
            isRead: true,
            isDirectTo: false,
            preview: 'Shared sprint review action items and deployment timeline for this week.',
            webLink: 'https://outlook.office.com/mail/',
          },
        ],
      };
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.body-content-type="text"',
    };
    const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/mailFolders/inbox/messages?$top=${top}&$orderby=receivedDateTime desc&$select=id,subject,from,receivedDateTime,importance,isRead,bodyPreview,body,webLink,toRecipients,conversationId`;
    const res = await axios.get(url, { headers });
    const todayStr = this.getDateString(0);
    const yesterdayStr = this.getDateString(-1);

    const cleanBodyText = (raw) => {
      return String(raw || '')
        .replace(/<style[\s\S]*?<\/style>/gi, ' ')
        .replace(/<script[\s\S]*?<\/script>/gi, ' ')
        .replace(/<br\s*\/?>/gi, '\n')
        .replace(/<\/(p|div|li|tr|h[1-6])>/gi, '\n')
        .replace(/<[^>]+>/g, ' ')
        .replace(/&nbsp;/gi, ' ')
        .replace(/&amp;/gi, '&')
        .replace(/&lt;/gi, '<')
        .replace(/&gt;/gi, '>')
        .replace(/&quot;/gi, '"')
        .replace(/\r\n/g, '\n')
        .replace(/[ \t]{2,}/g, ' ')
        .replace(/\n{3,}/g, '\n\n')
        .trim();
    };

    const emails = (res.data.value || []).map((m) => {
      const dt = m.receivedDateTime || new Date().toISOString();
      const istDate = new Date(new Date(dt).getTime() + IST_OFFSET_MS).toISOString().slice(0, 10);
      const timeStr = this.formatTimeIst(dt).toUpperCase();
      const receivedLabel =
        istDate === todayStr ? timeStr : istDate === yesterdayStr ? `Yesterday, ${timeStr}` : `${istDate}, ${timeStr}`;

      const toList = (m.toRecipients || []).map((r) => (r.emailAddress?.address || '').toLowerCase());
      const rawBody = cleanBodyText(m.body?.content || m.bodyPreview || '');
      return {
        id: m.id,
        conversationId: m.conversationId || '',
        subject: m.subject || '(No Subject)',
        fromName: m.from?.emailAddress?.name || m.from?.emailAddress?.address || 'Unknown',
        fromEmail: m.from?.emailAddress?.address || '',
        receivedAt: dt,
        receivedLabel,
        isToday: istDate === todayStr,
        importance: String(m.importance || 'normal').toLowerCase(),
        isRead: Boolean(m.isRead),
        isDirectTo: toList.includes(targetEmail.toLowerCase()),
        preview: String(m.bodyPreview || '').replace(/\s+/g, ' ').trim().slice(0, 320),
        bodyText: rawBody.slice(0, 3500),
        webLink: m.webLink || 'https://outlook.office.com/mail/',
      };
    });

    return { mode: 'live', emails };
  }

  async sendEmailReply({ userEmail, messageId, toEmail, subject, body }) {
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    const cleanBody = String(body || '').trim();
    if (!cleanBody) throw new Error('Reply body cannot be empty.');

    if (!this.isConfigured || String(messageId || '').startsWith('demo-')) {
      return { mode: 'demo', sent: true, to: toEmail || targetEmail, subject: subject || 'Re: Email' };
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
    };

    if (messageId) {
      await axios.post(
        `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/messages/${encodeURIComponent(messageId)}/reply`,
        { comment: cleanBody },
        { headers }
      );
      return { mode: 'live', sent: true, to: toEmail || 'Original sender', subject: subject || 'Re: Email' };
    }

    if (!toEmail) throw new Error('Recipient email address is required.');
    await axios.post(
      `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/sendMail`,
      {
        message: {
          subject: subject || 'Re: Follow-up',
          body: { contentType: 'Text', content: cleanBody },
          toRecipients: [{ emailAddress: { address: toEmail } }],
        },
        saveToSentItems: true,
      },
      { headers }
    );
    return { mode: 'live', sent: true, to: toEmail, subject: subject || 'Re: Follow-up' };
  }

  async getWeeklyMeetingStats(userEmail, tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const offMs = getTzOffsetMs(iana);
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    const nowLocal = new Date(Date.now() + offMs);
    const dayOfWeek = nowLocal.getUTCDay(); // 0=Sun..6=Sat
    const diffToMon = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;

    const thisMonLocal = new Date(Date.UTC(nowLocal.getUTCFullYear(), nowLocal.getUTCMonth(), nowLocal.getUTCDate() + diffToMon));
    const thisMonStr = thisMonLocal.toISOString().slice(0, 10);
    const thisSunStr = new Date(thisMonLocal.getTime() + 6 * 86400000).toISOString().slice(0, 10);

    const lastMonStr = new Date(thisMonLocal.getTime() - 7 * 86400000).toISOString().slice(0, 10);
    const lastSunStr = new Date(thisMonLocal.getTime() - 86400000).toISOString().slice(0, 10);

    const toLocalDateStr = (iso) => {
      const d = new Date(iso);
      if (Number.isNaN(d.getTime())) return '';
      return new Date(d.getTime() + getTzOffsetMs(iana, d)).toISOString().slice(0, 10);
    };

    const dayNames = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
    const buildSummary = (thisEvents, lastEvents) => {
      const calcHours = (list) => {
        const totalMin = list.reduce((sum, e) => {
          const s = new Date(e.startIso || e.start).getTime();
          const en = new Date(e.endIso || e.end).getTime();
          const mins = Number.isFinite(s) && Number.isFinite(en) && en > s ? (en - s) / 60000 : 30;
          return sum + Math.min(mins, 480);
        }, 0);
        return Math.round((totalMin / 60) * 10) / 10;
      };

      const thisWeekCount = thisEvents.length;
      const lastWeekCount = lastEvents.length;
      const thisWeekHours = calcHours(thisEvents);
      const lastWeekHours = calcHours(lastEvents);

      const diff = thisWeekCount - lastWeekCount;
      const deltaLabel = diff > 0 ? `+${diff} mtg` : `${diff} mtg`;

      const dailyBreakdown = dayNames.map((dayLabel, i) => {
        const dStr = new Date(thisMonLocal.getTime() + i * 86400000).toISOString().slice(0, 10);
        const dayEvents = thisEvents.filter((e) => (e.localDateStr || String(e.start || '').slice(0, 10)) === dStr);
        return {
          dayLabel,
          dateStr: dStr,
          count: dayEvents.length,
          hours: calcHours(dayEvents),
        };
      });

      const fmtHours = (h) => (Number.isInteger(h) ? `${h}h` : `${h.toFixed(1)}h`);
      return {
        thisWeekCount,
        thisWeekHours,
        thisWeekHoursLabel: fmtHours(thisWeekHours),
        lastWeekCount,
        lastWeekHours,
        deltaLabel,
        weekRange: `${thisMonStr} – ${thisSunStr}`,
        dailyBreakdown,
      };
    };

    if (!this.isConfigured) {
      const demoThis = this.demoEvents.filter((e) => e.start.slice(0, 10) >= thisMonStr && e.start.slice(0, 10) <= thisSunStr);
      return buildSummary(demoThis, []);
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.timezone="UTC"',
    };
    const fetchRange = async (startStr, endStr) => {
      const startDt = encodeURIComponent(new Date(zonedDateTimeToUtcMs(startStr, '00:00:00', iana)).toISOString());
      const endDt = encodeURIComponent(new Date(zonedDateTimeToUtcMs(endStr, '23:59:59', iana)).toISOString());
      const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendarView?startDateTime=${startDt}&endDateTime=${endDt}&$select=id,subject,start,end,attendees,isOnlineMeeting,isCancelled,showAs&$top=50`;
      const res = await axios.get(url, { headers });
      return (res.data.value || [])
        .filter((e) => this.isActualMeeting(e))
        .map((e) => {
          const startIso = e.start?.dateTime ? `${String(e.start.dateTime).replace(/Z$/i, '')}Z` : '';
          const endIso = e.end?.dateTime ? `${String(e.end.dateTime).replace(/Z$/i, '')}Z` : '';
          return {
            startIso,
            endIso,
            localDateStr: toLocalDateStr(startIso),
          };
        });
    };

    const [thisEvents, lastEvents] = await Promise.all([
      fetchRange(thisMonStr, thisSunStr),
      fetchRange(lastMonStr, lastSunStr),
    ]);
    return buildSummary(thisEvents, lastEvents);
  }

  async getMonthMeetings(userEmail, year, month, tz = DEFAULT_TZ) {
    const iana = toIanaZone(tz);
    const tzLabel = this.getTzLabel(iana);
    const offMs = getTzOffsetMs(iana);
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    const nowLocal = new Date(Date.now() + offMs);
    const y = Number(year) || nowLocal.getUTCFullYear();
    const m = Number(month) || (nowLocal.getUTCMonth() + 1); // 1-12
    const mm = String(m).padStart(2, '0');
    const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
    const startStr = `${y}-${mm}-01`;
    const endStr = `${y}-${mm}-${String(lastDay).padStart(2, '0')}`;

    if (!this.isConfigured) {
      const events = this.demoEvents
        .filter((e) => {
          const d = e.start.slice(0, 10);
          return d >= startStr && d <= endStr;
        })
        .map((e) => ({
          id: e.id,
          subject: e.subject,
          dateStr: e.start.slice(0, 10),
          start: e.start,
          end: e.end,
          timeLabel: `${this.formatTimeIst(e.start, iana)} – ${this.formatTimeIst(e.end, iana)} (${tzLabel})`,
          organizer: e.organizer,
          organizerEmail: e.organizerEmail || targetEmail,
          attendees: (e.attendees || []).map((a) => ({ name: a.name || a.email || '', email: a.email || '' })),
          attendeesCount: e.attendees.length,
          joinUrl: e.joinUrl,
        }));
      return { year: y, month: m, timeZone: iana, events };
    }

    const token = await this.getGraphToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.timezone="UTC"',
    };
    const startDt = encodeURIComponent(new Date(zonedDateTimeToUtcMs(startStr, '00:00:00', iana)).toISOString());
    const endDt = encodeURIComponent(new Date(zonedDateTimeToUtcMs(endStr, '23:59:59', iana)).toISOString());
    const url = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendarView?startDateTime=${startDt}&endDateTime=${endDt}&$select=id,subject,start,end,organizer,attendees,isOnlineMeeting,onlineMeeting,onlineMeetingUrl,location,bodyPreview,isCancelled,showAs&$orderby=start/dateTime&$top=100`;
    const res = await axios.get(url, { headers });

    const events = (res.data.value || [])
      .filter((e) => this.isActualMeeting(e))
      .map((e) => {
        const startIso = e.start?.dateTime ? `${String(e.start.dateTime).replace(/Z$/i, '')}Z` : '';
        const endIso = e.end?.dateTime ? `${String(e.end.dateTime).replace(/Z$/i, '')}Z` : '';
        const dObj = new Date(startIso);
        const localDateStr = Number.isNaN(dObj.getTime())
          ? ''
          : new Date(dObj.getTime() + getTzOffsetMs(iana, dObj)).toISOString().slice(0, 10);
        return {
          id: e.id,
          subject: e.subject || 'Untitled Meeting',
          dateStr: localDateStr,
          start: startIso,
          end: endIso,
          timeLabel: `${this.formatTimeIst(startIso, iana)} – ${this.formatTimeIst(endIso, iana)} (${tzLabel})`,
          organizer: e.organizer?.emailAddress?.name || targetEmail,
          organizerEmail: e.organizer?.emailAddress?.address || targetEmail,
          attendees: (e.attendees || []).map((a) => ({
            name: a.emailAddress?.name || a.emailAddress?.address || '',
            email: a.emailAddress?.address || '',
          })).filter((a) => a.email || a.name),
          attendeesCount: (e.attendees || []).length || 1,
          joinUrl: this.extractMeetingJoinUrl(e),
        };
      });
    return { year: y, month: m, timeZone: iana, events };
  }

  /**
   * Fetch team birthdays from user's Microsoft 365 Outlook "Birthdays" calendar and optional HR birthdays.json.
   * Note: Microsoft Graph Application tokens do not expose user.birthday on /users, so Outlook Birthdays calendar + HR list are used.
   */
  async getTeamBirthdays(userEmail) {
    const fs = require('fs');
    const path = require('path');
    const targetEmail = (userEmail || this.defaultOrganizer).trim();
    const nowIst = new Date(Date.now() + IST_OFFSET_MS);
    const todayY = nowIst.getUTCFullYear();
    const todayM = nowIst.getUTCMonth() + 1;
    const todayD = nowIst.getUTCDate();
    const todayUtcMs = Date.UTC(todayY, todayM - 1, todayD);

    const byKey = new Map();

    // 1. Check Microsoft 365 Outlook "Birthdays" calendar (live Graph API)
    if (this.isConfigured) {
      try {
        const token = await this.getGraphToken();
        const headers = { Authorization: `Bearer ${token}` };
        const calRes = await axios.get(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendars`, { headers, timeout: 5000 });
        const bCal = (calRes.data.value || []).find((c) => /birthday/i.test(c.name));
        if (bCal) {
          const evRes = await axios.get(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(targetEmail)}/calendars/${encodeURIComponent(bCal.id)}/events?$top=50`, { headers, timeout: 5000 });
          for (const ev of (evRes.data.value || [])) {
            const mmdd = String(ev.start?.dateTime || '').slice(5, 10);
            const rawName = String(ev.subject || '').replace(/'s birthday/i, '').trim();
            if (rawName && /^\d{2}-\d{2}$/.test(mmdd)) {
              byKey.set(rawName.toLowerCase(), {
                name: rawName,
                email: '',
                role: 'Microsoft 365',
                mmdd,
              });
            }
          }
        }
      } catch (_) { }
    }

    // 2. Also load optional local birthdays.json (if HR populates real entries)
    try {
      const filePath = path.join(__dirname, 'birthdays.json');
      if (fs.existsSync(filePath)) {
        const list = JSON.parse(fs.readFileSync(filePath, 'utf8'));
        if (Array.isArray(list)) {
          for (const item of list) {
            const key = String(item.email || item.name || '').toLowerCase();
            if (key && /^\d{2}-\d{2}$/.test(String(item.mmdd || ''))) {
              byKey.set(key, {
                name: item.name,
                email: item.email || '',
                role: item.role || 'Team Member',
                mmdd: item.mmdd,
              });
            }
          }
        }
      }
    } catch (_) { }

    const monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const enriched = [...byKey.values()].map((b) => {
      const [mm, dd] = b.mmdd.split('-').map(Number);
      let targetMs = Date.UTC(todayY, mm - 1, dd);
      if (targetMs < todayUtcMs) targetMs = Date.UTC(todayY + 1, mm - 1, dd);
      const daysUntil = Math.round((targetMs - todayUtcMs) / 86400000);
      return {
        ...b,
        daysUntil,
        dateLabel: `${monthNames[mm - 1]} ${dd}`,
      };
    }).sort((a, b) => a.daysUntil - b.daysUntil);

    return {
      todayBirthdays: enriched.filter((b) => b.daysUntil === 0),
      upcomingBirthdays: enriched.filter((b) => b.daysUntil > 0).slice(0, 3),
      nextBirthday: enriched[0] || null,
    };
  }
}

module.exports = new GraphService();
