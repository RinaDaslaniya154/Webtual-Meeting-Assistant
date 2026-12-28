const fs = require('fs');
const path = require('path');

// On Azure App Service (Linux/Windows), /home persists across app restarts and deployments.
const PERSIST_DIR = process.env.WEBSITE_INSTANCE_ID && fs.existsSync('/home')
  ? '/home/wma-data'
  : __dirname;
const STORE_PATH = path.join(PERSIST_DIR, 'tenants.json');

function readStore() {
  try {
    if (!fs.existsSync(STORE_PATH)) return {};
    const raw = fs.readFileSync(STORE_PATH, 'utf8');
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function writeStore(data) {
  fs.mkdirSync(path.dirname(STORE_PATH), { recursive: true });
  fs.writeFileSync(STORE_PATH, JSON.stringify(data, null, 2), 'utf8');
}

function getTenant(tenantId) {
  const tid = String(tenantId || '').trim().toLowerCase();
  if (!tid) return null;
  const all = readStore();
  return all[tid] || null;
}

function upsertTenant(tenantId, patch = {}) {
  const tid = String(tenantId || '').trim().toLowerCase();
  if (!tid) return null;
  const all = readStore();
  const prev = all[tid] || { tenantId: tid };
  all[tid] = {
    ...prev,
    ...patch,
    tenantId: tid,
    updatedAt: new Date().toISOString(),
  };
  writeStore(all);
  return all[tid];
}

function isHomeTenant(tenantId) {
  const home = String(process.env.TENANT_ID || '').trim().toLowerCase();
  const tid = String(tenantId || '').trim().toLowerCase();
  if (!tid) return true;
  return Boolean(home && tid === home);
}

module.exports = {
  getTenant,
  upsertTenant,
  isHomeTenant,
};
