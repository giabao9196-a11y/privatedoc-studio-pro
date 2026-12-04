const crypto = require('crypto');
const fs = require('fs');
const path = require('path');

const LICENSE_PUBLIC_KEY_PEM = `-----BEGIN PUBLIC KEY-----
MCowBQYDK2VwAyEAozeMWskod8vjHPn4PuMIu7qLHafhnLHXQGLUiJoFYZs=
-----END PUBLIC KEY-----`;

const PURCHASE_URL = 'https://privatedocstudio.vn/pro';
const FREE_OCR_PAGE_LIMIT = 2;

function getFreeLicenseState(reason = 'NOT_ACTIVATED', extra = {}) {
  return {
    valid: false,
    isPro: false,
    reason,
    plan: 'free',
    email: null,
    name: null,
    issuedAt: null,
    expiresAt: null,
    licenseId: null,
    activatedAt: null,
    ...extra
  };
}

function normalizeLicenseKey(rawKey) {
  return String(rawKey || '').replace(/\s+/g, '').trim();
}

function verifyLicenseKey(rawKey) {
  const normalized = normalizeLicenseKey(rawKey);
  if (!normalized) {
    return getFreeLicenseState('EMPTY');
  }
  if (!normalized.startsWith('PDSPRO-')) {
    return getFreeLicenseState('INVALID_FORMAT');
  }

  const body = normalized.slice('PDSPRO-'.length);
  const parts = body.split('.');
  if (parts.length !== 2 || !parts[0] || !parts[1]) {
    return getFreeLicenseState('INVALID_FORMAT');
  }

  const [payloadB64, sigB64] = parts;
  let sigBuf;
  try {
    sigBuf = Buffer.from(sigB64, 'base64url');
  } catch (e) {
    return getFreeLicenseState('INVALID_FORMAT');
  }

  let sigOk = false;
  try {
    sigOk = crypto.verify(
      null,
      Buffer.from(payloadB64, 'utf8'),
      LICENSE_PUBLIC_KEY_PEM,
      sigBuf
    );
  } catch (e) {
    sigOk = false;
  }

  if (!sigOk) {
    return getFreeLicenseState('INVALID_SIGNATURE');
  }

  let payload;
  try {
    payload = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf8'));
  } catch (e) {
    return getFreeLicenseState('INVALID_PAYLOAD');
  }

  if (
    !payload ||
    typeof payload !== 'object' ||
    payload.v !== 1 ||
    typeof payload.p !== 'string' ||
    !payload.p.startsWith('pro') ||
    typeof payload.e !== 'string' ||
    !payload.e.trim()
  ) {
    return getFreeLicenseState('INVALID_PAYLOAD');
  }

  if (payload.x) {
    const expMs = Date.parse(`${payload.x}T23:59:59.999Z`);
    if (!Number.isFinite(expMs) || expMs < Date.now()) {
      return getFreeLicenseState('EXPIRED', {
        email: payload.e.trim(),
        name: payload.n ? String(payload.n) : '',
        issuedAt: payload.i || null,
        expiresAt: payload.x,
        licenseId: payload.id || null
      });
    }
  }

  return {
    valid: true,
    isPro: true,
    reason: 'OK',
    plan: payload.p,
    email: payload.e.trim(),
    name: payload.n ? String(payload.n).trim() : '',
    issuedAt: payload.i || null,
    expiresAt: payload.x || null,
    licenseId: payload.id || '',
    activatedAt: null
  };
}

function loadStoredLicense(storagePath) {
  if (!storagePath || !fs.existsSync(storagePath)) {
    return getFreeLicenseState('NOT_ACTIVATED');
  }
  try {
    const raw = fs.readFileSync(storagePath, 'utf8');
    const parsed = JSON.parse(raw);
    const verified = verifyLicenseKey(parsed && parsed.key);
    if (!verified.valid) {
      return verified;
    }
    return {
      ...verified,
      activatedAt: parsed.activatedAt || null
    };
  } catch (e) {
    return getFreeLicenseState('CORRUPT_STORE');
  }
}

function activateLicenseKey(rawKey, storagePath) {
  const normalized = normalizeLicenseKey(rawKey);
  const verified = verifyLicenseKey(normalized);
  if (!verified.valid) {
    return verified;
  }

  const activatedAt = new Date().toISOString();
  if (storagePath) {
    fs.mkdirSync(path.dirname(storagePath), { recursive: true });
    fs.writeFileSync(
      storagePath,
      JSON.stringify({ key: normalized, activatedAt }, null, 2),
      'utf8'
    );
  }

  return {
    ...verified,
    activatedAt
  };
}

function deactivateLicense(storagePath) {
  if (storagePath && fs.existsSync(storagePath)) {
    fs.unlinkSync(storagePath);
  }
  return getFreeLicenseState('DEACTIVATED');
}

module.exports = {
  LICENSE_PUBLIC_KEY_PEM,
  PURCHASE_URL,
  FREE_OCR_PAGE_LIMIT,
  normalizeLicenseKey,
  verifyLicenseKey,
  loadStoredLicense,
  activateLicenseKey,
  deactivateLicense
};
