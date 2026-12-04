const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const { verifyLicenseKey } = require('../src/engine/licenseManager');

const DEFAULT_PRIVATE_KEY_PATH = path.join(__dirname, '..', '.secrets', 'ed25519_private.pem');

function formatIsoDate(date) {
  return date.toISOString().slice(0, 10);
}

function signLicensePayload(payload, privateKeyPem) {
  const cleanPayload = {
    v: 1,
    p: payload.p || 'pro-lifetime',
    e: String(payload.e || '').trim(),
    n: payload.n ? String(payload.n).trim() : '',
    i: payload.i || formatIsoDate(new Date()),
    x: payload.x || null,
    id: payload.id || `LIC-${crypto.randomBytes(4).toString('hex').toUpperCase()}`
  };

  if (!cleanPayload.e) {
    throw new Error('Email is required to sign a license key.');
  }
  if (!cleanPayload.p.startsWith('pro')) {
    throw new Error('Plan must start with "pro" (e.g. pro-lifetime or pro-yearly).');
  }

  const payloadB64 = Buffer.from(JSON.stringify(cleanPayload), 'utf8').toString('base64url');
  const sigBuf = crypto.sign(null, Buffer.from(payloadB64, 'utf8'), privateKeyPem);
  const sigB64 = sigBuf.toString('base64url');
  return `PDSPRO-${payloadB64}.${sigB64}`;
}

function parseCliArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (token.startsWith('--')) {
      const key = token.slice(2);
      const next = argv[i + 1];
      if (next !== undefined && !next.startsWith('--')) {
        args[key] = next;
        i++;
      } else {
        args[key] = true;
      }
    }
  }
  return args;
}

if (require.main === module) {
  const args = parseCliArgs(process.argv.slice(2));

  if (args.verify) {
    const res = verifyLicenseKey(String(args.verify));
    console.log(JSON.stringify(res, null, 2));
    process.exit(res.valid ? 0 : 1);
  }

  if (!args.email || typeof args.email !== 'string') {
    console.error(
      'Usage:\n' +
        '  Generate: node scripts/keygen.js --email "user@domain.com" [--name "Name"] [--plan pro-lifetime|pro-yearly] [--days 365]\n' +
        '  Verify:   node scripts/keygen.js --verify "PDSPRO-..."'
    );
    process.exit(1);
  }

  const keyPath = args.key ? path.resolve(String(args.key)) : DEFAULT_PRIVATE_KEY_PATH;
  if (!fs.existsSync(keyPath)) {
    console.error(`Private key not found at: ${keyPath}`);
    process.exit(1);
  }

  const privateKeyPem = fs.readFileSync(keyPath, 'utf8');
  const plan = args.plan === 'pro-yearly' ? 'pro-yearly' : 'pro-lifetime';
  let expiresAt = null;
  if (args.days !== undefined) {
    const daysNum = parseInt(args.days, 10);
    if (Number.isFinite(daysNum)) {
      const d = new Date(Date.now() + daysNum * 86400000);
      expiresAt = formatIsoDate(d);
    }
  } else if (plan === 'pro-yearly') {
    const d = new Date(Date.now() + 365 * 86400000);
    expiresAt = formatIsoDate(d);
  }

  const licenseKey = signLicensePayload(
    {
      p: plan,
      e: args.email,
      n: args.name || '',
      i: formatIsoDate(new Date()),
      x: expiresAt
    },
    privateKeyPem
  );

  const check = verifyLicenseKey(licenseKey);
  console.log('=== PRIVATEDOC STUDIO PRO — LICENSE KEY ===');
  console.log(`Plan:       ${check.plan}`);
  console.log(`Email:      ${check.email}`);
  if (check.name) console.log(`Name:       ${check.name}`);
  console.log(`Issued:     ${check.issuedAt}`);
  console.log(`Expires:    ${check.expiresAt || 'Never (Lifetime)'}`);
  console.log(`License ID: ${check.licenseId}`);
  console.log(`Verified:   ${check.valid}`);
  console.log('\nLICENSE_KEY:');
  console.log(licenseKey);
}

module.exports = {
  DEFAULT_PRIVATE_KEY_PATH,
  signLicensePayload
};
