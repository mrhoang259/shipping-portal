import fs from 'node:fs';
import path from 'node:path';
import { chromium } from 'playwright';

const envPath = path.resolve(process.cwd(), '.env.local');
const env = {};
if (fs.existsSync(envPath)) {
  for (const line of fs.readFileSync(envPath, 'utf8').split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Z0-9_]+)\s*=\s*(.*)\s*$/);
    if (m) env[m[1]] = m[2].replace(/^['"]|['"]$/g, '');
  }
}

const TARGET_URL = 'https://wsvlightspray.vercel.app/shipments';
const USERNAME = env.LIGHTSPRAY_USER || '';
const PASSWORD = env.LIGHTSPRAY_PASS || '';
const AUTH_FILE = path.resolve(process.cwd(), 'scripts/lightspray-auth.json');

const [, , poArg, deliveryDateRaw, recipientArg, noteArg, ...flags] = process.argv;
const COMMIT = flags.includes('--commit');
const RECIPIENT = recipientArg || 'ASP';

if (!poArg || !deliveryDateRaw) {
  console.log('Cach dung: node scripts/sync-lightspray-asp.mjs <PO1,PO2,...> <YYYY-MM-DD> [ASP] [NOTE] [--commit]');
  process.exit(1);
}

const poList = poArg.split(',').map((s) => s.trim()).filter(Boolean);
const deliveryDate = deliveryDateRaw.slice(0, 10);

const t0 = Date.now();
const log = (msg) => console.log(`[+${((Date.now() - t0) / 1000).toFixed(1)}s] ${msg}`);

const browser = await chromium.launch({ headless: false });
const context = await browser.newContext({
  viewport: { width: 1440, height: 900 },
  ...(fs.existsSync(AUTH_FILE) ? { storageState: AUTH_FILE } : {}),
});
const page = await context.newPage();

try {
  log(`1. Mo ${TARGET_URL} ...`);
  await page.goto(TARGET_URL, { waitUntil: 'domcontentloaded' });

  if (page.url().includes('/login')) {
    log('2. Dang nhap bang the Employee ID...');
    const empTab = page
      .getByRole('tab', { name: /Employee ID/i })
      .or(page.getByRole('button', { name: /Employee ID/i }))
      .or(page.getByText('Employee ID', { exact: true }))
      .first();
    if ((await empTab.count()) > 0) await empTab.click();

    await page.getByPlaceholder(/A001/i).or(page.locator('input[type="text"]')).first().fill(USERNAME);
    await page
      .locator('input[type="password"], input[type="tel"], input[inputmode="numeric"]')
      .or(page.locator('form input').nth(1))
      .first()
      .fill(PASSWORD);
    await page.getByRole('button', { name: /^Sign in$/i }).first().click();

    await page.waitForURL((u) => !u.pathname.includes('/login'), { timeout: 15000 });
    await context.storageState({ path: AUTH_FILE });
    if (!page.url().includes('/shipments')) {
      await page.goto(TARGET_URL, { waitUntil: 'domcontentloaded' });
    }
  }

  // Tích chọn 1 hoặc nhiều PO Upper
  log(`3. Tim va tich ${poList.length} PO Upper: ${poList.join(', ')} ...`);
  for (const po of poList) {
    const poRow = page.locator('tr', { hasText: po }).first();
    await poRow.waitFor({ state: 'visible', timeout: 15000 });
    const cb = poRow.locator('input[type="checkbox"], [role="checkbox"]').first();
    await cb.click({ force: true });
    log(`   -> Da tich ${po}`);
  }

  // Bấm Create shipment · delivery
  const createBtn = page.locator('button:has-text("Create shipment"), [role="button"]:has-text("Create shipment")').first();
  await createBtn.waitFor({ state: 'visible', timeout: 10000 });
  await createBtn.click();
  log('   -> Da bam Create shipment · delivery');

  // Chờ popup Create upper delivery
  const dialog = page.locator('[role="dialog"]').first();
  await dialog.waitFor({ state: 'visible', timeout: 10000 });

  // Điền Delivery date
  const dateInput = dialog.locator('input[type="date"]').first();
  await dateInput.waitFor({ state: 'visible', timeout: 10000 });
  await dateInput.evaluate((el, val) => {
    const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
    setter.call(el, val);
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }, deliveryDate);
  await page.waitForTimeout(200);
  log(`4. Delivery date value="${await dateInput.inputValue()}"`);

  // Chọn Recipient = ASP
  const recipientSelect = dialog.locator('select').first();
  await recipientSelect.waitFor({ state: 'visible', timeout: 10000 });
  await recipientSelect.selectOption({ label: RECIPIENT });
  await page.waitForTimeout(200);
  log(`5. Recipient="${RECIPIENT}"`);

  // Điền Note nếu có
  if (noteArg && noteArg.trim()) {
    const noteInput = dialog.locator('input[type="text"], input:not([type="hidden"]):not([type="date"])').first();
    if ((await noteInput.count()) > 0) {
      await noteInput.fill(noteArg.trim());
    }
  }

  const recordBtn = dialog.getByRole('button', { name: /Record delivery/i }).first();
  const canRecord = await recordBtn.isEnabled();
  log(`6. Nut Record delivery enabled=${canRecord}`);

  if (COMMIT) {
    if (!canRecord) throw new Error('Nut Record delivery dang bi khoa (disabled)!');
    await recordBtn.click();
    log('   -> DA BAM RECORD DELIVERY!');
    try {
      await dialog.waitFor({ state: 'hidden', timeout: 15000 });
      log('   -> Popup da dong, ASP da luu thanh cong!');
    } catch {
      await page.waitForTimeout(3000);
      log('   -> Da cho 3s sau khi bam Record delivery.');
    }
  } else {
    log('   -> [DRY RUN] Dung truoc nut Record delivery de anh kiem tra. Dong trinh duyet sau 2 phut.');
    await page.waitForTimeout(120000);
  }
} catch (err) {
  console.error('LOI:', err.message);
  process.exitCode = 1;
} finally {
  await browser.close();
}
