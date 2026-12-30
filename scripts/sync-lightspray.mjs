import fs from 'node:fs';
import path from 'node:path';
import { chromium } from 'playwright';

// Đọc .env.local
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

const [, , poNumber, shipDate, bookingNo, ...flags] = process.argv;
const COMMIT = flags.includes('--commit');

if (!poNumber || !shipDate) {
  console.log('Cach dung: node scripts/sync-lightspray.mjs <PO> <YYYY-MM-DD> [BOOKING] [--commit]');
  process.exit(1);
}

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

  // Nếu bị chuyển về /login thì đăng nhập 1 lần rồi lưu session
  if (page.url().includes('/login')) {
    log('2. Dang nhap bang the Employee ID...');
    const empTab = page
      .getByRole('tab', { name: /Employee ID/i })
      .or(page.getByRole('button', { name: /Employee ID/i }))
      .or(page.getByText('Employee ID', { exact: true }))
      .first();
    await empTab.waitFor({ state: 'visible', timeout: 10000 });
    await empTab.click();

    await page
      .getByPlaceholder(/A001/i)
      .or(page.locator('input[type="text"], input[type="email"]'))
      .or(page.locator('form input').first())
      .first()
      .fill(USERNAME);
    await page
      .locator('input[type="password"], input[type="tel"], input[inputmode="numeric"]')
      .or(page.locator('form input').nth(1))
      .first()
      .fill(PASSWORD);
    await page.getByRole('button', { name: /^Sign in$/i }).first().click();

    await page.waitForURL((u) => !u.pathname.includes('/login'), { timeout: 15000 });
    await context.storageState({ path: AUTH_FILE });
    log('   -> Da luu session vao scripts/lightspray-auth.json');
    if (!page.url().includes('/shipments')) {
      await page.goto(TARGET_URL, { waitUntil: 'domcontentloaded' });
    }
  }

  // Bước 1: Tìm và tích PO thật nhanh
  log(`3. Tim va tich PO ${poNumber} ...`);
  const poRow = page.locator('tr', { hasText: poNumber }).first();
  await poRow.waitFor({ state: 'visible', timeout: 15000 });
  const cb = poRow.locator('input[type="checkbox"], [role="checkbox"]').first();
  await cb.click({ force: true });
  log(`   -> Da tich ${poNumber}`);

  // Bước 2: Bấm Create shipment · delivery
  const createBtn = page.locator('button:has-text("Create shipment"), [role="button"]:has-text("Create shipment")').first();
  await createBtn.waitFor({ state: 'visible', timeout: 10000 });
  await createBtn.click();
  log('   -> Da bam Create shipment · delivery');

  // Bước 3: Chờ popup New shipment và điền Ship date + Booking number
  const dialog = page.locator('[role="dialog"]').first();
  await dialog.waitFor({ state: 'visible', timeout: 10000 });
  await page.waitForTimeout(300);

  const dateInput = dialog.locator('input[type="date"]').first();
  await dateInput.waitFor({ state: 'visible', timeout: 10000 });

  // Thử fill chuẩn HTML5 trước
  await dateInput.click();
  await dateInput.fill(shipDate);
  await dateInput.blur();
  await page.waitForTimeout(300);

  // Nếu vẫn còn cảnh báo đỏ "Enter the ship date", gõ trực tiếp mmddyyyy (12242026)
  const warn = dialog.getByText(/Enter the ship date/i);
  if ((await warn.count()) > 0 && (await warn.first().isVisible())) {
    const [yyyy, mm, dd] = shipDate.split('-');
    await dateInput.click({ position: { x: 15, y: 15 } });
    await page.keyboard.type(`${mm}${dd}${yyyy}`, { delay: 60 });
    await dateInput.blur();
    await page.waitForTimeout(300);
  }

  const dateVal = await dateInput.inputValue();
  const warnStillThere = (await warn.count()) > 0 && (await warn.first().isVisible());
  log(`4. Ship date value="${dateVal}" | Con canh bao do=${warnStillThere}`);

  // Bước 4: Điền Booking number (ô input hiển thị thứ 2 bên trong popup, ngay sau Ship date)
  if (bookingNo) {
    const bookingInput = dialog.locator('input:not([type="hidden"])').nth(1);
    await bookingInput.waitFor({ state: 'visible', timeout: 10000 });
    await bookingInput.click();
    await bookingInput.fill(bookingNo);
    await bookingInput.blur();
    await page.waitForTimeout(200);
    log(`5. Booking number value="${await bookingInput.inputValue()}"`);
  }

  // Bước 5: Dry Run hoặc Commit
  const recordBtn = dialog.getByRole('button', { name: /^Record$/i }).first();
  const canRecord = await recordBtn.isEnabled();
  log(`6. Nut Record enabled=${canRecord}`);

  if (COMMIT) {
    if (!canRecord) {
      throw new Error('Nut Record dang bi khoa (disabled), khong the bam!');
    }
    await recordBtn.click();
    log('   -> DA BAM RECORD!');
    try {
      await dialog.waitFor({ state: 'hidden', timeout: 15000 });
      log('   -> Popup da dong, LightSpray da luu thanh cong!');
    } catch {
      await page.waitForTimeout(3000);
      log('   -> Da cho 3s sau khi bam Record.');
    }
  } else {
    log('   -> [DRY RUN] Dung truoc nut Record de anh kiem tra. Dong trinh duyet sau 2 phut.');
    await page.waitForTimeout(120000);
  }
} catch (err) {
  console.error('LOI:', err.message);
} finally {
  await browser.close();
}
