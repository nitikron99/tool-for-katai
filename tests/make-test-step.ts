import { Frame, Page, chromium } from "@playwright/test";
import { ChildProcess, spawn } from "child_process";
import fs from "fs";
import os from "os";
import path from "path";
import readline from "readline/promises";
const XlsxPopulate = require("xlsx-populate");

// =============================================================================
// ค่าตั้งต้น (Config)
// =============================================================================

const TEMPLATE_PATH = "src/Template.xlsx";
const OUTPUT_DIR = "src/test-steps";

const DEBUG_PORT = 9222;
const BROWSER_STARTUP_MS = 2000; // เวลารอให้ browser เปิดก่อนเชื่อมต่อ
const DEFAULT_WAIT_SECONDS = 15; // ค่าเริ่มต้นของเวลารอหน้า Jira โหลด
const FIND_TIMEOUT_MS = 30000; // เวลารอสูงสุดในการหา iframe / แถวข้อมูล

// test steps อยู่ใน iframe ของ Zephyr ที่ url มีคำนี้
const TEST_STEP_FRAME_URL_KEYWORD = "/test_steps/";
const ROW_SELECTOR =
  "#ISSUEVIEW_TESTSTEP div.zs-body-container.overflow-y.zs-scroll-grid > div";
const CELL_SELECTOR = "div.zs-grid-body-wrapper > div";

// Excel
const TEMPLATE_SHEET_COUNT = 13; // จำนวน sheet ที่มีอยู่แล้วใน template (ไม่ต้อง copy)
const TC_SHEET_INDEX = 1; // sheet สรุป test case
const STEP_SHEET_TEMPLATE_INDEX = 2; // sheet ต้นแบบสำหรับ copy
const FIRST_DATA_ROW = 5; // แถวแรกที่เริ่มเขียนข้อมูลใน sheet TC
const COLUMN_COUNT = 3; // ลำดับ, คอลัมน์ 2, คอลัมน์ 3

const DISCORD_WEBHOOK_URL =
  process.env.DISCORD_WEBHOOK_URL ||
  "https://discord.com/api/webhooks/1521846112540164236/sirxNi0LgjoEcpAkX8K0FsKnhwsHDjrDjHIDvQmhtHRBJji3BUnkRNBp4-AQmrZ9Ncc1";

const ALL_STYLE_NAMES = [
  "bold",
  "italic",
  "underline",
  "strikethrough",
  "subscript",
  "superscript",
  "fontSize",
  "fontFamily",
  "fontGenericFamily",
  "fontScheme",
  "fontColor",
  "fill",
  "border",
  "borderColor",
  "borderStyle",
  "diagonalBorderDirection",
  "diagonalBorderStyle",
  "diagonalBorderColor",
  "horizontalAlignment",
  "justifyLastLine",
  "indent",
  "verticalAlignment",
  "wrapText",
  "shrinkToFit",
  "textDirection",
  "textRotation",
  "angleTextCounterclockwise",
  "angleTextClockwise",
  "rotateTextUp",
  "rotateTextDown",
  "verticalText",
  "numberFormat",
];

type BrowserName = "chrome" | "edge";
type Row = (string | number)[];

// =============================================================================
// รับค่าจากผู้ใช้ (Terminal)
// =============================================================================

function parseArgs() {
  const args = process.argv.slice(2);
  return {
    url: args.find((a) => !a.startsWith("--")),
    onlyLogin: args.includes("--only-login"),
  };
}

async function askBrowserName(rl: readline.Interface): Promise<BrowserName> {
  while (true) {
    const answer = (
      await rl.question(
        "เลือก browser ที่จะใช้:\n  1) Chrome\n  2) Edge\nกรอกหมายเลข (ค่าเริ่มต้น 1): ",
      )
    )
      .trim()
      .toLowerCase();

    if (["", "1", "chrome"].includes(answer)) return "chrome";
    if (["2", "edge"].includes(answer)) return "edge";
    console.log("ตัวเลือกไม่ถูกต้อง กรุณากรอก 1 หรือ 2");
  }
}

async function askWaitMs(rl: readline.Interface): Promise<number> {
  while (true) {
    const answer = (
      await rl.question(
        `กรอกจำนวนวินาทีที่จะรอให้หน้าโหลด (ค่าเริ่มต้น ${DEFAULT_WAIT_SECONDS}): `,
      )
    ).trim();

    if (answer === "") return DEFAULT_WAIT_SECONDS * 1000;

    const seconds = Number(answer);
    if (Number.isFinite(seconds) && seconds >= 0) {
      return Math.round(seconds * 1000);
    }
    console.log("กรุณากรอกเป็นตัวเลข เช่น 30");
  }
}

// =============================================================================
// Browser (Chrome / Edge บน Windows, macOS, Linux)
// =============================================================================

function getBrowserCandidates(browserName: BrowserName): string[] {
  const localAppData = process.env.LOCALAPPDATA || "";
  const home = os.homedir();

  const paths: Record<BrowserName, Partial<Record<NodeJS.Platform, string[]>>> =
    {
      chrome: {
        win32: [
          "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
          "C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe",
          path.join(localAppData, "Google\\Chrome\\Application\\chrome.exe"),
        ],
        darwin: [
          "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
          path.join(
            home,
            "Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
          ),
        ],
        linux: ["/usr/bin/google-chrome", "/usr/bin/chromium-browser"],
      },
      edge: {
        win32: [
          "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
          "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
          path.join(localAppData, "Microsoft\\Edge\\Application\\msedge.exe"),
        ],
        darwin: [
          "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
          path.join(
            home,
            "Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
          ),
        ],
        linux: ["/usr/bin/microsoft-edge", "/usr/bin/microsoft-edge-stable"],
      },
    };

  return paths[browserName][process.platform] ?? [];
}

function getBrowserPath(browserName: BrowserName): string {
  if (process.env.BROWSER_PATH) return process.env.BROWSER_PATH;

  const found = getBrowserCandidates(browserName).find((p) =>
    fs.existsSync(p),
  );
  if (!found) {
    console.error(
      `ไม่พบ ${browserName} กรุณาตั้งค่า environment variable BROWSER_PATH`,
    );
    process.exit(1);
  }
  return found;
}

function getUserDataDir(browserName: BrowserName): string {
  return path.join(os.tmpdir(), `playwright-profile-${browserName}`);
}

async function launchBrowser(browserName: BrowserName) {
  const browserProcess = spawn(
    getBrowserPath(browserName),
    [
      `--remote-debugging-port=${DEBUG_PORT}`,
      `--user-data-dir=${getUserDataDir(browserName)}`,
    ],
    { detached: true, stdio: "ignore" },
  );

  const browser = await connectWithRetry();

  // ใช้ context/แท็บที่มีอยู่ ถ้าไม่มีให้สร้างใหม่
  const context = browser.contexts()[0] ?? (await browser.newContext());
  const page = context.pages()[0] ?? (await context.newPage());

  return { browserProcess, page };
}

/** ลองเชื่อมต่อ browser ซ้ำจนกว่าจะพร้อม (ไม่ต้องเดาเวลาเปิด browser) */
async function connectWithRetry() {
  const deadline = Date.now() + FIND_TIMEOUT_MS;
  let lastError: unknown;

  await sleep(BROWSER_STARTUP_MS);
  while (Date.now() < deadline) {
    try {
      return await chromium.connectOverCDP(`http://127.0.0.1:${DEBUG_PORT}`);
    } catch (error) {
      lastError = error;
      await sleep(1000);
    }
  }
  throw new Error(
    `เชื่อมต่อ browser ที่ port ${DEBUG_PORT} ไม่ได้: ${String(lastError)}`,
  );
}

// =============================================================================
// ดึงข้อมูลจาก Jira
// =============================================================================

async function findTestStepFrame(page: Page): Promise<Frame | undefined> {
  const deadline = Date.now() + FIND_TIMEOUT_MS;

  while (Date.now() < deadline) {
    const frame = page
      .frames()
      .find((f) => f.url().includes(TEST_STEP_FRAME_URL_KEYWORD));
    if (frame) return frame;
    await sleep(1000);
  }
  return undefined;
}

async function readTestSteps(frame: Frame): Promise<Row[]> {
  const rows = frame.locator(ROW_SELECTOR);
  await rows
    .first()
    .waitFor({ state: "attached", timeout: FIND_TIMEOUT_MS })
    .catch(() => {});

  // แถวสุดท้ายไม่ใช่ข้อมูล จึงไม่นับ
  const rowCount = (await rows.count()) - 1;
  console.log("จำนวนแถว:", Math.max(rowCount, 0));

  const data: Row[] = [];
  for (let i = 0; i < rowCount; i++) {
    const cells = rows.nth(i).locator(CELL_SELECTOR);
    const col2 = (await cells.nth(2).innerText()).trim();
    const col3 = (await cells.nth(3).innerText()).trim();
    data.push([i + 1, col2, col3]);
  }
  return data;
}

async function getDataFromJira(page: Page, waitMs: number): Promise<Row[]> {
  console.log(`รอให้หน้าโหลดข้อมูล ${waitMs / 1000} วินาที...`);
  await page.waitForTimeout(waitMs);

  const frame = await findTestStepFrame(page);
  if (!frame) {
    console.log(`ไม่พบ iframe ของ test steps (url ปัจจุบัน: ${page.url()})`);
    return [];
  }

  const data = await readTestSteps(frame);
  console.log("data", data);
  return data;
}

// =============================================================================
// Excel
// =============================================================================

function copyTemplateWithTimestamp(): string {
  const timestamp = new Date()
    .toLocaleString("th-TH", { dateStyle: "short", timeStyle: "medium" })
    .replace(/\//g, "-")
    .replace(/:/g, "");

  const fileName = `${timestamp}${path.extname(TEMPLATE_PATH)}`;
  const destPath = path.join(OUTPUT_DIR, fileName);

  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  fs.copyFileSync(TEMPLATE_PATH, destPath);
  console.log(`คัดลอก template ไปที่: ${destPath}`);

  return destPath;
}

/** สร้าง sheet ของ step ที่ stepNumber โดย copy จาก sheet ต้นแบบ */
function addStepSheet(workbook: any, stepNumber: number) {
  const source = workbook.sheet(STEP_SHEET_TEMPLATE_INDEX);
  const newSheet = workbook.cloneSheet(
    source,
    stepNumber.toString(),
    stepNumber + 1,
  );

  const tcRow = stepNumber + FIRST_DATA_ROW - 1;
  newSheet.cell(2, 1).formula(`=TC!A${tcRow}`);
  newSheet.cell(2, 2).formula(`=TC!B${tcRow}`);
  newSheet.cell(2, 3).formula(`=TC!C${tcRow}`);
}

/** copy ค่า, ความสูงแถว และ style จากแถวหนึ่งไปอีกแถว */
function copyRowWithStyle(sheet: any, fromRow: number, toRow: number) {
  const height = sheet.row(fromRow).height();
  if (height) sheet.row(toRow).height(height);

  for (let col = 1; col <= COLUMN_COUNT; col++) {
    const from = sheet.cell(fromRow, col);
    const to = sheet.cell(toRow, col);
    to.value(from.value());
    to.style(from.style(ALL_STYLE_NAMES));
  }
}

async function writeDataToExcel(filePath: string, data: Row[]) {
  const workbook = await XlsxPopulate.fromFileAsync(filePath);

  // เพิ่ม sheet ให้พอกับจำนวน step ที่เกินจาก template
  for (let i = TEMPLATE_SHEET_COUNT; i < data.length; i++) {
    addStepSheet(workbook, i + 1);
  }

  const sheet = workbook.sheet(TC_SHEET_INDEX);
  data.forEach((row, index) => {
    const excelRow = FIRST_DATA_ROW + index;

    // เตรียมแถวถัดไปให้มี style เดียวกันก่อน (ยกเว้นแถวสุดท้าย)
    if (index < data.length - 1) {
      copyRowWithStyle(sheet, excelRow, excelRow + 1);
    }

    row.forEach((value, col) => sheet.cell(excelRow, col + 1).value(value));
  });

  await workbook.toFileAsync(filePath);
}

// =============================================================================
// แจ้งเตือน Discord
// =============================================================================

async function notifyDiscord(message: string) {
  try {
    await fetch(DISCORD_WEBHOOK_URL, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ content: message }),
    });
    console.log("ส่งแจ้งเตือน Discord แล้ว");
  } catch (error) {
    console.error("ส่งแจ้งเตือน Discord ไม่สำเร็จ:", error);
  }
}

// =============================================================================
// Utils
// =============================================================================

function sleep(ms: number) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

// =============================================================================
// Main
// =============================================================================

async function main() {
  const { url, onlyLogin } = parseArgs();
  if (!url) {
    console.error("กรุณาใส่ Jira URL เช่น: pnpm make <jira-url>");
    process.exit(1);
  }

  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });
  const browserName = await askBrowserName(rl);
  const waitMs = onlyLogin ? 0 : await askWaitMs(rl);
  rl.close();

  const { browserProcess, page } = await launchBrowser(browserName);
  await page.goto(url);

  // โหมด login: เปิดหน้าไว้ให้ login เอง ไม่ปิด browser
  if (onlyLogin) {
    console.log("เปิด browser แล้ว กรุณา login ให้เรียบร้อย แล้วปิด browser เอง");
    return;
  }

  const data = await getDataFromJira(page, waitMs);

  if (data.length === 0) {
    console.log("ไม่พบข้อมูล test steps จึงไม่สร้างไฟล์ Excel");
    await notifyDiscord(
      "⚠️ No data found in Jira test steps. Please check the Jira URL or the test steps content.",
    );
    browserProcess.kill();
    process.exit(0);
  }

  const filePath = copyTemplateWithTimestamp();
  await writeDataToExcel(filePath, data);

  await notifyDiscord(
    `✅ Test steps have been successfully generated and saved as ${path.basename(filePath)}.`,
  );
  browserProcess.kill();
  process.exit(0);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
