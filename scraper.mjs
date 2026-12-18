#!/usr/bin/env node
// 生意需求流程表爬蟲 — 飛書多維表格 + 生意需求單 Sheet 合併輸出
// 用法: node scraper.mjs
// 環境變數:
//   FEISHU_APP_ID      — 飛書應用 App ID
//   FEISHU_APP_SECRET   — 飛書應用 App Secret
//   FEISHU_MARKET       — 篩選市場（預設：台湾）
//   MAIL_TO             — 收件人 email
//   MAIL_FROM           — 寄件人 email（Gmail）
//   MAIL_PASSWORD       — Gmail App Password

import { mkdirSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";
import ExcelJS from "exceljs";
const __dirname = dirname(fileURLToPath(import.meta.url));
const OUTPUT_DIR = join(__dirname, "output");
mkdirSync(OUTPUT_DIR, { recursive: true });

const FEISHU_BASE = "https://open.feishu.cn/open-apis";
const APP_TOKEN = "RDVTbIl4lafSTdscCJzcfQmcntg";
const TABLE_ID = "tblPNJBri0MZmU1I";
const VIEW_ID = "vewjL2pqFA";

const FILTER_MARKET = process.env.FEISHU_MARKET || "台湾";

// ─── 簡體轉繁體 ───
const S2T_MAP = buildS2TMap();
function s2t(text) {
  return text.split("").map((c) => S2T_MAP[c] || c).join("");
}

// ─── 飛書認證 ───
async function getTenantToken(appId, appSecret) {
  const resp = await fetch(`${FEISHU_BASE}/auth/v3/tenant_access_token/internal`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ app_id: appId, app_secret: appSecret }),
  });
  const json = await resp.json();
  if (json.code !== 0) throw new Error("取得 token 失敗: " + json.msg);
  console.log("飛書認證成功");
  return json.tenant_access_token;
}

// ─── Bitable: 取得所有記錄（分頁） ───
async function fetchAllRecords(token) {
  const headers = { Authorization: `Bearer ${token}` };
  const allRecords = [];
  let pageToken = "";

  while (true) {
    let url = `${FEISHU_BASE}/bitable/v1/apps/${APP_TOKEN}/tables/${TABLE_ID}/records?view_id=${VIEW_ID}&page_size=100`;
    if (pageToken) url += `&page_token=${pageToken}`;

    const resp = await fetch(url, { headers });
    const json = await resp.json();
    if (json.code !== 0) throw new Error("取得記錄失敗: " + json.msg);

    allRecords.push(...(json.data.items || []));
    console.log(`Bitable: 已取得 ${allRecords.length}/${json.data.total} 筆...`);

    if (!json.data.has_more) break;
    pageToken = json.data.page_token;
  }
  return allRecords;
}

// ─── Sheet: 偵測表單格式（v1 舊版 / v2026 新版 / v2026b 2026-11 起的版本） ───
async function detectSheetFormat(token, sheetToken) {
  const headers = { Authorization: `Bearer ${token}` };
  try {
    const resp = await fetch(
      `${FEISHU_BASE}/sheets/v2/spreadsheets/${sheetToken}/values/${encodeURIComponent("PHwpV0!A1:W23")}`,
      { headers }
    );
    const json = await resp.json();
    const rows = json.code === 0 ? json.data?.valueRange?.values || [] : [];
    // v2026b 的 A1 不再含「2026」，改以 W23 的「样需数量」標題辨識
    const w23 = cellStr(rows[22]?.[22]);
    const val = rows[0]?.[0];
    const a1 = val == null ? "" : typeof val === "object" ? JSON.stringify(val) : String(val);
    const format = w23.includes("样需数量") ? "v2026b" : a1.includes("2026") ? "v2026" : "v1";
    console.log(`    版面=${format}`);
    return format;
  } catch {}
  return "v1";
}

// ─── Sheet: 讀取生意需求單資料（自動偵測新舊格式） ───
async function readSheetData(token, sheetToken) {
  const headers = { Authorization: `Bearer ${token}` };
  const result = {
    生意需求单号: "", 终端客户: "", 申请人: "", 产业: "",
    产品型号: "", 样品数量: "", 是否收费: "", "收件人/电话/地址": "",
    // 新格式欄位（舊格式留空）
    申请日期: "", 产品系列: "", IP等级: "", 额定转速: "",
  };

  try {
    const format = await detectSheetFormat(token, sheetToken);

    // 系統表 sgbEzf — 新舊格式共用，欄位位置一致
    const sysResp = await fetch(
      `${FEISHU_BASE}/sheets/v2/spreadsheets/${sheetToken}/values/${encodeURIComponent("sgbEzf!A1:J10")}`,
      { headers }
    );
    const sysJson = await sysResp.json();
    if (sysJson.code === 0 && sysJson.data?.valueRange?.values) {
      const rows = sysJson.data.valueRange.values;
      // Row 4 (index 3): B=生意需求单号, F=产品型号, H=申请人
      if (rows[3]) {
        result.生意需求单号 = cellStr(rows[3][1]);
        result.产品型号 = cellStr(rows[3][5]);
        result.申请人 = cellStr(rows[3][7]);
      }
      // Row 5 (index 4): H=产品系列（新格式才有值）
      if (rows[4]) {
        result.产品系列 = cellStr(rows[4][7]);
      }
      // Row 6 (index 5): D=终端客户, F=产业
      if (rows[5]) {
        result.终端客户 = cellStr(rows[5][3]);
        result.产业 = cellStr(rows[5][5]);
      }
      // Row 7 (index 6): H=申请日期（新格式才有值）
      if (rows[6]) {
        result.申请日期 = cellStr(rows[6][7]);
      }
    }

    if (format === "v2026b") {
      // 2026-11 起的版本主表: PHwpV0 Row 22-34（列下移、值欄移到 G / AA）
      const mainResp = await fetch(
        `${FEISHU_BASE}/sheets/v2/spreadsheets/${sheetToken}/values/${encodeURIComponent("PHwpV0!A22:AA34")}`,
        { headers }
      );
      const mainJson = await mainResp.json();
      if (mainJson.code === 0 && mainJson.data?.valueRange?.values) {
        const rows = mainJson.data.valueRange.values;
        // Row 22 (index 0): Col AA(26) = IP等级
        if (rows[0]) result.IP等级 = cellStr(rows[0][26]);
        // Row 23 (index 1): Col AA(26) = 样品数量
        if (rows[1]) result.样品数量 = cellStr(rows[1][26]);
        // Row 26 (index 4): Col AA(26) = 是否收费, Col G(6) = 收件人
        if (rows[4]) {
          result.是否收费 = cellStr(rows[4][26]);
          result["收件人/电话/地址"] = cellStr(rows[4][6]);
        }
        // Row 34 (index 12): Col G(6) = 额定转速
        if (rows[12]) result.额定转速 = cellStr(rows[12][6]);
      }
    } else if (format === "v2026") {
      // 新格式主表: PHwpV0 Row 13-20
      const mainResp = await fetch(
        `${FEISHU_BASE}/sheets/v2/spreadsheets/${sheetToken}/values/${encodeURIComponent("PHwpV0!A13:Q20")}`,
        { headers }
      );
      const mainJson = await mainResp.json();
      if (mainJson.code === 0 && mainJson.data?.valueRange?.values) {
        const rows = mainJson.data.valueRange.values;
        // Row 13 (index 0): Col Q(16) = IP等级
        if (rows[0]) result.IP等级 = cellStr(rows[0][16]);
        // Row 14 (index 1): Col Q(16) = 样品数量
        if (rows[1]) result.样品数量 = cellStr(rows[1][16]);
        // Row 17 (index 4): Col Q(16) = 是否收费, Col E(4) = 收件人
        if (rows[4]) {
          result.是否收费 = cellStr(rows[4][16]);
          result["收件人/电话/地址"] = cellStr(rows[4][4]);
        }
        // Row 19 (index 6): Col E(4) = 额定转速
        if (rows[6]) result.额定转速 = cellStr(rows[6][4]);
      }
    } else {
      // 舊格式主表: PHwpV0 Row 11-16
      const mainResp = await fetch(
        `${FEISHU_BASE}/sheets/v2/spreadsheets/${sheetToken}/values/${encodeURIComponent("PHwpV0!A11:AH16")}`,
        { headers }
      );
      const mainJson = await mainResp.json();
      if (mainJson.code === 0 && mainJson.data?.valueRange?.values) {
        const rows = mainJson.data.valueRange.values;
        // Row 11 (index 0): Col Z(25) = 样品数量, Col AH(33) = 是否收费
        if (rows[0]) {
          result.样品数量 = cellStr(rows[0][25]);
          result.是否收费 = cellStr(rows[0][33]);
        }
        // Row 16 (index 5): Col I(8) = 收件人/电话/地址
        if (rows[5]) result["收件人/电话/地址"] = cellStr(rows[5][8]);
      }
    }
  } catch (err) {
    console.warn(`  讀取 sheet ${sheetToken} 失敗: ${err.message}`);
  }

  return result;
}

function cellStr(val) {
  if (val == null) return "";
  if (typeof val === "number") return String(val);
  // 多段格式文字（含連結、@提及）回傳為段落陣列，需串接各段文字
  if (Array.isArray(val)) return val.map((seg) => seg?.text ?? "").join("").trim();
  if (typeof val === "object") return String(val.text ?? "").trim();
  return String(val).trim();
}

function extractSheetToken(link) {
  if (!link) return null;
  // https://ecnvmkqi3iu7.feishu.cn/sheets/TOKEN
  const match = link.match(/\/sheets\/([A-Za-z0-9_-]+)/);
  return match ? match[1] : null;
}

function formatDate(val) {
  if (val == null) return "";
  if (typeof val === "number" && val > 1e12) {
    return new Date(val).toISOString().split("T")[0];
  }
  return String(val);
}

// ─── 延遲（避免 API 限速） ───
function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

// ─── Excel 輸出 ───
const COLUMNS = [
  { key: "項目啟動編碼", group: "upper" },
  { key: "立項時間", group: "upper" },
  { key: "市場", group: "upper" },
  { key: "生意需求單(連結)", group: "sheet" },
  { key: "生意需求單號", group: "sheet" },
  { key: "終端客戶", group: "sheet" },
  { key: "申請人", group: "sheet" },
  { key: "申請日期", group: "sheet" },
  { key: "產業", group: "sheet" },
  { key: "產品型號", group: "sheet" },
  { key: "產品系列", group: "sheet" },
  { key: "IP等級", group: "sheet" },
  { key: "額定轉速", group: "sheet" },
  { key: "樣品數量", group: "sheet" },
  { key: "是否收費", group: "sheet" },
  { key: "收件人/電話/地址", group: "sheet" },
];

// 計算文字顯示寬度（CJK 字元算 2 單位）
function textWidth(text) {
  if (!text) return 0;
  const str = String(text);
  let w = 0;
  for (const ch of str) {
    w += ch.charCodeAt(0) > 0x2e80 ? 2.2 : 1;
  }
  return w;
}

async function writeExcel(filepath, rows) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("生意需求流程表");

  // Row 1: 群組標題（動態計算上層/表單內的範圍）
  const upperEnd = COLUMNS.filter((c) => c.group === "upper").length; // 上層佔幾欄
  const lastColLetter = String.fromCharCode(64 + COLUMNS.length); // 總欄數對應字母
  sheet.mergeCells(`A1:${String.fromCharCode(64 + upperEnd)}1`);
  sheet.getCell("A1").value = "上層";
  sheet.getCell("A1").font = { bold: true };
  sheet.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2EFDA" } };
  sheet.mergeCells(`${String.fromCharCode(65 + upperEnd)}1:${lastColLetter}1`);
  const sheetCell = sheet.getCell(`${String.fromCharCode(65 + upperEnd)}1`);
  sheetCell.value = "表單內";
  sheetCell.font = { bold: true };
  sheetCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };

  // Row 2: 欄位標題
  sheet.columns = COLUMNS.map((c) => ({ header: "", key: c.key, width: 10 }));
  const headerRow = sheet.getRow(2);
  COLUMNS.forEach((col, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = col.key;
    cell.font = { bold: true };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2F2F2" } };
  });

  // Row 3+: 資料
  for (const row of rows) {
    const dataRow = sheet.addRow(COLUMNS.map((c) => row[c.key] || ""));
    // D 欄（生意需求單連結）設為超連結
    const linkCell = dataRow.getCell(4);
    if (row["_link"]) {
      linkCell.value = { text: "生意需求單", hyperlink: row["_link"] };
      linkCell.font = { color: { argb: "FF0563C1" }, underline: true };
    }
  }

  // 自動篩選（Row 2）
  sheet.autoFilter = {
    from: { row: 2, column: 1 },
    to: { row: 2, column: COLUMNS.length },
  };

  // 自適應欄寬
  sheet.columns.forEach((col, colIndex) => {
    let maxW = textWidth(COLUMNS[colIndex].key); // 標題寬度
    sheet.eachRow((row, rowNum) => {
      if (rowNum <= 1) return; // 跳過群組標題列
      const cell = row.getCell(colIndex + 1);
      const val = cell.value;
      let text = "";
      if (val && typeof val === "object" && val.text) text = val.text;
      else if (val != null) text = String(val);
      maxW = Math.max(maxW, textWidth(text));
    });
    col.width = Math.min(Math.max(maxW + 2, 6), 40);
  });

  await workbook.xlsx.writeFile(filepath);
}

// ─── Email ───
async function sendMail(to, subject, bodyText, xlsxPath, xlsxFilename) {
  const from = process.env.MAIL_FROM;
  const pass = process.env.MAIL_PASSWORD;
  if (!from || !pass || !to) {
    console.log("未設定 MAIL_FROM/MAIL_PASSWORD/MAIL_TO，跳過寄信");
    return;
  }
  let nodemailer;
  try {
    nodemailer = await import("nodemailer");
  } catch {
    console.log("未安裝 nodemailer，跳過寄信");
    return;
  }
  const transporter = nodemailer.createTransport({
    service: "gmail",
    auth: { user: from, pass },
  });
  await transporter.sendMail({
    from,
    to,
    subject,
    text: bodyText,
    attachments: [{ filename: xlsxFilename, path: xlsxPath }],
  });
  console.log(`已寄信至 ${to}`);
}

// ─── 主流程 ───
async function main() {
  const appId = process.env.FEISHU_APP_ID;
  const appSecret = process.env.FEISHU_APP_SECRET;
  if (!appId || !appSecret) {
    console.error("請設定 FEISHU_APP_ID + FEISHU_APP_SECRET");
    process.exit(1);
  }

  console.log("正在取得飛書認證...");
  const token = await getTenantToken(appId, appSecret);

  // 1. 取得 Bitable 記錄
  console.log("正在取得 Bitable 資料...");
  const allItems = await fetchAllRecords(token);

  // 2. 篩選市場
  const filtered = allItems.filter((item) => {
    const market = item.fields["市场"];
    return market === FILTER_MARKET;
  });
  filtered.sort((a, b) => {
    const da = a.fields["立项时间"] || 0;
    const db = b.fields["立项时间"] || 0;
    return db - da;
  });
  console.log(`篩選市場=${FILTER_MARKET}，共 ${filtered.length} 筆`);

  // 3. 逐筆讀取生意需求單 Sheet
  console.log("正在讀取各筆生意需求單...");
  const rows = [];
  for (let i = 0; i < filtered.length; i++) {
    const item = filtered[i];
    const fields = item.fields;
    const sheetLink = fields["生意需求单"]?.link || "";
    const sheetToken = extractSheetToken(sheetLink);

    let sheetData = {
      生意需求单号: "", 终端客户: "", 申请人: "", 产业: "",
      产品型号: "", 样品数量: "", 是否收费: "", "收件人/电话/地址": "",
      申请日期: "", 产品系列: "", IP等级: "", 额定转速: "",
    };

    if (sheetToken) {
      console.log(`  [${i + 1}/${filtered.length}] ${fields["项目启动编码"]} — 讀取 Sheet...`);
      sheetData = await readSheetData(token, sheetToken);
      // 每 5 筆暫停 500ms 避免限速
      if ((i + 1) % 5 === 0) await sleep(500);
    } else {
      console.log(`  [${i + 1}/${filtered.length}] ${fields["项目启动编码"]} — 無生意需求單連結`);
    }

    rows.push({
      "項目啟動編碼": s2t(fields["项目启动编码"] || ""),
      "立項時間": formatDate(fields["立项时间"]),
      "市場": s2t(fields["市场"] || ""),
      "生意需求單(連結)": sheetLink ? "生意需求單" : "",
      "_link": sheetLink,
      "生意需求單號": s2t(sheetData.生意需求单号),
      "終端客戶": s2t(sheetData.终端客户),
      "申請人": s2t(sheetData.申请人),
      "申請日期": sheetData.申请日期,
      "產業": s2t(sheetData.产业),
      "產品型號": s2t(sheetData.产品型号),
      "產品系列": s2t(sheetData.产品系列),
      "IP等級": s2t(sheetData.IP等级),
      "額定轉速": sheetData.额定转速,
      "樣品數量": sheetData.样品数量,
      "是否收費": sheetData.是否收费,
      "收件人/電話/地址": s2t(sheetData["收件人/电话/地址"]),
    });
  }

  // 4. 輸出 Excel
  const today = new Date().toISOString().split("T")[0];
  const safeMarket = s2t(FILTER_MARKET).replace(/[/\\?%*:|"<>]/g, "_");
  const filename = `生意需求流程表_${safeMarket}_${today}.xlsx`;
  const filepath = join(OUTPUT_DIR, filename);
  await writeExcel(filepath, rows);
  console.log(`已輸出: ${filepath}`);

  const latestPath = join(OUTPUT_DIR, `生意需求流程表_${safeMarket}.xlsx`);
  await writeExcel(latestPath, rows);

  // 5. 寄信
  const mailTo = process.env.MAIL_TO;
  if (mailTo) {
    await sendMail(
      mailTo,
      `生意需求流程表 — ${safeMarket}（${today}）`,
      `附件為市場「${safeMarket}」的生意需求流程表資料，共 ${rows.length} 筆。\n\n自動產生於 ${today}`,
      filepath,
      filename
    );
  }
}

main().catch((err) => {
  console.error("爬蟲失敗:", err.message);
  process.exit(1);
});

// ─── 簡體→繁體對照表 ───
function buildS2TMap() {
  const pairs = `与與 专專 业業 东東 个個 中中 为為 么麼 义義 之之 乐樂 书書 买買 于於 云雲 亚亞 动動
产產 亲親 人人 仅僅 从從 他他 付付 代代 件件 价價 份份 企企 优優 会會 传傳 伤傷 但但
体體 余餘 作作 你你 佣傭 供供 侠俠 保保 信信 修修 倒倒 借借 值值 假假 偿償 傲傲
储儲 催催 傻傻 像像 僧僧 儿兒 允允 元元 充充 先先 光光 克克 免免 入入 全全 公公
关關 兴興 养養 内內 冈岡 冲沖 决決 况況 冻凍 净淨 准準 凉涼 减減 几幾 凤鳳 凭憑
出出 击擊 划劃 列列 创創 初初 删刪 别別 利利 到到 制製 刷刷 前前 剂劑 剑劍 剧劇
剩剩 势勢 勋勳 勤勤 包包 化化 北北 区區 医醫 华華 协協 单單 卖賣 南南 博博 占佔
卫衛 印印 危危 即即 厂廠 厅廳 历歷 压壓 厌厭 原原 去去 参參 又又 及及 发發 变變
口口 只只 可可 号號 合合 同同 名名 后後 向向 吗嗎 启啟 员員 呢呢 味味 响響
品品 哪哪 商商 善善 喜喜 嗎嗎 器器 噪噪 回回 因因 团團 围圍 园園 国國 图圖 圆圓
在在 地地 场場 坏壞 块塊 坚堅 坛壇 型型 城城 域域 基基 堂堂 堆堆 報報 塑塑 塔塔
墙牆 壁壁 壳殼 处處 备備 复複 外外 多多 够夠 大大 头頭 夺奪 奇奇 奋奮 奖獎 套套
奥奧 女女 她她 好好 如如 妈媽 始始 委委 姐姐 威威 娱娛 婴嬰 子子 孙孫 学學 宁寧
它它 安安 完完 宝寶 实實 审審 客客 宣宣 室室 宫宮 家家 容容 对對 寻尋 导導 将將
尔爾 尘塵 尝嘗 尤尤 就就 尺尺 层層 属屬 岁歲 岛島 岭嶺 工工 左左 巨巨 已已 币幣
师師 帅帥 带帶 帮幫 常常 干幹 并並 广廣 庄莊 应應 库庫 废廢 度度 座座 建建 开開
异異 弃棄 式式 引引 张張 强強 归歸 当當 录錄 形形 影影 径徑 征徵 得得 从從 御御
复復 微微 德德 心心 必必 忆憶 志誌 忧憂 快快 念念 态態 怀懷 总總 恋戀 恒恆 恶惡
悬懸 情情 惊驚 想想 惯慣 愿願 慎慎 慢慢 慧慧 慰慰 憾憾 懂懂 戏戲 成成 战戰 户戶
才才 扑撲 打打 执執 扩擴 扫掃 扬揚 批批 找找 技技 抢搶 护護 报報 担擔 拟擬 拥擁
择擇 括括 拨撥 拿拿 挑挑 挡擋 挥揮 挺挺 捐捐 损損 换換 据據 掌掌 排排 接接 控控
推推 描描 提提 搜搜 摄攝 摘摘 撑撐 撤撤 播播 操操 擅擅 支支 收收 改改 放放 故故
效效 救救 教教 敢敢 数數 整整 敌敵 文文 斗鬥 斤斤 新新 方方 施施 旅旅 旗旗 无無
既既 日日 旧舊 时時 明明 星星 映映 春春 显顯 晋晉 普普 晰晰 暂暫 暗暗 暴暴 曾曾
最最 月月 有有 服服 术術 机機 权權 条條 来來 构構 果果 枪槍 柜櫃 标標 样樣 核核
格格 档檔 梦夢 检檢 棋棋 楼樓 模模 欢歡 欧歐 歌歌 正正 此此 步步 武武 死死 殊殊
段段 每每 毒毒 比比 毕畢 毛毛 民民 气氣 氢氫 水水 永永 求求 汇匯 汉漢 污污 汤湯
没沒 沟溝 油油 法法 泛泛 注注 泰泰 洁潔 洞洞 测測 济濟 浅淺 浇澆 浊濁 浏瀏 消消
涂塗 涛濤 涨漲 液液 涵涵 深深 混混 添添 清清 渐漸 渡渡 温溫 港港 游遊 湾灣 源源
溃潰 满滿 滤濾 滥濫 滨濱 漂漂 演演 潜潛 潮潮 激激 灌灌 火火 灭滅 灯燈 灵靈 灾災
炉爐 炎炎 点點 炼煉 烂爛 烟煙 烦煩 烧燒 热熱 焦焦 然然 煤煤 照照 熟熟 燃燃 爆爆
片片 版版 牌牌 牙牙 物物 特特 犯犯 状狀 独獨 猛猛 猜猜 猫貓 献獻 玩玩 环環 现現
理理 瑞瑞 璃璃 瓦瓦 生生 用用 由由 电電 画畫 畅暢 界界 留留 略略 疗療 疯瘋 病病
痕痕 登登 百百 的的 皮皮 盈盈 监監 盖蓋 盘盤 目目 直直 相相 盾盾 省省 看看 真真
眠眠 着著 矛矛 知知 短短 石石 矿礦 码碼 础礎 破破 确確 碰碰 磁磁 礼禮 社社 祝祝
神神 票票 禁禁 离離 私私 秀秀 种種 积積 称稱 移移 稳穩 穷窮 穿穿 窗窗 窝窩 立立
站站 竞競 端端 笔筆 第第 等等 筑築 签簽 简簡 策策 算算 管管 篇篇 类類 粉粉 精精
糊糊 糟糟 素素 系系 紧緊 级級 纪紀 纯純 纲綱 纳納 纷紛 纸紙 线線 织織 终終 绍紹
经經 结結 绕繞 绘繪 给給 络絡 统統 继繼 绩績 续續 维維 绿綠 缓緩 编編 缘緣 缩縮
网網 罗羅 罚罰 美美 翻翻 老老 考考 者者 而而 联聯 聪聰 职職 脉脈 脑腦 脱脫 脸臉
腾騰 自自 至至 舒舒 航航 艰艱 色色 节節 花花 苏蘇 苦苦 茶茶 药藥 荐薦 荡蕩 荣榮
获獲 虑慮 虚虛 虫蟲 蛋蛋 融融 行行 术術 补補 被被 裁裁 装裝 裹裹 西西 要要 覆覆
观觀 规規 视視 览覽 觉覺 角角 解解 触觸 言言 计計 订訂 认認 议議 记記 讲講 许許
论論 设設 访訪 证證 评評 识識 词詞 试試 话話 该該 详詳 语語 误誤 说說 请請 诸諸
谁誰 调調 谈談 谢謝 谱譜 豆豆 象象 贝貝 负負 贡貢 财財 责責 质質 贴貼 费費 资資
赋賦 赏賞 赛賽 赢贏 赵趙 赶趕 起起 超超 越越 趋趨 路路 跃躍 跟跟 跨跨 践踐 身身
车車 轨軌 转轉 软軟 轮輪 轴軸 辅輔 辑輯 输輸 辨辨 辩辯 达達 迁遷 过過 运運 近近
还還 这這 进進 远遠 连連 迟遲 适適 选選 逻邏 通通 造造 逼逼 遇遇 道道 遗遺 遥遙
避避 邮郵 那那 邻鄰 部部 都都 配配 酒酒 里裡 重重 量量 鉴鑒 针針 钟鐘 钢鋼 钱錢
铁鐵 铃鈴 铜銅 铝鋁 银銀 销銷 锁鎖 锋鋒 错錯 键鍵 锦錦 镇鎮 镜鏡 长長 门門
闪閃 闭閉 问問 闲閒 间間 闹鬧 闻聞 阅閱 阳陽 阵陣 阶階 阻阻 阿阿 陆陸 陈陳
降降 限限 除除 险險 随隨 隐隱 隔隔 难難 雄雄 集集 雇僱 雕雕 雪雪 零零 雷雷 需需
震震 霸霸 青青 静靜 非非 面面 鞋鞋 韩韓 音音 页頁 顶頂 顺順 须須 预預 领領 频頻
题題 颜顏 风風 飞飛 饭飯 饮飲 馈饋 馆館 验驗 骗騙 骤驟 高高 鬼鬼 魔魔 鱼魚
鲜鮮 鲸鯨 鸡雞 鸣鳴 麻麻 黑黑 默默 鼓鼓 鼠鼠 齐齊 齿齒 龄齡 龙龍
丝絲 丢丟 两兩 严嚴 丰豐 习習 仪儀 众眾 伞傘 侧側 兰蘭 冯馮 凑湊 则則 刚剛 剥剝
劲勁 厕廁 双雙 叙敘 叶葉 吨噸 呜嗚 咏詠 哑啞 唤喚 啸嘯 嘱囑 嚣囂 坜壢 坝壩 坠墜
垦墾 垫墊 堕墮 壮壯 声聲 妆妝 姗姍 娄樓 嫔嬪 宪憲 宾賓 寿壽 岂豈 岗崗 巅巔 帐帳
帜幟 幂冪 庆慶 庙廟 弯彎 彻徹 惨慘 惩懲 惫憊 愤憤 慑懾 扎紮 抚撫 抛拋 挣掙 挤擠
捡撿 掷擲 揽攬 摆擺 断斷 昼晝 晕暈 朴樸 杀殺 杂雜 杆桿 杠槓 极極 枣棗 栋棟 栖棲
桥橋 桩樁 椭橢 榨搾 橱櫥 歼殲 毁毀 汹洶 沧滄 泸瀘 泽澤 洒灑 涌湧 涝澇 淀澱 渊淵
渗滲 滞滯 潇瀟 澜瀾 灿燦 炖燉 烁爍 烛燭 焕煥 猎獵 猪豬 玺璽 珑瓏 瘫癱 皱皺 盗盜
瞒瞞 砖磚 碍礙 祷禱 禄祿 禅禪 窃竊 窥窺 竖豎 笋筍 筛篩 箩籮 篮籃 粮糧 纠糾 纤纖
纬緯 绑綁 缝縫 缠纏 缴繳 罢罷 翘翹 耻恥 胀脹 胆膽 腊臘 腻膩 苍蒼 茧繭 荤葷 莱萊
萝蘿 蒋蔣 蓝藍 蚀蝕 蛮蠻 蛰蟄 蜗蝸 蝇蠅 蝎蠍 衅釁 袜襪 裤褲 诊診 诞誕 诲誨 诺諾
读讀 谋謀 谜謎 谦謙 谨謹 赌賭 赠贈 踊踴 辆輛 辐輻 辟闢 递遞 郑鄭 酱醬 酿釀 采採
释釋 锅鍋 锈鏽 锐銳 锚錨 镀鍍 镶鑲 闰閏 闷悶 阀閥 阁閣 阴陰 陕陝 隶隸 雾霧 顿頓
颈頸 颗顆 颠顛 颤顫 饼餅 驭馭 驰馳 驱驅 驳駁 驻駐 骄驕 骆駱 骚騷 髅髏 鳞鱗 鸭鴨
鸽鴿 鹅鵝 鹤鶴 鹰鷹 麦麥`;

  const map = {};
  for (const pair of pairs.split(/\s+/)) {
    if (pair.length >= 2) {
      const s = pair[0];
      const t = pair[1];
      if (s !== t) map[s] = t;
    }
  }
  return map;
}
