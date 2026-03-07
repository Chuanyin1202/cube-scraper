#!/usr/bin/env node
// 生意需求單爬蟲 — 自動登入 + API 抓取 + 寄信
// 用法: node scraper.mjs
// 環境變數:
//   CUBE_USERNAME  — 登入帳號
//   CUBE_PASSWORD  — 登入密碼
//   CUBE_FILTER    — 篩選申請人（預設：邱雅雯）
//   MAIL_TO        — 收件人 email
//   MAIL_FROM      — 寄件人 email（Gmail）
//   MAIL_PASSWORD   — Gmail App Password
//   CUBE_COOKIE    — （可選）直接提供 cookie 跳過登入

import { writeFileSync, mkdirSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";
const __dirname = dirname(fileURLToPath(import.meta.url));
const BASE_URL = "http://222.92.54.53:8888";
const OUTPUT_DIR = join(__dirname, "output");
mkdirSync(OUTPUT_DIR, { recursive: true });

const FILTER_NAME = process.env.CUBE_FILTER || "邱雅雯";

// ─── 簡體轉繁體對照表 ───
const S2T_MAP = buildS2TMap();

function s2t(text) {
  return text.split("").map((c) => S2T_MAP[c] || c).join("");
}

// ─── 登入取得 cookie ───
async function login(username, password) {
  const loginResp = await fetch(`${BASE_URL}/api/hrm/login/checkLogin`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      loginid: username,
      userpassword: password,
      islanguid: "7",
      logintype: "1",
    }).toString(),
    redirect: "manual",
  });

  const loginJson = await loginResp.json();
  if (loginJson.loginstatus !== "true") {
    throw new Error("登入失敗: " + (loginJson.msg || JSON.stringify(loginJson)));
  }

  // 從 response headers 取得 set-cookie
  const setCookies = loginResp.headers.getSetCookie?.() || [];
  const cookieStr = setCookies.map((c) => c.split(";")[0]).join("; ");

  if (!cookieStr) {
    throw new Error("登入成功但未取得 cookie");
  }

  console.log("登入成功，userid:", loginJson.userid);
  return cookieStr;
}

// ─── API 呼叫 ───
function makeHeaders(cookie) {
  return {
    "Content-Type": "application/x-www-form-urlencoded; charset=utf-8",
    "X-Requested-With": "XMLHttpRequest",
    "Cookie": cookie,
    "Referer": `${BASE_URL}/spa/cube/index.html`,
    "Origin": BASE_URL,
  };
}

async function getDataKey(headers) {
  const body = new URLSearchParams({
    "25160": "0,,",
    "25166": "-5,",
    "25171": "-5,",
    "25172": "-5,",
    customid: "428",
    guid: "search",
    canIsQuickSearch: "1",
    isNewTableSearch: "1",
    displayType: "",
    isTempSearch: "",
    windowWidth: "1920",
    isTreeType: "",
  });
  const resp = await fetch(`${BASE_URL}/api/cube/search/getList`, {
    method: "POST",
    headers,
    body: body.toString(),
  });
  const json = await resp.json();
  if (json.status !== "1" || !json.datas) {
    throw new Error("getList 失敗: " + JSON.stringify(json));
  }
  return json.datas;
}

async function getCount(headers, dataKey) {
  const resp = await fetch(`${BASE_URL}/api/ec/dev/table/counts`, {
    method: "POST",
    headers,
    body: `dataKey=${dataKey}&`,
  });
  const json = await resp.json();
  return json.count || 0;
}

async function getPageData(headers, dataKey, page) {
  const resp = await fetch(`${BASE_URL}/api/ec/dev/table/datas`, {
    method: "POST",
    headers,
    body: `dataKey=${dataKey}&current=${page}&sortParams=%5B%5D&`,
  });
  return resp.json();
}

// ─── 資料處理 ───
function extractDisplayValue(record, field) {
  const spanKey = field + "span";
  if (record[spanKey]) {
    return record[spanKey].replace(/<[^>]+>/g, "").trim();
  }
  return record[field] || "";
}

const FIELDS = [
  { key: "请求ID", label: "流程" },
  { key: "项目启动编码", label: "項目啟動編碼" },
  { key: "产品名称", label: "產品名稱" },
  { key: "产品型号", label: "產品型號" },
  { key: "申请人", label: "申請人" },
  { key: "终端客户", label: "終端客戶" },
  { key: "客户类型", label: "客戶類型" },
  { key: "产业", label: "產業" },
  { key: "市场", label: "市場" },
  { key: "开发类型", label: "開發類型" },
  { key: "机构工程师", label: "機構工程師" },
  { key: "电子工程师", label: "電子工程師" },
  { key: "开始日", label: "開始日" },
  { key: "节点名称", label: "節點名稱" },
  { key: "归档状态", label: "歸檔狀態" },
];

function csvEscape(val) {
  val = String(val);
  if (val.includes(",") || val.includes('"') || val.includes("\n")) {
    return '"' + val.replace(/"/g, '""') + '"';
  }
  return val;
}

// ─── Email 發送 ───
async function sendMail(to, subject, bodyText, csvPath, csvFilename) {
  const from = process.env.MAIL_FROM;
  const pass = process.env.MAIL_PASSWORD;
  if (!from || !pass || !to) {
    console.log("未設定 MAIL_FROM/MAIL_PASSWORD/MAIL_TO，跳過寄信");
    return;
  }

  // 用 nodemailer 發信（需安裝）
  let nodemailer;
  try {
    nodemailer = await import("nodemailer");
  } catch {
    console.log("未安裝 nodemailer，跳過寄信。請執行: npm install nodemailer");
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
    attachments: [{ filename: csvFilename, path: csvPath }],
  });
  console.log(`已寄信至 ${to}`);
}

// ─── 主流程 ───
async function main() {
  // 登入或使用既有 cookie
  let cookie = process.env.CUBE_COOKIE;
  if (!cookie) {
    const username = process.env.CUBE_USERNAME;
    const password = process.env.CUBE_PASSWORD;
    if (!username || !password) {
      console.error("請設定 CUBE_USERNAME + CUBE_PASSWORD，或 CUBE_COOKIE");
      process.exit(1);
    }
    console.log(`正在登入 ${username}...`);
    cookie = await login(username, password);
  }

  const headers = makeHeaders(cookie);

  console.log("正在取得資料...");
  const dataKey = await getDataKey(headers);
  const count = await getCount(headers, dataKey);
  console.log(`共 ${count} 筆資料（全部），篩選 ${FILTER_NAME}...`);

  if (count === 0) {
    console.log("沒有資料，結束");
    return;
  }

  const pageSize = 30;
  const totalPages = Math.ceil(count / pageSize);
  const allRecords = [];

  for (let page = 1; page <= totalPages; page++) {
    console.log(`取得第 ${page}/${totalPages} 頁...`);
    const pageData = await getPageData(headers, dataKey, page);
    if (!pageData.datas || pageData.datas.length === 0) break;

    for (const record of pageData.datas) {
      const applicant = extractDisplayValue(record, "申请人");
      if (applicant !== FILTER_NAME) continue;

      const row = {};
      for (const field of FIELDS) {
        // 取值後轉繁體
        row[field.label] = s2t(extractDisplayValue(record, field.key));
      }
      allRecords.push(row);
    }
  }

  // 依開始日排序（新→舊）
  allRecords.sort((a, b) => {
    const da = a["開始日"] || "";
    const db = b["開始日"] || "";
    return db.localeCompare(da);
  });

  console.log(`篩選後共 ${allRecords.length} 筆，已依開始日排序`);

  // 生成 CSV
  const bom = "\ufeff";
  const headerLine = FIELDS.map((f) => csvEscape(f.label)).join(",");
  const dataLines = allRecords.map((r) =>
    FIELDS.map((f) => csvEscape(r[f.label])).join(",")
  );
  const csv = bom + [headerLine, ...dataLines].join("\n") + "\n";

  const today = new Date().toISOString().split("T")[0];
  const safeName = FILTER_NAME.replace(/[/\\?%*:|"<>]/g, "_");
  const filename = `${safeName}_生意需求單_${today}.csv`;
  const filepath = join(OUTPUT_DIR, filename);
  writeFileSync(filepath, csv, "utf-8");
  console.log(`已輸出: ${filepath}`);

  const latestPath = join(OUTPUT_DIR, `${safeName}_生意需求單.csv`);
  writeFileSync(latestPath, csv, "utf-8");

  // 寄信
  const mailTo = process.env.MAIL_TO;
  if (mailTo) {
    await sendMail(
      mailTo,
      `生意需求單報表 — ${FILTER_NAME}（${today}）`,
      `附件為 ${FILTER_NAME} 的生意需求單資料，共 ${allRecords.length} 筆。\n\n自動產生於 ${today}`,
      filepath,
      filename
    );
  }
}

main().catch((err) => {
  console.error("爬蟲失敗:", err.message);
  process.exit(1);
});

// ─── 簡體→繁體對照表（常用字） ───
function buildS2TMap() {
  // 只列出系統中會出現的簡體字對照
  const pairs = `与與 专專 业業 东東 个個 中中 为為 么麼 义義 之之 乐樂 书書 买買 于於 云雲 亚亞 动動
产產 亲親 人人 仅僅 从從 他他 付付 代代 件件 价價 份份 企企 优優 会會 传傳 伤傷 但但
体體 余餘 作作 你你 佣傭 供供 侠俠 保保 信信 修修 倒倒 借借 值值 假假 偿償 傲傲
储儲 催催 傻傻 像像 僧僧 儿兒 允允 元元 充充 先先 光光 克克 免免 入入 全全 公公
关關 兴興 养養 内內 冈岡 冲沖 决決 况況 冻凍 净淨 准準 凉涼 减減 几幾 凤鳳 凭憑
出出 击擊 划劃 列列 创創 初初 删刪 别別 利利 到到 制製 刷刷 前前 剂劑 剑劍 剧劇
剩剩 势勢 勋勳 勤勤 包包 化化 北北 区區 医醫 华華 协協 单單 卖賣 南南 博博 占佔
卫衛 印印 危危 即即 厂廠 厅廳 历歷 压壓 厌厭 原原 去去 参參 又又 及及 发發 变變
口口 只只 可可 台臺 号號 合合 同同 名名 后後 向向 吗嗎 启啟 员員 呢呢 味味 响響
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
鲜鮮 鲸鯨 鸡雞 鸣鳴 麻麻 黑黑 默默 鼓鼓 鼠鼠 齐齊 齿齒 龄齡 龙龍`;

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
