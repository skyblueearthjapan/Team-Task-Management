// メール本文の正解（golden）を作る。GAS の src/MailQueueService.gs の buildMailBody をそのまま node で動かし、
// 出力を vps-app/api/tests/fixtures/mailbody_golden.json に書く。Python の app/mailbody.py と一字一句比べる。
//
// 使い方（リポジトリの直下で）: node vps-app/tools/golden/gen_mailbody_golden.js
// 各ケースは GAS への入力（gas）と、同じ内容の新しいアプリの入力（py）を持つ。違いは実装仕様 7 章の 2 つだけ:
//   本日の予定工数は py の hoursLabel か hours から作る／前日の (N時間) は py の hours があるときだけ。
"use strict";
const fs = require("fs");
const path = require("path");
const vm = require("vm");

const repo = path.resolve(__dirname, "..", "..", "..");
const src = fs.readFileSync(path.join(repo, "src", "MailQueueService.gs"), "utf8");

function extract(name) {
  const start = src.indexOf("function " + name + "(");
  if (start < 0) throw new Error("not found: " + name);
  let depth = 0;
  for (let i = src.indexOf("{", start); i < src.length; i++) {
    if (src[i] === "{") depth++;
    else if (src[i] === "}" && --depth === 0) return src.slice(start, i + 1);
  }
  throw new Error("unterminated: " + name);
}

const ctx = {};
vm.createContext(ctx);
vm.runInContext(["buildMailBody", "formatPrevHoursLabel_", "formatJaDateLabel_"].map(extract).join("\n"), ctx);

const cases = [
  {
    name: "full",
    gas: {
      staffName: "今泉", todayDate: "2026-12-07", prevDate: "2026-12-04",
      todayItems: [
        { detail: "承認図作成", duration: "2時間", kobanCode: "LW26041", customer: "A社", productName: "搬送装置" },
        { detail: "  社内打ち合わせ ", duration: "半日（午前）", kobanCode: "", customer: "", productName: "" },
        { detail: "資料整理", duration: "", kobanCode: "", customer: "", productName: "" },
        { detail: "   ", duration: "1時間", kobanCode: "X", customer: "", productName: "" },
        { detail: "設計検討", duration: "1.5時間", kobanCode: "LW26050", customer: "B社", productName: "" },
      ],
      prevItems: [
        { detail: "バラシ図作成", duration: 3, kobanCode: "LW26041", customer: "A社", productName: "搬送装置", continued: true },
        { detail: "出図準備", duration: 0.5, kobanCode: "", customer: "", productName: "", continued: false },
        { detail: "現場対応", duration: "", kobanCode: "SE-26", customer: "", productName: "", continued: false },
        { detail: "第三者チェック", duration: 8, kobanCode: "", customer: "", productName: "", continued: true },
      ],
      signatureCompany: "株式会社ラインワークス", signatureName: "今泉 太郎", signatureEmail: "imaizumi@lineworks.co.jp",
    },
    py: {
      staffName: "今泉", todayDate: "2026-12-07", prevDate: "2026-12-04",
      todayItems: [
        { detail: "承認図作成", hours: "2", hoursLabel: "2時間", kouban: "LW26041", customer: "A社", product: "搬送装置" },
        { detail: "  社内打ち合わせ ", hours: "4", hoursLabel: "半日（午前）", kouban: "", customer: "", product: "" },
        { detail: "資料整理", hours: null, hoursLabel: null, kouban: "", customer: "", product: "" },
        { detail: "   ", hours: "1", hoursLabel: "1時間", kouban: "X", customer: "", product: "" },
        { detail: "設計検討", hours: "1.5", hoursLabel: null, kouban: "LW26050", customer: "B社", product: "" },
      ],
      prevItems: [
        { detail: "バラシ図作成", hours: "3", kouban: "LW26041", customer: "A社", product: "搬送装置", continued: true },
        { detail: "出図準備", hours: "0.5", kouban: "", customer: "", product: "", continued: false },
        { detail: "現場対応", hours: null, kouban: "SE-26", customer: "", product: "", continued: false },
        { detail: "第三者チェック", hours: "8.0", kouban: "", customer: "", product: "", continued: true },
      ],
      signatureName: "今泉 太郎", signatureEmail: "imaizumi@lineworks.co.jp",
    },
  },
  {
    name: "empty",
    gas: {
      staffName: "佐藤", todayDate: "2026-05-11", prevDate: "2026-05-09",
      todayItems: [], prevItems: [],
      signatureCompany: "株式会社ラインワークス", signatureName: "佐藤", signatureEmail: "sato@lineworks.co.jp",
    },
    py: {
      staffName: "佐藤", todayDate: "2026-05-11", prevDate: "2026-05-09",
      todayItems: [], prevItems: [], signatureName: "佐藤", signatureEmail: "sato@lineworks.co.jp",
    },
  },
  {
    name: "today_only_with_halfday_pm",
    gas: {
      staffName: "鈴木", todayDate: "2026-04-30", prevDate: "2026-04-28",
      todayItems: [{ detail: "購入部品手配", duration: "半日（午後）", kobanCode: "LW25999", customer: "", productName: "治具" }],
      prevItems: [{ detail: "", duration: 2, kobanCode: "LW1", customer: "", productName: "", continued: true }],
      signatureCompany: "株式会社ラインワークス", signatureName: "鈴木 一郎", signatureEmail: "suzuki@lineworks.co.jp",
    },
    py: {
      staffName: "鈴木", todayDate: "2026-04-30", prevDate: "2026-04-28",
      todayItems: [{ detail: "購入部品手配", hours: "4", hoursLabel: "半日（午後）", kouban: "LW25999", customer: "", product: "治具" }],
      prevItems: [{ detail: "", hours: "2", kouban: "LW1", customer: "", product: "", continued: true }],
      signatureName: "鈴木 一郎", signatureEmail: "suzuki@lineworks.co.jp",
    },
  },
];

const out = cases.map((c) => ({ name: c.name, py: c.py, expected: ctx.buildMailBody(c.gas) }));
const dest = path.join(repo, "vps-app", "api", "tests", "fixtures", "mailbody_golden.json");
fs.mkdirSync(path.dirname(dest), { recursive: true });
fs.writeFileSync(dest, JSON.stringify(out, null, 2) + "\n", "utf8");
console.log("wrote", dest, out.length, "cases");
