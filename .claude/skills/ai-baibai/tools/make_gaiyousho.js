#!/usr/bin/env node
/* 物件資料メーカー（このリポジトリの index.html）を自動で動かし、物件概要書（販売図面）と添付資料を1つのPDFにする道具。
   会社がふだん使っている物件資料メーカーと、同じ見た目・同じ並び（物件概要書 → 物件写真 → 地図 → 用途地域図 → 謄本 → 公図 → その他の資料）になる。

   使い方:
     node make_gaiyousho.js 入力.json "物件概要書（物件名）_YYMMDD_下書き.pdf"
     （引数なしで動かすと入力の例が出る）

   入力.json:
     物件名, 店舗（"honsha" 本社 ／ "ishigaki" 石垣支店）,
     ファイル: 入れる資料（登記簿PDF・地図PDF・写真・レントロールPDF・課税明細 など。入力.json からの場所）
       - 地図は名前に「広域」「拡大」「航空」「公図」「用途」が入っていると種類が分かる（make_maps.py の地図はそのまま使える）
       - 写真は名前の順に並ぶ（01_外観.jpg のように番号をつける）。最初の5枚が写真ページに入る
       - 名前に「レントロール」「課税明細」などが入ったPDFは、書類として綴じる
     項目: 物件概要書の欄（下の EXAMPLE）。登記簿から読める欄（所在・地積・地目・建物）は、空にしておくとアプリが登記簿から入れる
     写真ページ: "5"（5枚レイアウト）／"1"（外観1枚）／"0"（入れない）
   結果: PDF（物件概要書＋写真＋地図＋謄本＋書類）、物件概要書だけの「_1枚.pdf」（査定書の冊子用）、
         同じ名前の .json（入った値・要確認の欄・ページの一覧）
   必要なもの: Node.js と Playwright（npm i playwright → npx playwright install chromium）。クラウドの作業環境には入っている。
   AIは使わない（文章・値は AI売買部の担当AIが用意して「項目」に入れる）。 */
"use strict";
const fs = require("fs");
const path = require("path");

const EXAMPLE = {
  物件名: "（例）○○の土地",
  店舗: "honsha",
  ファイル: ["00_お預かり資料/登記/土地全部事項.pdf", "02_調査/地図/地図（広域）.pdf", "02_調査/地図/地図（拡大）.pdf",
    "02_調査/地図/航空写真.pdf", "00_お預かり資料/写真/01_外観.jpg", "06_販売/レントロール（○○）_261201.pdf"],
  写真ページ: "5",
  項目: {
    title: "【○○市○○ 約100坪の土地】", catch1: "（キャッチコピー1）", catch2: "（キャッチコピー2）",
    points: [{ label: "交通", text: "（事実だけで書く）" }, { label: "立地", text: "" }, { label: "土地", text: "" }, { label: "法令", text: "" }],
    name: "○○の土地", addrDisp: "", transport: [{ line: "○○バス", stop: "○○", walk: "徒歩5分（350m）" }],
    gakku: "○○小学校・○○中学校（通学区域は要確認）", genkyo: "更地", kyokai: "調査中", road: "北側 市道 幅員約6m", frontage: "約15m",
    zoning: "第一種住居地域", kenpei: "60%", yoseki: "200%", price: "3,000万円", torihiki: "仲介", kokai: "公開", tanto: "",
    remarks: "", extra: [{ label: "満室時年間賃料", value: "" }]
  }
};

async function main() {
  const [, , inJson, outPdf] = process.argv;
  if (!inJson || !outPdf) {
    console.log(fs.readFileSync(__filename, "utf8").split("\n").slice(1, 19).join("\n"));
    console.log("EXAMPLE =", JSON.stringify(EXAMPLE, null, 1));
    process.exit(2);
  }
  const inp = JSON.parse(fs.readFileSync(inJson, "utf8"));
  const base = path.dirname(path.resolve(inJson));
  const app = inp.アプリ ? path.resolve(base, inp.アプリ) : path.resolve(__dirname, "../../../../index.html");
  if (!fs.existsSync(app)) throw new Error("物件資料メーカー（index.html）が見つからない：" + app);
  const files = (inp.ファイル || []).map(f => (path.isAbsolute(f) ? f : path.join(base, f)));
  const missing = files.filter(f => !fs.existsSync(f));
  // 写真の名前に地図の言葉が入っていると、アプリが地図と判定してしまう
  const MAPWORDS = ["広域", "拡大", "航空", "公図", "地積", "用途", "都市計画", "案内図", "地図", "住宅地図", "ゼンリン", "詳細図", "販売図面", "マイソク", "チラシ"];
  const badPhotos = files.filter(f => /\.(jpe?g|png|webp)$/i.test(f) && MAPWORDS.some(w => path.basename(f).includes(w)) && !/地図|公図|航空|用途/.test(path.dirname(f)));
  const present = files.filter(f => fs.existsSync(f));

  let chromium;
  try { ({ chromium } = require("playwright")); }
  catch { throw new Error("Playwright がない（npm i playwright と npx playwright install chromium）"); }
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1500, height: 1300 } });
  page.on("dialog", d => d.dismiss().catch(() => {}));
  const logs = [];
  page.on("pageerror", e => logs.push("ページのエラー：" + e.message));
  await page.goto("file://" + app);
  await page.waitForFunction(() => typeof S !== "undefined" && typeof addFiles === "function" && typeof buildPdf === "function", null, { timeout: 60000 });
  await page.waitForFunction(() => typeof AI !== "undefined" && AI.state !== "checking", null, { timeout: 30000 }).catch(() => {});

  // 見本の読み込みが終わるのを待ってから消し、店舗の帯を選び、資料を入れる（アプリの addFiles をそのまま使う）
  await page.waitForTimeout(1500);
  const MIME = { pdf: "application/pdf", jpg: "image/jpeg", jpeg: "image/jpeg", png: "image/png", webp: "image/webp",
    xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xls: "application/vnd.ms-excel", csv: "text/csv",
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", txt: "text/plain" };
  const payload = present.map(f => ({ name: path.basename(f), type: MIME[path.extname(f).slice(1).toLowerCase()] || "application/octet-stream",
    b64: fs.readFileSync(f).toString("base64") }));
  await page.evaluate(async ({ office, fl }) => {
    resetAll(true);
    if (office && S.co.offices[office]) S.co.office = office;
    const list = fl.map(x => { const bin = atob(x.b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return new File([u], x.name, { type: x.type }); });
    if (list.length) await addFiles(list);
  }, { office: inp.店舗 || "honsha", fl: payload });

  // 担当AIが用意した値を入れる（手で入れた値と同じ扱い：一番強い）
  const result = await page.evaluate(async ({ vals, photoMode }) => {
    for (const [k, v] of Object.entries(vals || {})) {
      if (v === undefined || v === null) continue;
      if (typeof v === "string" && v === "" && S.d[k]) continue; // 空欄は、登記簿から読んだ値を残す
      setv(k, v, "manual");
    }
    if (photoMode) document.querySelector("#tgPhoto").value = String(photoMode);
    renderForm(); renderPages();
    await document.fonts.ready;
    const pages = pageList();
    let blob;
    try { blob = await buildPdf(pages, !!window.PDFLib); }
    catch (e) { document.querySelector("#offscreen").innerHTML = ""; blob = await buildPdf(pages, false); }
    const b64 = async bl => { const buf = new Uint8Array(await bl.arrayBuffer()); let s = ""; for (let i = 0; i < buf.length; i += 0x8000) s += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000)); return btoa(s); };
    // 査定書の冊子に入れる「物件概要書だけ」（1枚目）。地図・写真は冊子のそれぞれの場所に入るため
    const one = await buildPdf([pages[0]], false);
    const unc = [...S.unc].map(k => ({ 欄: k, 値: S.d[k], メモ: S.notes[k] || "" }));
    return {
      pdf: await b64(blob), pdf1: await b64(one),
      ページ: pages.map(p => ({ 番号: p.no, 種類: p.label })),
      値: S.d,
      値の出どころ: S.src,
      要確認の欄: unc,
      登記簿: S.reg.map(r => ({ ファイル: r.name, 読めた: !!r.parsed, 画像だけ: !!r.scan })),
      地図と資料: S.maps.map(m => ({ ファイル: m.name, 種類: m.label, 添付: !!m.include, メモ: m.aiNote || "" })),
      写真: S.photos.map(p => ({ ファイル: p.name, 添付: !!p.include })),
      読み取った書類: S.docs.map(d => ({ ファイル: d.name, 種類: d.docType || d.kind }))
    };
  }, { vals: inp.項目 || {}, photoMode: inp.写真ページ });

  fs.writeFileSync(outPdf, Buffer.from(result.pdf, "base64"));
  const onePdf = outPdf.replace(/\.pdf$/i, "") + "_1枚.pdf";
  fs.writeFileSync(onePdf, Buffer.from(result.pdf1, "base64"));
  delete result.pdf; delete result.pdf1;
  result.物件概要書だけ = onePdf;
  result.入れられなかったファイル = missing;
  result.ブラウザの記録 = logs;
  result.注意 = [];
  if (!result.登記簿.length) result.注意.push("登記簿のPDFが入っていない（所在・地積・地目・建物は「項目」の値だけで作った）");
  if (result.登記簿.some(r => !r.読めた)) result.注意.push("画像だけの登記簿は、AIなしでは読めない（項目に値を入れるか、文字のあるPDFを使う）");
  if (!result.写真.length) result.注意.push("写真が入っていない（写真ページなし）");
  if (badPhotos.length) result.注意.push("写真の名前に地図の言葉（広域・拡大・航空・公図・用途 など）が入っているため、地図として扱われた可能性：" + badPhotos.map(f => path.basename(f)).join("、") + "（名前を変えて作り直す）");
  if (result.要確認の欄.length) result.注意.push("要確認の欄がある（プレビューで黄色。担当者が確かめてから社外に出す）");
  fs.writeFileSync(outPdf.replace(/\.pdf$/i, "") + ".json", JSON.stringify(result, null, 1));
  console.log(JSON.stringify({ PDF: outPdf, 物件概要書だけ: onePdf, ページ: result.ページ, 要確認の欄: result.要確認の欄.map(x => x.欄), 注意: result.注意,
    入れられなかったファイル: missing, ブラウザの記録: logs.slice(0, 5) }, null, 1));
  await browser.close();
}

main().catch(e => { console.error("物件概要書を作れなかった：" + (e && e.message)); process.exit(1); });
