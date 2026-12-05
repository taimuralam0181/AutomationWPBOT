const express = require("express");
const XLSX = require("xlsx");

const app = express();
app.use(express.json());

const PORT = process.env.PORT || 3000;
const VERIFY_TOKEN = process.env.VERIFY_TOKEN || "taimur_soft_tech_verify";
const WHATSAPP_TOKEN = process.env.WHATSAPP_TOKEN || "";
const PHONE_NUMBER_ID = process.env.PHONE_NUMBER_ID || "";
const AI_API_KEY = process.env.AI_API_KEY || "";
const GRAPH_BASE = "https://graph.facebook.com/v20.0";

const SCHEMAS = {
  menu: [
    "code", "category", "item", "price", "tax_percent", "tax_inclusive",
    "sc_exempt", "discount_exempt", "active", "image", "portions",
    "price_lists", "tags", "type", "recipe", "combo", "sort_order"
  ],
  inventory: [
    "item", "unit", "qty_on_hand", "unit_cost", "reorder_level",
    "category", "purchase_unit", "purchase_factor", "sku", "min_level"
  ],
  recipes: ["menu_item", "ingredient", "qty", "unit", "portion"]
};

const sessions = new Map();
function getSession(user) {
  if (!sessions.has(user)) {
    sessions.set(user, { mode: "menu", batch: false, paused: false, vat: "0", taxIncl: "no", rows: [], pageCount: 0 });
  }
  return sessions.get(user);
}

function escCsv(val) {
  const s = String(val ?? "");
  return /["\n\r,]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
}

function toCsvBuffer(mode, rows) {
  const cols = SCHEMAS[mode];
  const lines = [cols.join(",")];
  rows.forEach((r, idx) => {
    const copy = { ...r };
    if (mode === "menu") copy.sort_order = String(idx + 1);
    lines.push(cols.map((c) => escCsv(copy[c])).join(","));
  });
  return Buffer.from("\uFEFF" + lines.join("\r\n"), "utf-8");
}

function parseMenuText(text, vat = "0", taxIncl = "no") {
  const lines = String(text || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const rows = [];
  let currentCat = "General", pendingItem = "";

  for (const line of lines) {
    const catMatch = line.match(/^(?:category|cat|section)\s*[:\-]\s*(.+)$/i);
    if (catMatch) { currentCat = catMatch[1].trim(); pendingItem = ""; continue; }
    const clean = line.replace(/[৳]/g, " ").replace(/\.{2,}/g, " ").trim();
    const priceOnly = clean.match(/^(\d{2,5}(?:\.\d+)?)\s*(?:\/-|tk|bdt)?$/i);
    if (priceOnly && pendingItem) {
      rows.push({
        code: "", category: currentCat, item: pendingItem, price: priceOnly[1],
        tax_percent: vat, tax_inclusive: taxIncl, sc_exempt: "no", discount_exempt: "no",
        active: "yes", image: "", portions: "", price_lists: "", tags: "",
        type: "single", recipe: "", combo: "", sort_order: String(rows.length + 1)
      });
      pendingItem = "";
      continue;
    }
    const multi = clean.match(/^(.+?)\s*\(([^)]*\d+[^)]*\/[^)]*)\)\s*$/);
    if (multi) {
      pendingItem = "";
      const parts = multi[2].split(/[\/|,]+/).map((p) => p.trim()).filter(Boolean);
      const portions = [];
      let firstPrice = "";
      for (const p of parts) {
        const pm = p.match(/^(.+?)\s+(\d+(?:\.\d+)?)$/);
        if (pm) { if (!firstPrice) firstPrice = pm[2]; portions.push(`${pm[1].trim()}=${pm[2]}`); }
      }
      if (portions.length > 0) {
        rows.push({
          code: "", category: currentCat, item: multi[1].trim(), price: firstPrice,
          tax_percent: vat, tax_inclusive: taxIncl, sc_exempt: "no", discount_exempt: "no",
          active: "yes", image: "", portions: portions.join("|"), price_lists: "", tags: "",
          type: "single", recipe: "", combo: "", sort_order: String(rows.length + 1)
        });
        continue;
      }
    }
    const single = clean.match(/^(.+?)[\s\-:–]+(\d{2,5}(?:\.\d+)?)\s*(?:\/-|tk|bdt)?$/i);
    if (single) {
      pendingItem = "";
      const name = single[1].replace(/[\-:–|•◆]+$/, "").replace(/^[•◆\-\s]+/, "").trim();
      if (name.length >= 2) {
        rows.push({
          code: "", category: currentCat, item: name, price: single[2],
          tax_percent: vat, tax_inclusive: taxIncl, sc_exempt: "no", discount_exempt: "no",
          active: "yes", image: "", portions: "", price_lists: "", tags: "",
          type: "single", recipe: "", combo: "", sort_order: String(rows.length + 1)
        });
      }
    } else if (clean.length >= 3 && /[a-zA-Z\u0980-\u09FF]{2,}/.test(clean)) {
      pendingItem = clean;
    }
  }
  return rows;
}

function parseCsvOutput(text, mode) {
  const lines = String(text || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const cols = SCHEMAS[mode];
  const rows = [];
  for (const line of lines) {
    if (/^(menu_item|item),/i.test(line)) continue;
    const parts = line.split(",").map((p) => p.replace(/^"|"$/g, "").trim());
    if (parts.length < 2) continue;
    const obj = {};
    cols.forEach((c, i) => { obj[c] = parts[i] ?? ""; });
    rows.push(obj);
  }
  return rows;
}

function mapExcelRows(mode, rawRows, vat = "0", taxIncl = "no") {
  const norm = (s) => String(s || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, "_");
  const pick = (obj, candidates) => {
    for (const k of Object.keys(obj)) if (candidates.includes(norm(k))) return obj[k];
    return "";
  };
  if (mode === "inventory") {
    const map = new Map();
    for (const r of rawRows) {
      const item = String(pick(r, ["item", "name", "ingredient", "product", "item_name"]) || "").trim();
      if (!item) continue;
      const cat = String(pick(r, ["category", "cat", "group"]) || "").trim();
      const rawUnit = String(pick(r, ["unit", "uom"]) || "kg").trim();
      const qty = Number(pick(r, ["qty_on_hand", "qty", "quantity", "stock"]) || 0);
      const sizePer = Number(pick(r, ["size_per_unit_kg_or_litre", "size_per_unit", "purchase_factor"]) || 0);
      const totalSize = Number(pick(r, ["total_size_kg_or_litre", "total_size"]) || 0);
      const totalCost = Number(pick(r, ["total_bdt", "total", "total_cost"]) || 0);
      const rate = Number(pick(r, ["unit_cost", "rate_per_unit_bdt", "rate", "cost", "price"]) || 0);
      let unit = rawUnit, finalQty = qty, pUnit = String(pick(r, ["purchase_unit"]) || "").trim();
      const pFactor = sizePer > 0 ? String(sizePer) : "";
      if (sizePer > 0) {
        unit = /oil|sauce|milk|liquid/i.test(cat + " " + item) ? "litre" : "kg";
        finalQty = totalSize > 0 ? totalSize : qty * sizePer;
        if (!pUnit) pUnit = rawUnit;
      }
      const finalTotal = totalCost > 0 ? totalCost : qty * rate;
      const key = item.toLowerCase();
      if (!map.has(key)) map.set(key, { item, unit, _qty: finalQty, _total: finalTotal, category: cat, purchase_unit: pUnit, purchase_factor: pFactor });
      else { const ex = map.get(key); ex._qty += finalQty; ex._total += finalTotal; }
    }
    return Array.from(map.values()).map((x) => ({
      item: x.item, unit: x.unit,
      qty_on_hand: String(Number(x._qty.toFixed(3))),
      unit_cost: x._qty > 0 ? String(Number((x._total / x._qty).toFixed(2))) : "0",
      reorder_level: "", category: x.category, purchase_unit: x.purchase_unit,
      purchase_factor: x.purchase_factor, sku: "", min_level: ""
    }));
  }
  if (mode === "recipes") {
    return rawRows.map((r) => ({
      menu_item: String(pick(r, ["menu_item", "dish", "food", "item", "recipe"]) || "").trim(),
      ingredient: String(pick(r, ["ingredient", "raw_material", "material"]) || "").trim(),
      qty: String(pick(r, ["qty", "quantity", "amount"]) || "").trim(),
      unit: String(pick(r, ["unit", "uom"]) || "gram").trim(),
      portion: String(pick(r, ["portion", "size", "variant"]) || "").trim()
    })).filter((r) => r.menu_item || r.ingredient);
  }
  return rawRows.map((r, i) => ({
    code: String(pick(r, ["code", "sku", "id"]) || "").trim(),
    category: String(pick(r, ["category", "cat", "section"]) || "General").trim(),
    item: String(pick(r, ["item", "name", "menu_item", "dish", "item_name"]) || "").trim(),
    price: String(pick(r, ["price", "rate", "amount", "bdt"]) || "").trim(),
    tax_percent: String(pick(r, ["tax_percent", "vat", "tax"]) || vat),
    tax_inclusive: String(pick(r, ["tax_inclusive"]) || taxIncl),
    sc_exempt: "no", discount_exempt: "no", active: "yes", image: "",
    portions: String(pick(r, ["portions", "portion", "variants"]) || "").trim(),
    price_lists: "", tags: "", type: "single", recipe: "", combo: "", sort_order: String(i + 1)
  })).filter((r) => r.item);
}

async function extractMediaWithAI(buffer, mimeType, mode) {
  if (!AI_API_KEY) throw new Error("AI_API_KEY সেট করা নেই!");
  const prompt = mode === "menu"
    ? "Extract all menu items from this file. Output ONLY plain lines using 'Category: <name>' for headings and '<Item Name> - <Price>' for items (or '<Item Name> (Portion1 Price1 / Portion2 Price2)' for multi-portion items). No markdown."
    : `Extract all ${mode} rows as CSV with header: ${SCHEMAS[mode].join(",")}. Output ONLY CSV rows without markdown.`;

  let models = ["gemini-3.8-flash", "gemini-2.5-flash"];
  try {
    const lr = await fetch(`https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(AI_API_KEY)}`);
    if (lr.ok) {
      const lj = await lr.json();
      const avail = (lj.models || [])
        .filter((m) => Array.isArray(m.supportedGenerationMethods) && m.supportedGenerationMethods.includes("generateContent"))
        .map((m) => m.name.replace(/^models\//, ""))
        .filter((n) => /flash/i.test(n) && !/tts|image|audio|lite/i.test(n));
      if (avail.length > 0) models = [...new Set([...avail.slice(0, 3), ...models])];
    }
  } catch (_) {}

  let lastErr = "AI Error";
  for (const model of models) {
    const res = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(AI_API_KEY)}`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: mimeType, data: buffer.toString("base64") } }] }]
      })
    });
    const json = await res.json();
    if (res.ok) return json?.candidates?.[0]?.content?.parts?.[0]?.text || "";
    lastErr = json?.error?.message || `API Error ${res.status}`;
  }
  throw new Error(lastErr);
}

async function downloadMetaMedia(mediaId) {
  const metaRes = await fetch(`${GRAPH_BASE}/${mediaId}`, {
    headers: { Authorization: `Bearer ${WHATSAPP_TOKEN}` }
  });
  const meta = await metaRes.json();
  if (!meta.url) throw new Error("Media URL পাওয়া যায়নি");
  const fileRes = await fetch(meta.url, {
    headers: { Authorization: `Bearer ${WHATSAPP_TOKEN}` }
  });
  const arr = await fileRes.arrayBuffer();
  return { buffer: Buffer.from(arr), mimeType: meta.mime_type || "application/octet-stream" };
}

async function sendText(to, body) {
  await fetch(`${GRAPH_BASE}/${PHONE_NUMBER_ID}/messages`, {
    method: "POST",
    headers: { Authorization: `Bearer ${WHATSAPP_TOKEN}`, "Content-Type": "application/json" },
    body: JSON.stringify({ messaging_product: "whatsapp", to, type: "text", text: { body } })
  });
}

async function sendCsvDocument(to, csvBuffer, filename, caption) {
  const form = new FormData();
  form.append("messaging_product", "whatsapp");
  form.append("file", new Blob([csvBuffer], { type: "text/csv" }), filename);
  const upRes = await fetch(`${GRAPH_BASE}/${PHONE_NUMBER_ID}/media`, {
    method: "POST",
    headers: { Authorization: `Bearer ${WHATSAPP_TOKEN}` },
    body: form
  });
  const upJson = await upRes.json();
  if (!upJson.id) throw new Error("CSV আপলোড হয়নি: " + JSON.stringify(upJson));

  await fetch(`${GRAPH_BASE}/${PHONE_NUMBER_ID}/messages`, {
    method: "POST",
    headers: { Authorization: `Bearer ${WHATSAPP_TOKEN}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      messaging_product: "whatsapp",
      to,
      type: "document",
      document: { id: upJson.id, filename, caption }
    })
  });
}

function getHelpText(s) {
  return (
    `🤖 *Taimur Soft Tech — Official Cloud Bot*\n\n` +
    `অবস্থা: *${s.paused ? "OFF ⏸️" : "ON ✅"}* | *${s.mode.toUpperCase()}* | *${s.batch ? "Batch" : "Single"}* | VAT: *${s.vat}%*\n\n` +
    `*1* — Menu বানাবো\n*2* — Inventory বানাবো\n*3* — Recipes বানাবো\n` +
    `*4* — অনেক ছবি একসাথে দেবো\n*5* — ১টা করে ছবি দেবো\n*6* — VAT (%) ঠিক করবো\n` +
    `*done* — সব ছবি মিলিয়ে ১টা CSV নিন\n*clear* — লিস্ট মুছুন\n*off* / *on* — বট বন্ধ/চালু`
  );
}

app.get("/", (_, res) => res.send("Taimur Soft Tech WhatsApp Cloud Bot Running!"));

app.get("/webhook", (req, res) => {
  const mode = req.query["hub.mode"];
  const token = req.query["hub.verify_token"];
  const challenge = req.query["hub.challenge"];
  if (mode === "subscribe" && token === VERIFY_TOKEN) return res.status(200).send(challenge);
  return res.sendStatus(403);
});

app.post("/webhook", async (req, res) => {
  res.sendStatus(200);
  try {
    const entry = req.body?.entry?.[0]?.changes?.[0]?.value;
    const msg = entry?.messages?.[0];
    if (!msg) return;

    const from = msg.from;
    const s = getSession(from);

    if (msg.type === "text") {
      const cmd = (msg.text?.body || "").trim().toLowerCase();
      if (cmd === "off" || cmd === "stop") { s.paused = true; await sendText(from, "⏸️ বট *OFF* হয়েছে। আবার চালু করতে *on* লিখুন।"); }
      else if (cmd === "on") { s.paused = false; await sendText(from, "▶️ বট *ON* হয়েছে!"); }
      else if (["hi", "hello", "help", "start", "0"].includes(cmd)) await sendText(from, getHelpText(s));
      else if (cmd === "1") { s.mode = "menu"; await sendText(from, "✅ মোড: *Menu*"); }
      else if (cmd === "2") { s.mode = "inventory"; await sendText(from, "✅ মোড: *Inventory*"); }
      else if (cmd === "3") { s.mode = "recipes"; await sendText(from, "✅ মোড: *Recipes*"); }
      else if (cmd === "4") { s.batch = true; await sendText(from, "📥 *Batch Mode চালু!* সব ছবি দিয়ে শেষে *done* লিখুন।"); }
      else if (cmd === "5") { s.batch = false; await sendText(from, "⚡ *Single Mode চালু!*"); }
      else if (cmd === "6" || cmd === "vat") await sendText(from, "💰 VAT বেছে নিন:\n*6a* (0%) | *6b* (5%) | *6c* (7.5%) | *6d* (15%)");
      else if (cmd === "6a") { s.vat = "0"; await sendText(from, "✅ VAT *0%* সেট হয়েছে!"); }
      else if (cmd === "6b") { s.vat = "5"; await sendText(from, "✅ VAT *5%* সেট হয়েছে!"); }
      else if (cmd === "6c") { s.vat = "7.5"; await sendText(from, "✅ VAT *7.5%* সেট হয়েছে!"); }
      else if (cmd === "6d") { s.vat = "15"; await sendText(from, "✅ VAT *15%* সেট হয়েছে!"); }
      else if (cmd === "clear") { s.rows = []; s.pageCount = 0; await sendText(from, "🗑️ লিস্ট ক্লিয়ার হয়েছে।"); }
      else if (cmd === "done") {
        if (s.rows.length === 0) await sendText(from, "⚠️ আগে ছবি বা ফাইল পাঠান।");
        else {
          const buf = toCsvBuffer(s.mode, s.rows);
          const count = s.rows.length;
          s.rows = []; s.pageCount = 0;
          await sendCsvDocument(from, buf, `SyncFood_${s.mode}.csv`, `✅ মোট ${count} টি রো তৈরি হয়েছে! (Taimur Soft Tech)`);
        }
      }
      return;
    }

    if (s.paused) return;
    let newRows = [];
    if (msg.type === "image") {
      await sendText(from, `⏳ ছবি স্ক্যান হচ্ছে (${s.mode})...`);
      const { buffer, mimeType } = await downloadMetaMedia(msg.image.id);
      const text = await extractMediaWithAI(buffer, mimeType, s.mode);
      newRows = s.mode === "menu" ? parseMenuText(text, s.vat, s.taxIncl) : parseCsvOutput(text, s.mode);
    } else if (msg.type === "document") {
      const fname = msg.document?.filename || "file";
      const { buffer, mimeType } = await downloadMetaMedia(msg.document.id);
      if (/\.(xlsx|xls|csv)$/i.test(fname)) {
        const wb = XLSX.read(buffer, { type: "buffer" });
        const raw = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
        newRows = mapExcelRows(s.mode, raw, s.vat, s.taxIncl);
      } else if (/\.pdf$/i.test(fname)) {
        await sendText(from, `⏳ PDF স্ক্যান হচ্ছে (${s.mode})...`);
        const text = await extractMediaWithAI(buffer, mimeType || "application/pdf", s.mode);
        newRows = s.mode === "menu" ? parseMenuText(text, s.vat, s.taxIncl) : parseCsvOutput(text, s.mode);
      }
    }

    if (newRows.length > 0) {
      if (s.batch) {
        s.rows.push(...newRows); s.pageCount += 1;
        await sendText(from, `📥 ফাইল #${s.pageCount} যোগ হয়েছে (+${newRows.length} টি, মোট *${s.rows.length}* টি)। শেষে *done* লিখুন!`);
      } else {
        const buf = toCsvBuffer(s.mode, newRows);
        await sendCsvDocument(from, buf, `SyncFood_${s.mode}.csv`, `✅ ${newRows.length} টি রো তৈরি হয়েছে! (Taimur Soft Tech)`);
      }
    }
  } catch (err) {
    console.error(err);
  }
});

app.listen(PORT, () => console.log("Taimur Soft Tech Cloud Bot running on port", PORT));
