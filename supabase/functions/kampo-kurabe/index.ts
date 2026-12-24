// 漢方くらべ（同じ処方の各社製品を並べて比べる）の Supabase Edge Function
//
// アプリから（ログイン済み・ALLOWED_EMAIL のアカウントのみ）:
//   formulas（登録済みの処方の一覧）/ compare（処方名で各社の製品を読む）
//   import（PMDAの添付文書ページのURL、PDF、貼り付けた文章から項目を読み取る。保存はしない）
//   save（確認した内容を保存）/ remove（消す）
// データは公開されている添付文書から取り、出典URLと取得日を一緒に残す。
// 読み込みに行くのは PMDA（pmda.go.jp）と厚労省（mhlw.go.jp）だけ。
//   prices（読み込んだ薬価の基準日と件数）/ pricesUpload（画面で読んだ厚労省Excelの行を保存）/ pricesUrl（厚労省のExcelのURLから読む）
// 薬価は厚労省の「薬価基準収載品目リスト」（Excel）から。販売名で製品に結びつける。手で入れた薬価があればそちらを優先。
//   revisions（改訂のお知らせ）/ seenRevisions（既読にする）/ checkNow（今すぐ改訂を確かめる）
// 改訂見張り: 定期実行（pg_cron、毎週月曜 6:00 JST）から。ヘッダー x-cron-key が kk_config.cron_key と同じときだけ。
//   登録した製品の出典（PMDAのページ）を1件ずつ間をあけて読み、前回から変わっていたら項目ごとの違いを kk_revisions に残す。
//   手で新しい版を入れ直したとき（save で id あり）も、前の中身との違いを残す。
//   設定（app_settings の app=kampo, key=revision_watch）がオン（true）のときだけ動く。初期値オフ。
//   オフの間は定期実行が来ても何も読みに行かず、AIも呼ばずにすぐ終わる。「今すぐ確かめる」（checkNow）は手で押したときなので動く。
//   watch（オン・オフを読む）/ setWatch（オン・オフを変える）
// 使うシークレット: ALLOWED_EMAIL / ANTHROPIC_API_KEY（ほかのアプリと共通）
import "jsr:@supabase/functions-js/edge-runtime.d.ts";
import { createClient } from "npm:@supabase/supabase-js@2";
import * as XLSX from "npm:xlsx@0.18.5";

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type, x-cron-key",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { ...CORS, "Content-Type": "application/json; charset=utf-8" } });

const norm = (k: string) => k.toUpperCase().replace(/[^A-Z0-9]/g, "");
function env(name: string, ...aliases: string[]): string {
  const wanted = new Set([name, ...aliases].map(norm));
  for (const [k, v] of Object.entries(Deno.env.toObject())) {
    if (wanted.has(norm(k))) return v.trim().replace(/^["']|["']$/g, "").trim();
  }
  return "";
}
const admin = createClient(Deno.env.get("SUPABASE_URL")!, Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!, { auth: { persistSession: false } });

async function requireUser(req: Request) {
  const token = (req.headers.get("Authorization") ?? "").replace(/^Bearer\s+/i, "");
  if (!token) return null;
  const { data, error } = await admin.auth.getUser(token);
  if (error || !data?.user) return null;
  const allowed = env("ALLOWED_EMAIL").toLowerCase().split(",").map((x) => x.trim()).filter(Boolean);
  if (!allowed.includes((data.user.email ?? "").toLowerCase())) return null;
  return data.user;
}

async function setting(key: string, fallback: string) {
  const { data } = await admin.from("app_settings").select("value").eq("app", "kampo").eq("key", key).maybeSingle();
  const v = data?.value;
  return typeof v === "string" && v.trim() ? v.trim() : fallback;
}

// 改訂見張りのオン・オフ（値が true のときだけオン。行が無い・読めないときはオフ）
async function watchOn() {
  const { data, error } = await admin.from("app_settings").select("value").eq("app", "kampo").eq("key", "revision_watch").maybeSingle();
  if (error) return false;
  return data?.value === true;
}
async function setWatchOn(on: boolean) {
  const { error } = await admin.from("app_settings").upsert({ app: "kampo", key: "revision_watch", value: on,
    note: "漢方くらべ：毎週月曜6時の改訂見張り（オンのときだけPMDAを確かめ、変わっていたらAIで読み直す。オフなら何もしない）", updated_at: new Date().toISOString() }, { onConflict: "app,key" });
  if (error) throw error;
  return on;
}

// 処方名をそろえる（「ツムラ」「エキス顆粒（医療用）」などを外す）
function formulaOf(name: string) {
  return String(name ?? "")
    .replace(/\s/g, "")
    .replace(/^(ツムラ|クラシエ|コタロー|オースギ|三和|サンワ|JPS|ジェーピーエス|本草|太虎堂|東洋|テイコク|マツウラ|大杉|小太郎)/, "")
    .replace(/[（(]医療用[）)]/g, "")
    .replace(/エキス.*$/, "")
    .replace(/(細粒|顆粒|錠|カプセル)[^\s]*$/, "")
    .replace(/(丸|散)料$/, "$1")
    .replace(/[「」]/g, "")
    .trim();
}

// 販売名の照合用（全角半角・空白・（医療用）をそろえる）
const nameKey = (s: string) => String(s ?? "").normalize("NFKC").replace(/\s/g, "").replace(/\(医療用\)/g, "").trim();

// ── 薬価（厚労省の薬価基準収載品目リスト） ──
type PriceRow = { yj: string; name: string; maker: string | null; spec: string | null; price: number | null };
function parsePriceSheet(aoa: unknown[][]): { rows: PriceRow[]; baseDate: string | null } {
  let baseDate: string | null = null;
  let hi = -1, col: Record<string, number> = {};
  for (let i = 0; i < Math.min(aoa.length, 40); i++) {
    const r = (aoa[i] ?? []).map((c) => String(c ?? "").normalize("NFKC").replace(/\s/g, ""));
    const line = r.join(" ");
    const m = line.match(/((令和|平成)\d+年\d+月\d+日|\d{4}年\d+月\d+日)[^ ]*適用/);
    if (m && !baseDate) baseDate = m[1];
    const name = r.findIndex((c) => c === "品名" || c.includes("品名"));
    const price = r.findIndex((c) => c === "薬価" || (c.startsWith("薬価") && !c.includes("コード") && !c.includes("収載") && !c.includes("基準")));
    if (name >= 0 && price >= 0) {
      hi = i;
      col = { name, price, code: r.findIndex((c) => c.includes("コード")), maker: r.findIndex((c) => c.includes("メーカー") || c.includes("製造販売")), spec: r.findIndex((c) => c.includes("規格")) };
      break;
    }
  }
  if (hi < 0) return { rows: [], baseDate };
  const rows: PriceRow[] = [];
  for (const raw of aoa.slice(hi + 1)) {
    const r = raw ?? [];
    const name = String(r[col.name] ?? "").trim();
    const yj = String(col.code >= 0 ? r[col.code] ?? "" : "").normalize("NFKC").trim();
    if (!name) continue;
    if (!(yj.startsWith("520") || name.includes("エキス"))) continue; // 漢方製剤だけ
    const pv = Number(String(r[col.price] ?? "").replace(/[,円]/g, ""));
    rows.push({ yj: yj || "name:" + nameKey(name), name, maker: col.maker >= 0 ? String(r[col.maker] ?? "").trim() || null : null, spec: col.spec >= 0 ? String(r[col.spec] ?? "").trim() || null : null, price: Number.isFinite(pv) ? pv : null });
  }
  return { rows, baseDate };
}
async function savePrices(rows: PriceRow[], baseDate: string | null, source: string) {
  if (!rows.length) throw new Error("漢方製剤の行が見つかりませんでした。厚労省の「内用薬」のファイルか確かめてください");
  const now = new Date().toISOString();
  const byYj = new Map<string, PriceRow>();
  for (const r of rows) byYj.set(r.yj, r); // 同じコードが2回あれば後の行
  const recs = [...byYj.values()].map((r) => ({ ...r, name_key: nameKey(r.name), base_date: baseDate, source, loaded_at: now }));
  const { error: de } = await admin.from("kk_prices").delete().neq("yj", "");
  if (de) throw de;
  for (let i = 0; i < recs.length; i += 500) {
    const { error } = await admin.from("kk_prices").upsert(recs.slice(i, i + 500), { onConflict: "yj" });
    if (error) throw error;
  }
  return { count: recs.length, base_date: baseDate, source };
}
async function priceStatus() {
  const { data, count } = await admin.from("kk_prices").select("base_date, source, loaded_at", { count: "exact" }).limit(1);
  return { count: count ?? 0, base_date: data?.[0]?.base_date ?? null, source: data?.[0]?.source ?? null, loaded_at: data?.[0]?.loaded_at ?? null };
}

// ── PMDAだけを読む ──
function okUrl(u: string) {
  try {
    const x = new URL(u);
    return x.protocol === "https:" && (x.hostname === "www.pmda.go.jp" || x.hostname === "www.info.pmda.go.jp" || x.hostname === "pmda.go.jp");
  } catch { return false; }
}
function htmlText(h: string) {
  return h.replace(/<script[\s\S]*?<\/script>/gi, " ").replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div|tr|li|h\d|table)>/gi, "\n").replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n))
    .replace(/[ \t]+/g, " ").replace(/\n\s*\n+/g, "\n").trim();
}
const toB64 = (buf: ArrayBuffer) => {
  const b = new Uint8Array(buf); let s = "";
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
  return btoa(s);
};
async function sha256(data: string | ArrayBuffer) {
  const buf = typeof data === "string" ? new TextEncoder().encode(data) : new Uint8Array(data);
  const h = await crypto.subtle.digest("SHA-256", buf);
  return [...new Uint8Array(h)].map((b) => b.toString(16).padStart(2, "0")).join("");
}
async function fetchPmda(url: string): Promise<{ text?: string; pdf?: string; url: string; hash: string }> {
  const get = (u: string) => fetch(u, { headers: { "User-Agent": "Mozilla/5.0 (kampo-kurabe personal use)", "Accept-Language": "ja" }, redirect: "follow" });
  const r = await get(url);
  if (!r.ok) throw new Error(`PMDAのページを開けませんでした（${r.status}）`);
  const finalUrl = r.url || url;
  if (!okUrl(finalUrl)) throw new Error("PMDA以外のページに移ったため読み込みを止めました");
  const ct = r.headers.get("content-type") ?? "";
  if (ct.includes("pdf")) {
    const buf = await r.arrayBuffer();
    if (buf.byteLength > 15e6) throw new Error("PDFが大きすぎます");
    return { pdf: toB64(buf), url: finalUrl, hash: await sha256(buf) };
  }
  const html = await r.text();
  const text = htmlText(html);
  // 本文が短く、添付文書PDFへのリンクだけのページなら、そのPDFを読む
  if (text.length < 1500) {
    const m = html.match(/href="([^"]*(ResultDataSetPDF|\.pdf)[^"]*)"/i);
    if (m) {
      const pu = new URL(m[1].replace(/&amp;/g, "&"), finalUrl).toString();
      if (okUrl(pu)) {
        const r2 = await get(pu);
        if (r2.ok && (r2.headers.get("content-type") ?? "").includes("pdf")) { const b2 = await r2.arrayBuffer(); return { pdf: toB64(b2), url: pu, hash: await sha256(b2) }; }
      }
    }
  }
  if (text.length < 200) throw new Error("ページから文章を読み取れませんでした。PDFを選ぶか、文章を貼り付けてください");
  return { text: text.slice(0, 120000), url: finalUrl, hash: await sha256(text) };
}

// ── AIで添付文書の項目を読み取る ──
const PROMPT = `次は医療用漢方エキス製剤の添付文書です。書いてあることだけを、言い換えずにそのまま抜き出し、JSONだけを返してください（前後に文章を付けない）。
書いていない項目は null にします。推測で埋めないでください。数字は書いてあるとおりにします。
{
 "product_name": "販売名（例: ツムラ抑肝散加陳皮半夏エキス顆粒（医療用））",
 "maker": "会社の短い呼び名（ツムラ／クラシエ／コタロー／オースギ／三和／JPS／本草／太虎堂 など。製造販売元から）",
 "maker_full": "製造販売元の正式名",
 "number": "製品番号（例: 83、EK-83、N83）。なければ null",
 "approval_no": "承認番号",
 "form": "剤形（細粒剤・顆粒剤・錠剤 など）",
 "appearance": "色・におい・味など性状をまとめて1行",
 "daily_dose_g": 1日量の数値（g。錠剤なら null）,
 "daily_dose_text": "1日量の書き方そのまま（例: 7.5g、18錠）",
 "extract_g": 1日量に含まれる乾燥エキスの量（g、数値）,
 "extract_text": "エキス量の書き方そのまま（例: 本品7.5g中 乾燥エキス4.5g）",
 "herbs": [{"name": "生薬名（カタカナ表記のまま）", "g": 1日量あたりのg数}],
 "efficacy": "効能又は効果（全文そのまま）",
 "usage": "用法及び用量（全文そのまま）",
 "price": "薬価（書いてあれば。例: 10.30円/g）",
 "revised": "作成・改訂年月（例: 2023年7月改訂（第1版））",
 "precautions": "使用上の注意（警告・禁忌・重要な基本的注意・特定の背景を有する患者に関する注意・相互作用・副作用・その他の注意）の本文を、見出しをつけてそのまま。なければ null"
}
herbs は書いてある順に、生薬名とg数をすべて入れてください。`;

async function extract(src: { text?: string; pdf?: string }) {
  const key = env("ANTHROPIC_API_KEY");
  if (!key) throw new Error("ANTHROPIC_API_KEY が設定されていません");
  const model = await setting("extract_model", "claude-sonnet-5-6");
  const content: unknown[] = [];
  if (src.pdf) content.push({ type: "document", source: { type: "base64", media_type: "application/pdf", data: src.pdf } });
  else content.push({ type: "text", text: "【添付文書】\n" + src.text });
  content.push({ type: "text", text: PROMPT });
  const r = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "x-api-key": key, "anthropic-version": "2023-06-01", "content-type": "application/json" },
    body: JSON.stringify({ model, max_tokens: 16000, messages: [{ role: "user", content }] }),
  });
  const d = await r.json();
  if (!r.ok) throw new Error("AIの読み取りに失敗しました：" + (d?.error?.message ?? r.status));
  const out = (d.content ?? []).filter((c: { type: string }) => c.type === "text").map((c: { text: string }) => c.text).join("");
  const m = out.match(/\{[\s\S]*\}/);
  if (!m) throw new Error("読み取った内容を整理できませんでした");
  const p = JSON.parse(m[0]);
  p.herbs = Array.isArray(p.herbs) ? p.herbs.filter((h: { name?: string }) => h?.name).map((h: { name: string; g: unknown }) => ({ name: String(h.name).trim(), g: h.g === null || h.g === undefined || h.g === "" ? null : Number(h.g) })) : [];
  p.formula = formulaOf(p.product_name ?? "");
  return p;
}

const COLS = ["formula", "maker", "maker_full", "product_name", "number", "approval_no", "form", "appearance", "daily_dose_g", "daily_dose_text",
  "extract_g", "extract_text", "herbs", "efficacy", "usage", "price", "price_source", "revised", "source_url", "source_kind", "fetched_at", "note", "precautions", "snapshot_hash"];
function clean(p: Record<string, unknown>) {
  const o: Record<string, unknown> = {};
  for (const c of COLS) if (p[c] !== undefined) o[c] = p[c] === "" ? null : p[c];
  for (const c of ["daily_dose_g", "extract_g"]) if (o[c] !== undefined && o[c] !== null) { const n = Number(o[c]); o[c] = Number.isFinite(n) ? n : null; }
  if (!o.formula && o.product_name) o.formula = formulaOf(String(o.product_name));
  if (!o.formula || !o.product_name) throw new Error("処方名と販売名は必要です");
  return o;
}

// ── 前の版との違い ──
const FIELDS: [string, string][] = [["revised", "改訂"], ["form", "剤形"], ["daily_dose_text", "1日量"], ["extract_g", "エキス量（g）"], ["herbs", "構成生薬"],
  ["efficacy", "効能又は効果"], ["usage", "用法及び用量"], ["precautions", "使用上の注意"], ["appearance", "性状"], ["approval_no", "承認番号"]];
const flat = (v: unknown) => String(v ?? "").normalize("NFKC").replace(/\s/g, "");
const pieces = (t: unknown) => String(t ?? "").normalize("NFKC").replace(/\s+/g, "").split(/(?<=[、。；;\n])/).map((x) => x.trim()).filter(Boolean);
type Change = { label: string; before?: string | null; after?: string | null; added?: string[]; removed?: string[] };
function diffProducts(o: Record<string, unknown>, n: Record<string, unknown>): Change[] {
  const out: Change[] = [];
  for (const [k, label] of FIELDS) {
    const a = o[k], b = n[k];
    if (b === null || b === undefined || b === "") continue; // 新しい方で読み取れなかった項目は比べない
    if (k === "herbs") {
      const ha = new Map(((a as { name: string; g: number }[]) ?? []).map((h) => [flat(h.name), h]));
      const hb = new Map(((b as { name: string; g: number }[]) ?? []).map((h) => [flat(h.name), h]));
      if (!ha.size) continue;
      const added: string[] = [], removed: string[] = [];
      for (const [nm, h] of hb) { const x = ha.get(nm); if (!x) added.push(`${h.name} ${h.g ?? ""}g`); else if (Number(x.g) !== Number(h.g)) { removed.push(`${x.name} ${x.g}g`); added.push(`${h.name} ${h.g}g`); } }
      for (const [nm, h] of ha) if (!hb.has(nm)) removed.push(`${h.name} ${h.g ?? ""}g`);
      if (added.length || removed.length) out.push({ label, added, removed });
      continue;
    }
    if (a === null || a === undefined || a === "") continue; // 前の版に無かった項目は「違い」にしない
    if (flat(a) === flat(b)) continue;
    if (["efficacy", "usage", "precautions"].includes(k)) {
      const pa = pieces(a), pb = pieces(b);
      const pk = (x: string) => flat(x).replace(/[、。；;]$/, "");
      const sa = new Set(pa.map(pk)), sb = new Set(pb.map(pk));
      const added = pb.filter((x) => !sa.has(pk(x))), removed = pa.filter((x) => !sb.has(pk(x)));
      if (added.length || removed.length) out.push({ label, added, removed });
    } else out.push({ label, before: String(a), after: String(b) });
  }
  return out;
}
async function recordRevision(old: Record<string, unknown>, changes: Change[], newRevised: unknown, how: string) {
  if (!changes.length) return;
  await admin.from("kk_revisions").insert({ product_id: old.id, product_name: old.product_name, maker: old.maker, formula: old.formula,
    old_revised: old.revised ?? null, new_revised: newRevised ?? old.revised ?? null, changes, how });
}

// ── 改訂見張り（1件ずつ、間をあけて） ──
const revLine = (t: string) => { const m = t.normalize("NFKC").replace(/\s/g, "").match(/\d{4}年\d{1,2}月(改訂|作成)(\(第\d+版\))?/); return m ? m[0] : null; };
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
async function checkOne(p: Record<string, unknown>) {
  const now = new Date().toISOString();
  const mark = (note: string, extra: Record<string, unknown> = {}) => admin.from("kk_products").update({ checked_at: now, check_note: note, ...extra }).eq("id", p.id);
  if (!p.source_url || !okUrl(String(p.source_url))) { await mark("出典がPMDAのページではないので、自動では確かめられません"); return "skip"; }
  let got;
  try { got = await fetchPmda(String(p.source_url)); }
  catch (e) { await mark("読み込めませんでした：" + (e instanceof Error ? e.message : String(e))); return "error"; }
  if (p.snapshot_hash && p.snapshot_hash === got.hash) { await mark("変わりなし"); return "same"; }
  // 文章のページなら、改訂年月だけ先に見る（変わっていなければAIは使わない）
  if (got.text) {
    const line = revLine(got.text);
    if (line && line === revLine(String(p.revised ?? ""))) { await mark("変わりなし", { snapshot_hash: got.hash }); return "same"; }
  }
  let n: Record<string, unknown>;
  try { n = await extract(got); }
  catch (e) { await mark("読み取れませんでした：" + (e instanceof Error ? e.message : String(e))); return "error"; }
  const changes = diffProducts(p, n);
  const upd: Record<string, unknown> = { snapshot_hash: got.hash, fetched_at: now };
  for (const [k] of FIELDS) if (n[k] !== null && n[k] !== undefined && n[k] !== "" && !(k === "herbs" && !(n.herbs as unknown[]).length)) upd[k] = n[k];
  for (const k of ["daily_dose_g", "extract_text", "maker_full", "number"]) if (n[k] !== null && n[k] !== undefined && n[k] !== "") upd[k] = n[k];
  await recordRevision(p, changes, n.revised, "自動チェック");
  await mark(changes.length ? "改訂あり" : "変わりなし", upd);
  return changes.length ? "changed" : "checked"; // checked = AIで読んだが違いなし
}
async function runChecks(maxAi = 3) {
  const { data } = await admin.from("kk_products").select("*").order("checked_at", { ascending: true, nullsFirst: true });
  const res: Record<string, number> = { same: 0, checked: 0, changed: 0, error: 0, skip: 0, later: 0 };
  let ai = 0;
  const started = Date.now();
  for (const p of data ?? []) {
    if (ai >= maxAi || Date.now() - started > 100_000) { res.later++; continue; } // 残りは次の回に
    const r = await checkOne(p);
    res[r] = (res[r] ?? 0) + 1;
    if (r === "changed" || r === "checked") ai++;
    await sleep(3000); // PMDAに負担をかけないよう間をあける
  }
  return res;
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") return new Response("ok", { headers: CORS });
  try {
    const cronKey = req.headers.get("x-cron-key");
    if (cronKey) {
      const { data } = await admin.from("kk_config").select("value").eq("key", "cron_key").maybeSingle();
      if (!data?.value || data.value !== cronKey) return json({ error: "合言葉が違います" }, 401);
      if (!(await watchOn())) return json({ skipped: true, reason: "改訂見張りはオフです（設定でオンにすると動きます）" });
      return json(await runChecks());
    }
    const user = await requireUser(req);
    if (!user) return json({ error: "ログインしてください" }, 401);
    const body = await req.json().catch(() => ({}));
    const a = body.action;

    if (a === "formulas") {
      const { data, error } = await admin.from("kk_products").select("formula, maker").order("formula");
      if (error) throw error;
      const map = new Map<string, string[]>();
      for (const r of data ?? []) { const m = map.get(r.formula) ?? []; m.push(r.maker); map.set(r.formula, m); }
      return json({ formulas: [...map].map(([formula, makers]) => ({ formula, makers })) });
    }

    if (a === "compare") {
      const f = formulaOf(body.formula ?? "");
      if (!f) return json({ error: "処方名を入れてください" }, 400);
      const { data, error } = await admin.from("kk_products").select("*").eq("formula", f).order("maker");
      if (error) throw error;
      const products = data ?? [];
      const keys = products.map((p) => nameKey(p.product_name));
      if (keys.length) {
        const { data: pr } = await admin.from("kk_prices").select("name, name_key, spec, price, base_date, source").in("name_key", keys);
        for (const p of products) {
          const hit = (pr ?? []).filter((x) => x.name_key === nameKey(p.product_name));
          (p as Record<string, unknown>).auto_price = hit.length ? hit.map((x) => ({ spec: x.spec, price: x.price, base_date: x.base_date, source: x.source })) : null;
        }
      }
      return json({ formula: f, products, price_status: await priceStatus() });
    }

    if (a === "import") {
      let src: { text?: string; pdf?: string }, url: string | null = null, kind = "", hash: string | null = null;
      if (body.url) {
        if (!okUrl(body.url)) return json({ error: "読み込めるのはPMDA（pmda.go.jp）のページだけです" }, 400);
        const got = await fetchPmda(body.url); src = got; url = got.url; kind = "PMDA 添付文書"; hash = got.hash;
      } else if (body.pdf) {
        src = { pdf: String(body.pdf) }; url = body.source_url ?? null; kind = "PDF（自分で選んだファイル）";
      } else if (body.text && String(body.text).trim().length > 50) {
        src = { text: String(body.text).slice(0, 120000) }; url = body.source_url ?? null; kind = "貼り付けた文章";
      } else return json({ error: "URL・PDF・文章のどれかを入れてください" }, 400);
      const p = await extract(src);
      p.source_url = url; p.source_kind = kind; p.fetched_at = new Date().toISOString(); p.snapshot_hash = hash;
      return json({ product: p });
    }

    if (a === "save") {
      const o = clean(body.product ?? {});
      if (!o.fetched_at) o.fetched_at = new Date().toISOString();
      o.updated_at = new Date().toISOString();
      if (body.product?.id && body.reimport) {
        const { data: old } = await admin.from("kk_products").select("*").eq("id", body.product.id).maybeSingle();
        if (old) await recordRevision(old, diffProducts(old, o), o.revised, "入れ直し");
      }
      const q = body.product?.id
        ? admin.from("kk_products").update(o).eq("id", body.product.id).select().single()
        : admin.from("kk_products").upsert(o, { onConflict: "product_name" }).select().single();
      const { data, error } = await q;
      if (error) throw error;
      return json({ product: data });
    }

    if (a === "prices") return json(await priceStatus());

    if (a === "revisions") {
      const { data, error } = await admin.from("kk_revisions").select("*").order("detected_at", { ascending: false }).limit(50);
      if (error) throw error;
      const { data: last } = await admin.from("kk_products").select("checked_at, check_note, product_name").order("checked_at", { ascending: false, nullsFirst: false }).limit(50);
      return json({ revisions: data ?? [], unseen: (data ?? []).filter((r) => !r.seen).length, checks: last ?? [] });
    }
    if (a === "seenRevisions") {
      const { error } = await admin.from("kk_revisions").update({ seen: true }).eq("seen", false);
      if (error) throw error;
      return json({ ok: true });
    }
    if (a === "checkNow") return json(await runChecks(2));
    if (a === "watch") return json({ on: await watchOn() });
    if (a === "setWatch") return json({ on: await setWatchOn(body.on === true) });

    if (a === "pricesUpload") {
      const rows: PriceRow[] = (Array.isArray(body.rows) ? body.rows : []).slice(0, 5000).map((r: Record<string, unknown>) => ({
        yj: String(r.yj ?? "").trim() || "name:" + nameKey(String(r.name ?? "")), name: String(r.name ?? "").trim(),
        maker: r.maker ? String(r.maker) : null, spec: r.spec ? String(r.spec) : null, price: Number.isFinite(Number(r.price)) ? Number(r.price) : null,
      })).filter((r: PriceRow) => r.name);
      return json(await savePrices(rows, body.base_date ? String(body.base_date) : null, String(body.source ?? "厚労省 薬価基準収載品目リスト")));
    }

    if (a === "pricesUrl") {
      let u: URL;
      try { u = new URL(String(body.url ?? "")); } catch { return json({ error: "URLを確かめてください" }, 400); }
      if (u.protocol !== "https:" || !(u.hostname === "www.mhlw.go.jp" || u.hostname === "mhlw.go.jp")) return json({ error: "読み込めるのは厚労省（mhlw.go.jp）のファイルだけです" }, 400);
      const r = await fetch(u.toString(), { headers: { "User-Agent": "Mozilla/5.0 (kampo-kurabe personal use)" } });
      if (!r.ok) throw new Error(`厚労省のファイルを開けませんでした（${r.status}）`);
      if (r.url && !/^https:\/\/(www\.)?mhlw\.go\.jp\//.test(r.url)) throw new Error("厚労省以外に移ったため読み込みを止めました");
      const wb = XLSX.read(new Uint8Array(await r.arrayBuffer()), { type: "array" });
      let rows: PriceRow[] = [], baseDate: string | null = body.base_date ? String(body.base_date) : null;
      for (const n of wb.SheetNames) {
        const got = parsePriceSheet(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: "" }) as unknown[][]);
        rows = rows.concat(got.rows); if (!baseDate) baseDate = got.baseDate;
      }
      return json(await savePrices(rows, baseDate, "厚労省 薬価基準収載品目リスト（" + u.toString() + "）"));
    }

    if (a === "remove") {
      const { error } = await admin.from("kk_products").delete().eq("id", body.id);
      if (error) throw error;
      return json({ ok: true });
    }

    return json({ error: "不明な操作です" }, 400);
  } catch (e) {
    console.error(e);
    return json({ error: e instanceof Error ? e.message : String(e) }, 500);
  }
});
