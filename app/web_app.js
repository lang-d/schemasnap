import { parseSchema, schemaToSheets, schemaToMarkdown, schemaToMermaidEr, schemaToDocxConversation } from "./schema_parser.js";
import { buildXlsxBytes } from "./xlsx_builder.js";
import { parseMarkdownToBlocks } from "./parsers.js";
import { buildDocxBytes } from "./docx_builder.js";
import { STORE_CONFIG, FREE_DAILY_LIMIT, FREE_TABLE_LIMIT, canExportOffice, recordExportUsage, activateLicenseKey } from "./license.js";

const KEY = "schemasnap_web_state_v1";
const SAMPLES = {
  mysql: `CREATE TABLE \`users\` (
  \`id\` BIGINT UNSIGNED NOT NULL AUTO_INCREMENT COMMENT 'Primary user ID',
  \`member_code\` VARCHAR(16) NOT NULL DEFAULT '004819' COMMENT 'Leading-zero member SKU',
  \`email\` VARCHAR(128) NOT NULL UNIQUE COMMENT 'Login email address',
  \`tier\` ENUM('free','pro','enterprise') NOT NULL DEFAULT 'free' COMMENT 'Account tier',
  \`created_at\` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP COMMENT 'Signup timestamp',
  PRIMARY KEY (\`id\`)
) ENGINE=InnoDB COMMENT='Core user accounts';

CREATE TABLE \`orders\` (
  \`order_id\` BIGINT NOT NULL PRIMARY KEY COMMENT '18-digit order tracking ID',
  \`user_id\` BIGINT UNSIGNED NOT NULL COMMENT 'Buyer FK',
  \`amount_usd\` DECIMAL(10,2) NOT NULL DEFAULT 0.00 COMMENT 'Charged total',
  \`status\` VARCHAR(24) NOT NULL DEFAULT 'paid' COMMENT 'Payment state',
  KEY \`idx_orders_user\` (\`user_id\`),
  CONSTRAINT \`fk_orders_user\` FOREIGN KEY (\`user_id\`) REFERENCES \`users\` (\`id\`)
) ENGINE=InnoDB COMMENT='Customer purchase orders';

CREATE TABLE \`order_items\` (
  \`id\` BIGINT UNSIGNED NOT NULL AUTO_INCREMENT PRIMARY KEY,
  \`order_id\` BIGINT NOT NULL COMMENT 'Parent order FK',
  \`sku\` VARCHAR(32) NOT NULL DEFAULT '001240' COMMENT 'Product SKU preserving zeros',
  \`qty\` INT NOT NULL DEFAULT 1 COMMENT 'Quantity ordered',
  CONSTRAINT \`fk_items_order\` FOREIGN KEY (\`order_id\`) REFERENCES \`orders\` (\`order_id\`)
) ENGINE=InnoDB COMMENT='Order line items';`,
  postgres: `CREATE TABLE public.accounts (
  account_id UUID PRIMARY KEY,
  org_code VARCHAR(16) NOT NULL DEFAULT '009120',
  plan VARCHAR(20) NOT NULL DEFAULT 'growth',
  metadata JSONB,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE public.invoices (
  invoice_id BIGSERIAL PRIMARY KEY,
  account_id UUID NOT NULL REFERENCES public.accounts(account_id),
  total_cents INT NOT NULL,
  issued_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

COMMENT ON TABLE public.accounts IS 'SaaS tenant accounts';
COMMENT ON COLUMN public.accounts.org_code IS '6-digit zero-padded org identifier';
COMMENT ON TABLE public.invoices IS 'Monthly billing invoices';
CREATE UNIQUE INDEX uq_accounts_org ON public.accounts (org_code);
CREATE INDEX idx_invoices_account ON public.invoices (account_id);`,
  prisma: `/// SaaS workspace tenant
model Workspace {
  /// Primary identifier
  id        Int       @id @default(autoincrement())
  code      String    @unique /// Preserves leading zeros e.g. 004819
  name      String
  projects  Project[]
  @@map("workspaces")
}

/// Customer project inside a workspace
model Project {
  id          Int       @id @default(autoincrement())
  title       String
  budget      Float?    @default(0)
  workspaceId Int
  workspace   Workspace @relation(fields: [workspaceId], references: [id])
  @@index([workspaceId], name: "idx_project_ws")
  @@map("projects")
}`,
  dbml: `Table merchants {
  id int [pk, increment, note: 'Merchant ID']
  code varchar [unique, not null, default: '004819', note: 'Store code']
  country varchar [not null, default: 'US']
}

Table payouts {
  id bigint [pk, note: 'Payout reference']
  merchant_id int [not null, note: 'Owning merchant']
  amount_usd decimal [not null, default: 0.00]
  status varchar [not null, default: 'pending']
}

Ref: payouts.merchant_id > merchants.id`,
};

let state = loadState();
let parsed = null;
const $ = (id) => document.getElementById(id);

function loadState() {
  try { return { isPro: false, lastExportDate: "", usedToday: 0, licenseKey: "", ...JSON.parse(localStorage.getItem(KEY) || "{}") }; }
  catch { return { isPro: false, lastExportDate: "", usedToday: 0, licenseKey: "" }; }
}
function saveState(next) {
  state = next;
  try { localStorage.setItem(KEY, JSON.stringify(state)); } catch { /* ignore */ }
  renderQuota();
}
function toast(msg, err = false) {
  const el = $("appToast");
  el.textContent = msg;
  el.className = err ? "toast err" : "toast";
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, 4500);
}
function renderQuota() {
  const q = canExportOffice(state);
  const b = $("quotaBadge");
  if (q.isPro) {
    b.textContent = "PRO ACTIVE · Unlimited Tables & Exports";
    b.className = "quota-pill pro";
  } else {
    b.textContent = `Free today: ${q.remaining}/${FREE_DAILY_LIMIT} exports (max ${FREE_TABLE_LIMIT} tables) · Unlimited .md`;
    b.className = "quota-pill";
  }
  if (state.isPro && state.licenseKey) $("licenseStatus").textContent = `Pro active: ${state.licenseKey.slice(0, 8)}…`;
}
function refresh() {
  const list = $("tableList");
  list.replaceChildren();
  try {
    parsed = parseSchema($("schemaInput").value);
    const totalCols = parsed.tables.reduce((acc, t) => acc + t.columns.length, 0);
    $("schemaMeta").textContent = `${parsed.format} · ${parsed.tables.length} tables · ${totalCols} cols · ${parsed.indexes.length} idx · ${parsed.foreignKeys.length} FK`;
    parsed.tables.forEach((t) => {
      const card = document.createElement("div");
      card.className = "tbl-card";
      const head = document.createElement("div");
      head.className = "tbl-head";
      const nm = document.createElement("code");
      nm.textContent = t.name;
      const cnt = document.createElement("span");
      cnt.className = "cnt-badge";
      cnt.textContent = `${t.columns.length} cols`;
      head.append(nm, cnt);
      card.appendChild(head);
      if (t.comment) {
        const cm = document.createElement("div");
        cm.className = "tbl-cmt";
        cm.textContent = t.comment;
        card.appendChild(cm);
      }
      const cols = document.createElement("div");
      cols.className = "tbl-cols";
      cols.textContent = t.columns.map((c) => `${c.name}${c.primaryKey ? " (PK)" : c.foreignKey ? " (FK)" : ""}`).join(" · ");
      card.appendChild(cols);
      list.appendChild(card);
    });
  } catch (err) {
    parsed = null;
    $("schemaMeta").textContent = `Parse error: ${err.message}`;
  }
}
function dl(data, name, mime) {
  const url = URL.createObjectURL(new Blob([data], { type: mime }));
  const a = document.createElement("a");
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}
function safeName(s) {
  return String(s || "database_schema").replace(/[\\/:*?"<>|]+/g, "_").replace(/\s+/g, "_").slice(0, 56) || "database_schema";
}

function init() {
  $("schemaInput").value = SAMPLES.mysql;
  renderQuota();
  refresh();

  document.querySelectorAll("[data-sample]").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("[data-sample]").forEach((b) => b.classList.toggle("active", b === btn));
      $("schemaInput").value = SAMPLES[btn.dataset.sample];
      refresh();
    });
  });
  $("fileInput").addEventListener("change", async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    $("schemaInput").value = await f.text();
    refresh();
    toast(`Loaded ${f.name}`);
  });
  let t;
  $("schemaInput").addEventListener("input", () => { clearTimeout(t); t = setTimeout(refresh, 180); });

  $("btnDocx").addEventListener("click", () => {
    if (!parsed) { toast("Fix schema syntax first.", true); return; }
    const q = canExportOffice(state);
    if (!q.allowed) { $("unlockDetails").open = true; toast("Daily free limit reached. Unlock Pro Bundle ($24.90)!", true); return; }
    let tpl = $("tplSelect").value;
    if (tpl !== "academic" && !state.isPro) { tpl = "academic"; $("tplSelect").value = "academic"; $("unlockDetails").open = true; }
    const lim = state.isPro ? Infinity : FREE_TABLE_LIMIT;
    const conv = schemaToDocxConversation(parsed, parseMarkdownToBlocks, { maxTables: lim });
    dl(buildDocxBytes(conv, { template: tpl, includePrompts: false }), `${safeName(parsed.title)}_DataDictionary.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    if (!state.isPro) saveState(recordExportUsage(state));
    toast(`Downloaded editable Word Data Dictionary (.docx) — ${Math.min(parsed.tables.length, lim)}/${parsed.tables.length} tables!`);
  });
  $("btnXlsx").addEventListener("click", () => {
    if (!parsed) { toast("Fix schema syntax first.", true); return; }
    const q = canExportOffice(state);
    if (!q.allowed) { $("unlockDetails").open = true; toast("Daily free limit reached. Unlock Pro Bundle ($24.90)!", true); return; }
    const lim = state.isPro ? Infinity : FREE_TABLE_LIMIT;
    const sheets = schemaToSheets(parsed, { maxTables: lim });
    dl(buildXlsxBytes(sheets, { preserveLeadingZeros: true, parseNumbers: true, freezeHeader: true }), `${safeName(parsed.title)}_DataDictionary.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    if (!state.isPro) saveState(recordExportUsage(state));
    toast(`Downloaded 4-sheet Excel Data Dictionary (.xlsx)!`);
  });
  $("btnMd").addEventListener("click", () => {
    if (!parsed) { toast("Fix schema syntax first.", true); return; }
    dl(schemaToMarkdown(parsed), `${safeName(parsed.title)}_DataDictionary.md`, "text/markdown;charset=utf-8");
    toast("Downloaded Markdown + Mermaid ER Diagram (.md).");
  });
  $("btnEr").addEventListener("click", async () => {
    if (!parsed) { toast("Fix schema syntax first.", true); return; }
    const er = schemaToMermaidEr(parsed);
    try { await navigator.clipboard.writeText(er); toast("Copied Mermaid erDiagram to clipboard!"); }
    catch { dl(er + "\n", `${safeName(parsed.title)}.mmd`, "text/plain;charset=utf-8"); toast("Downloaded Mermaid ER (.mmd)."); }
  });
  $("activateBtn").addEventListener("click", async () => {
    $("licenseStatus").textContent = "Verifying with Creem…";
    const res = await activateLicenseKey($("licenseInput").value.trim(), fetch, "SchemaSnap Web");
    if (res.ok) {
      saveState({ ...state, isPro: true, licenseKey: res.licenseKey, instanceId: res.instanceId });
      $("licenseStatus").textContent = "Pro activated! Unlimited tables & exports unlocked.";
      toast("SchemaSnap Pro unlocked!");
    } else {
      $("licenseStatus").textContent = res.error;
      toast(res.error, true);
    }
  });
  ["buyBtn"].forEach((id) => { const el = $(id); if (el) el.href = STORE_CONFIG.checkoutUrl; });
}

init();

if (document.documentElement.lang === "zh-CN") {
  const m = {
    btnDocx: "下载 Word 数据库说明书 (.docx)",
    btnXlsx: "下载 4 表 Excel 数据字典 (.xlsx)",
    btnMd: "Markdown + ER (.md)",
    btnEr: "复制 Mermaid ER",
    buyBtn: "解锁全家桶 Pro — $24.90",
    activateBtn: "激活密钥",
  };
  for (const [id, txt] of Object.entries(m)) { const el = document.getElementById(id); if (el) el.textContent = txt; }
  const li = document.getElementById("licenseInput"); if (li) li.placeholder = "粘贴 Creem.io 全家桶激活码…";
  const sm = document.querySelector("#unlockDetails summary"); if (sm) sm.textContent = "已有 AgentPulse 全家桶激活码？点击此处直接激活";
  const qb = document.getElementById("quotaBadge");
  if (qb && !qb.classList.contains("pro")) qb.textContent = `今日免费额度: ${FREE_DAILY_LIMIT}/${FREE_DAILY_LIMIT} 次 Office 导出（≤${FREE_TABLE_LIMIT} 张表）· Markdown/ER 无限`;
}
