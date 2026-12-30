/**
 * SchemaSnap — Zero-Dependency SQL DDL / Prisma / DBML Parser
 * Supported dialects:
 *   1. MySQL / MariaDB CREATE TABLE (comments, keys, unique keys, foreign keys, defaults, ENUM)
 *   2. PostgreSQL / SQLite CREATE TABLE (double quotes, COMMENT ON TABLE/COLUMN, CREATE INDEX, inline REFERENCES)
 *   3. Prisma schema.prisma (model, /// doc comments, @id, @unique, @default, @relation, @@map, @@index)
 *   4. DBML (Table {...}, [pk, unique, not null, default, note], Ref: a.b > c.d)
 *
 * Outputs:
 *   - Normalized schema object { format, title, tables, indexes, foreignKeys }
 *   - 4-sheet Excel Data Dictionary (Tables, Columns, Indexes, ForeignKeys)
 *   - Mermaid erDiagram block
 *   - Clean Markdown (.md) & Word (.docx) Database Design Specification
 */

function unquote(s) {
  const t = String(s || "").trim();
  if ((t.startsWith("`") && t.endsWith("`")) || (t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1).replace(/''/g, "'").replace(/\\'/g, "'");
  }
  return t;
}

function cleanIdent(raw) {
  const parts = String(raw || "").trim().split(".").map(unquote).filter(Boolean);
  return parts[parts.length - 1] || "";
}

function splitTopLevelCommas(body) {
  const out = [];
  let cur = "";
  let depth = 0;
  let inS = false, inD = false, inB = false;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i];
    const prev = body[i - 1];
    if (ch === "'" && !inD && !inB && prev !== "\\") inS = !inS;
    else if (ch === '"' && !inS && !inB && prev !== "\\") inD = !inD;
    else if (ch === "`" && !inS && !inD) inB = !inB;
    else if (!inS && !inD && !inB) {
      if (ch === "(") depth++;
      else if (ch === ")" && depth > 0) depth--;
      else if (ch === "," && depth === 0) {
        if (cur.trim()) out.push(cur.trim());
        cur = "";
        continue;
      }
    }
    cur += ch;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}

function extractBalancedBlock(text, openIdx, openCh = "(", closeCh = ")") {
  let depth = 0;
  let inS = false, inD = false, inB = false;
  for (let i = openIdx; i < text.length; i++) {
    const ch = text[i];
    const prev = text[i - 1];
    if (ch === "'" && !inD && !inB && prev !== "\\") inS = !inS;
    else if (ch === '"' && !inS && !inB && prev !== "\\") inD = !inD;
    else if (ch === "`" && !inS && !inD) inB = !inB;
    else if (!inS && !inD && !inB) {
      if (ch === openCh) depth++;
      else if (ch === closeCh) {
        depth--;
        if (depth === 0) return { content: text.slice(openIdx + 1, i), endIdx: i };
      }
    }
  }
  return null;
}

function stripSqlComments(raw) {
  return String(raw || "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/\/\*[\s\S]*?\*\//g, "");
}

function parseSqlDdl(rawText) {
  const text = stripSqlComments(rawText);
  const tables = [];
  const tableMap = new Map();
  const indexes = [];
  const foreignKeys = [];

  const createRe = /\bCREATE\s+(?:TEMP(?:ORARY)?\s+)?TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?([`"\w.]+)\s*\(/gi;
  let m;
  while ((m = createRe.exec(text)) !== null) {
    const tableName = cleanIdent(m[1]);
    const openIdx = text.indexOf("(", m.index);
    const blk = extractBalancedBlock(text, openIdx, "(", ")");
    if (!blk) continue;

    // Grab trailing table options up to ';' for MySQL COMMENT='...'
    const semiIdx = text.indexOf(";", blk.endIdx);
    const tail = text.slice(blk.endIdx + 1, semiIdx === -1 ? Math.min(blk.endIdx + 300, text.length) : semiIdx);
    const tblCommentMatch = tail.match(/\bCOMMENT\s*=?\s*'((?:\\'|''|[^'])*)'/i);
    const tableObj = {
      name: tableName,
      comment: tblCommentMatch ? unquote(`'${tblCommentMatch[1]}'`) : "",
      columns: [],
    };

    const items = splitTopLevelCommas(blk.content);
    for (const rawItem of items) {
      // Strip single-line comments inside item while remembering trailing comment as fallback doc
      let trailingNote = "";
      const cLine = rawItem.match(/(?:--|#)([^\n]*)$/);
      if (cLine) trailingNote = cLine[1].trim();
      const item = rawItem.replace(/^\s*(?:--|#).*$/gm, "").replace(/\s*(?:--|#)[^\n]*$/g, "").trim();
      if (!item) continue;

      // Table-level PRIMARY KEY
      const pkM = item.match(/^(?:CONSTRAINT\s+[`"\w]+\s+)?PRIMARY\s+KEY\s*\(([^)]+)\)/i);
      if (pkM) {
        const pkCols = pkM[1].split(",").map((c) => cleanIdent(c.replace(/\s+(ASC|DESC)\b/i, "")));
        pkCols.forEach((cn) => {
          const found = tableObj.columns.find((x) => x.name.toLowerCase() === cn.toLowerCase());
          if (found) found.primaryKey = true;
        });
        indexes.push({ table: tableName, name: "PRIMARY", unique: true, columns: pkCols.join(", ") });
        continue;
      }

      // Table-level FOREIGN KEY
      const fkM = item.match(/^(?:CONSTRAINT\s+([`"\w]+)\s+)?FOREIGN\s+KEY\s*\(([^)]+)\)\s*REFERENCES\s+([`"\w.]+)\s*\(([^)]+)\)/i);
      if (fkM) {
        const fkCols = fkM[2].split(",").map(cleanIdent);
        const refTbl = cleanIdent(fkM[3]);
        const refCols = fkM[4].split(",").map(cleanIdent);
        foreignKeys.push({
          name: fkM[1] ? cleanIdent(fkM[1]) : `fk_${tableName}_${fkCols.join("_")}`,
          fromTable: tableName,
          fromColumn: fkCols.join(", "),
          toTable: refTbl,
          toColumn: refCols.join(", "),
          relation: "many-to-one",
        });
        fkCols.forEach((cn) => {
          const found = tableObj.columns.find((x) => x.name.toLowerCase() === cn.toLowerCase());
          if (found) found.foreignKey = true;
        });
        continue;
      }

      // Table-level UNIQUE / KEY / INDEX
      const idxM = item.match(/^(?:CONSTRAINT\s+([`"\w]+)\s+)?(UNIQUE\s+)?(?:KEY|INDEX)?\s*([`"\w]+)?\s*\(([^)]+)\)/i);
      if (idxM && /^(?:CONSTRAINT|UNIQUE|KEY|INDEX|FULLTEXT|SPATIAL)\b/i.test(item)) {
        const isUnique = Boolean(idxM[2]);
        const idxName = idxM[1] ? cleanIdent(idxM[1]) : (idxM[3] ? cleanIdent(idxM[3]) : `${isUnique ? "uq" : "idx"}_${tableName}`);
        const cols = idxM[4].split(",").map((c) => cleanIdent(c.replace(/\([^)]*\)/g, "").replace(/\s+(ASC|DESC)\b/i, ""))).filter(Boolean);
        indexes.push({ table: tableName, name: idxName, unique: isUnique, columns: cols.join(", ") });
        if (isUnique && cols.length === 1) {
          const found = tableObj.columns.find((x) => x.name.toLowerCase() === cols[0].toLowerCase());
          if (found) found.unique = true;
        }
        continue;
      }

      if (/^CHECK\s*\(/i.test(item)) continue;

      // Column definition: <name> <type...> [constraints...]
      const colM = item.match(/^([`"\w]+)\s+([A-Za-z_][\w]*(?:\s*\([^)]*\))?(?:\s+(?:UNSIGNED|ZEROFILL|VARYING|PRECISION|WITH(?:OUT)?\s+TIME\s+ZONE))*)\s*([\s\S]*)$/i);
      if (!colM) continue;
      const colName = cleanIdent(colM[1]);
      const colType = colM[2].replace(/\s+/g, " ").trim();
      const rest = colM[3] || "";

      const isPk = /\bPRIMARY\s+KEY\b/i.test(rest);
      const isUnique = /\bUNIQUE\b/i.test(rest);
      const isAuto = /\b(?:AUTO_INCREMENT|AUTOINCREMENT)\b/i.test(rest) || /\b(?:BIG|SMALL)?SERIAL\b/i.test(colType);
      const notNull = isPk || /\bNOT\s+NULL\b/i.test(rest);

      let defVal = "";
      const defM = rest.match(/\bDEFAULT\s+('(?:\\'|''|[^'])*'|"[^"]*"|[^\s,]+)/i);
      if (defM) defVal = defM[1];

      let comment = "";
      const cM = rest.match(/\bCOMMENT\s+'((?:\\'|''|[^'])*)'/i);
      if (cM) comment = unquote(`'${cM[1]}'`);
      else if (trailingNote) comment = trailingNote;

      let isFk = false;
      const inlineRef = rest.match(/\bREFERENCES\s+([`"\w.]+)\s*\(([^)]+)\)/i);
      if (inlineRef) {
        isFk = true;
        foreignKeys.push({
          name: `fk_${tableName}_${colName}`,
          fromTable: tableName,
          fromColumn: colName,
          toTable: cleanIdent(inlineRef[1]),
          toColumn: cleanIdent(inlineRef[2]),
          relation: "many-to-one",
        });
      }

      tableObj.columns.push({
        name: colName,
        type: colType,
        nullable: !notNull,
        primaryKey: isPk,
        foreignKey: isFk,
        unique: isUnique,
        autoIncrement: isAuto,
        defaultValue: defVal,
        comment,
      });
    }

    if (tableObj.columns.length > 0) {
      tables.push(tableObj);
      tableMap.set(tableName.toLowerCase(), tableObj);
    }
  }

  // PostgreSQL COMMENT ON TABLE / COMMENT ON COLUMN
  const tblCmtRe = /\bCOMMENT\s+ON\s+TABLE\s+([`"\w.]+)\s+IS\s+'((?:\\'|''|[^'])*)'/gi;
  while ((m = tblCmtRe.exec(text)) !== null) {
    const t = tableMap.get(cleanIdent(m[1]).toLowerCase());
    if (t) t.comment = unquote(`'${m[2]}'`);
  }
  const colCmtRe = /\bCOMMENT\s+ON\s+COLUMN\s+([`"\w.]+)\.([`"\w]+)\s+IS\s+'((?:\\'|''|[^'])*)'/gi;
  while ((m = colCmtRe.exec(text)) !== null) {
    const t = tableMap.get(cleanIdent(m[1]).toLowerCase());
    if (t) {
      const col = t.columns.find((x) => x.name.toLowerCase() === cleanIdent(m[2]).toLowerCase());
      if (col) col.comment = unquote(`'${m[3]}'`);
    }
  }

  // Standalone CREATE [UNIQUE] INDEX
  const idxRe = /\bCREATE\s+(UNIQUE\s+)?INDEX\s+(?:IF\s+NOT\s+EXISTS\s+)?([`"\w]+)\s+ON\s+([`"\w.]+)\s*(?:USING\s+\w+\s*)?\(([^)]+)\)/gi;
  while ((m = idxRe.exec(text)) !== null) {
    indexes.push({
      table: cleanIdent(m[3]),
      name: cleanIdent(m[2]),
      unique: Boolean(m[1]),
      columns: m[4].split(",").map((c) => cleanIdent(c.replace(/\s+(ASC|DESC)\b/i, ""))).join(", "),
    });
  }

  const dialect = /\bCOMMENT\s+ON\b|\bJSONB\b|\bTIMESTAMPTZ\b|\bSERIAL\b/i.test(text)
    ? "PostgreSQL DDL"
    : /\bAUTOINCREMENT\b/i.test(text)
      ? "SQLite DDL"
      : "MySQL / SQL DDL";

  return {
    format: dialect,
    title: tables.length ? `${tables[0].name} Database Schema` : "Database Schema",
    tables,
    indexes,
    foreignKeys,
  };
}

function parsePrisma(rawText) {
  const lines = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
  const tables = [];
  const indexes = [];
  const foreignKeys = [];
  const pendingDocs = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i].trim();
    if (line.startsWith("///")) {
      pendingDocs.push(line.slice(3).trim());
      i++;
      continue;
    }
    const mm = line.match(/^model\s+(\w+)\s*\{/);
    if (!mm) {
      if (line && !line.startsWith("//")) pendingDocs.length = 0;
      i++;
      continue;
    }
    const modelName = mm[1];
    const tblComment = pendingDocs.splice(0).join(" ");
    const tbl = { name: modelName, comment: tblComment, columns: [] };
    i++;
    const colDocs = [];
    while (i < lines.length) {
      const fl = lines[i].trim();
      i++;
      if (fl === "}") break;
      if (!fl) { colDocs.length = 0; continue; }
      if (fl.startsWith("///")) { colDocs.push(fl.slice(3).trim()); continue; }
      if (fl.startsWith("//")) continue;

      const mapM = fl.match(/^@@map\("([^"]+)"\)/);
      if (mapM) { tbl.name = mapM[1]; continue; }
      const idxM = fl.match(/^@@(unique|index)\(\[([^\]]+)\](?:,\s*name:\s*"([^"]+)")?/);
      if (idxM) {
        const isUq = idxM[1] === "unique";
        const cols = idxM[2].split(",").map((c) => c.trim()).join(", ");
        indexes.push({ table: tbl.name, name: idxM[3] || `${isUq ? "uq" : "idx"}_${tbl.name}`, unique: isUq, columns: cols });
        continue;
      }
      if (fl.startsWith("@@")) continue;

      const fieldM = fl.match(/^(\w+)\s+([\w\[\]?]+)(.*)$/);
      if (!fieldM) { colDocs.length = 0; continue; }
      const fname = fieldM[1];
      const ftype = fieldM[2];
      const rest = fieldM[3] || "";
      const inlineDoc = rest.match(/\/\/(.*)$/);
      const doc = colDocs.splice(0).join(" ") || (inlineDoc ? inlineDoc[1].trim() : "");

      const relM = rest.match(/@relation\([^)]*fields:\s*\[([^\]]+)\][^)]*references:\s*\[([^\]]+)\]/);
      if (relM) {
        foreignKeys.push({
          name: `fk_${tbl.name}_${relM[1].trim()}`,
          fromTable: tbl.name,
          fromColumn: relM[1].trim(),
          toTable: ftype.replace(/[?\[\]]/g, ""),
          toColumn: relM[2].trim(),
          relation: "many-to-one",
        });
        continue;
      }
      // Skip virtual list relation fields like `posts Post[]`
      if (ftype.endsWith("[]")) continue;

      const isPk = /@id\b/.test(rest);
      const isUnique = /@unique\b/.test(rest);
      const isAuto = /@default\(autoincrement\(\)\)/.test(rest);
      const defM = rest.match(/@default\(([^)]+\)?)\)/);
      const cleanType = ftype.replace(/\?$/, "");
      const nullable = ftype.endsWith("?");

      tbl.columns.push({
        name: fname,
        type: cleanType,
        nullable,
        primaryKey: isPk,
        foreignKey: false,
        unique: isUnique,
        autoIncrement: isAuto,
        defaultValue: defM ? defM[1] : "",
        comment: doc,
      });
    }
    if (tbl.columns.length) tables.push(tbl);
  }

  // Mark FK columns on resolved tables
  for (const fk of foreignKeys) {
    const t = tables.find((x) => x.name.toLowerCase() === fk.fromTable.toLowerCase());
    if (t) {
      fk.fromColumn.split(",").forEach((cn) => {
        const c = t.columns.find((x) => x.name.toLowerCase() === cn.trim().toLowerCase());
        if (c) c.foreignKey = true;
      });
    }
  }

  return {
    format: "Prisma Schema",
    title: tables.length ? `${tables[0].name} Prisma Schema` : "Prisma Schema",
    tables,
    indexes,
    foreignKeys,
  };
}

function parseDbml(rawText) {
  const text = String(rawText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const tables = [];
  const indexes = [];
  const foreignKeys = [];

  const tblRe = /\bTable\s+([`"\w.]+)(?:\s+as\s+\w+)?\s*\{/gi;
  let m;
  while ((m = tblRe.exec(text)) !== null) {
    const tblName = cleanIdent(m[1]);
    const openIdx = text.indexOf("{", m.index);
    const blk = extractBalancedBlock(text, openIdx, "{", "}");
    if (!blk) continue;
    const tbl = { name: tblName, comment: "", columns: [] };
    for (const rawLine of blk.content.split("\n")) {
      const ln = rawLine.trim();
      if (!ln || ln.startsWith("//") || /^indexes\s*\{/i.test(ln) || ln === "}") continue;
      const noteOnly = ln.match(/^note:\s*'([^']*)'/i);
      if (noteOnly) { tbl.comment = noteOnly[1]; continue; }
      const cm = ln.match(/^([`"\w]+)\s+([^\s\[]+)(?:\s*\[([^\]]*)\])?/);
      if (!cm) continue;
      const attrs = cm[3] || "";
      const noteM = attrs.match(/note:\s*'([^']*)'/i);
      const defM = attrs.match(/default:\s*('[^']*'|[^,\]]+)/i);
      const refM = attrs.match(/ref:\s*([<>-]+)\s*([`"\w.]+)\.([`"\w]+)/i);
      if (refM) {
        foreignKeys.push({
          name: `fk_${tblName}_${cleanIdent(cm[1])}`,
          fromTable: tblName,
          fromColumn: cleanIdent(cm[1]),
          toTable: cleanIdent(refM[2]),
          toColumn: cleanIdent(refM[3]),
          relation: refM[1] === "-" ? "one-to-one" : "many-to-one",
        });
      }
      const isPk = /\bpk\b|\bprimary key\b/i.test(attrs);
      tbl.columns.push({
        name: cleanIdent(cm[1]),
        type: cm[2],
        nullable: !(isPk || /\bnot null\b/i.test(attrs)),
        primaryKey: isPk,
        foreignKey: Boolean(refM),
        unique: /\bunique\b/i.test(attrs),
        autoIncrement: /\bincrement\b/i.test(attrs),
        defaultValue: defM ? defM[1].trim() : "",
        comment: noteM ? noteM[1] : "",
      });
    }
    if (tbl.columns.length) tables.push(tbl);
  }

  const refRe = /\bRef\s*(?:\w+\s*)?:\s*([`"\w.]+)\.([`"\w]+)\s*([<>-]+)\s*([`"\w.]+)\.([`"\w]+)/gi;
  while ((m = refRe.exec(text)) !== null) {
    foreignKeys.push({
      name: `fk_${cleanIdent(m[1])}_${cleanIdent(m[2])}`,
      fromTable: cleanIdent(m[1]),
      fromColumn: cleanIdent(m[2]),
      toTable: cleanIdent(m[4]),
      toColumn: cleanIdent(m[5]),
      relation: m[3] === "-" ? "one-to-one" : "many-to-one",
    });
  }

  return {
    format: "DBML",
    title: tables.length ? `${tables[0].name} DBML Schema` : "DBML Schema",
    tables,
    indexes,
    foreignKeys,
  };
}

export function parseSchema(rawText = "") {
  const txt = String(rawText || "").trim();
  if (!txt) throw new Error("Paste SQL DDL (MySQL / PostgreSQL / SQLite), Prisma schema, or DBML first.");

  let res;
  if (/^\s*model\s+\w+\s*\{/m.test(txt)) res = parsePrisma(txt);
  else if (/^\s*Table\s+[`"\w.]+\s*(?:as\s+\w+\s*)?\{/im.test(txt)) res = parseDbml(txt);
  else res = parseSqlDdl(txt);

  if (!res.tables.length) {
    throw new Error("No tables/models detected. Supported: CREATE TABLE SQL DDL, Prisma schema.prisma, DBML Table definitions.");
  }
  return res;
}

export function schemaToMermaidEr(schema, { maxTables = Infinity } = {}) {
  const tbls = (schema.tables || []).slice(0, maxTables);
  const allowed = new Set(tbls.map((t) => t.name.toLowerCase()));
  const lines = ["erDiagram"];
  for (const t of tbls) {
    lines.push(`  ${t.name} {`);
    for (const c of t.columns) {
      const safeType = c.type.replace(/[^A-Za-z0-9_]/g, "_") || "string";
      const tag = c.primaryKey ? " PK" : c.foreignKey ? " FK" : c.unique ? " UK" : "";
      lines.push(`    ${safeType} ${c.name}${tag}`);
    }
    lines.push("  }");
  }
  for (const fk of schema.foreignKeys || []) {
    if (allowed.has(fk.fromTable.toLowerCase()) && allowed.has(fk.toTable.toLowerCase())) {
      lines.push(`  ${fk.toTable} ||--o{ ${fk.fromTable} : "${fk.fromColumn}"`);
    }
  }
  return lines.join("\n");
}

export function schemaToSheets(schema, { maxTables = Infinity } = {}) {
  const tbls = (schema.tables || []).slice(0, maxTables);
  const allowed = new Set(tbls.map((t) => t.name.toLowerCase()));

  const tableRows = [
    ["Table", "Columns", "Primary Key", "Comment / Description"],
    ...tbls.map((t) => [
      t.name,
      t.columns.length,
      t.columns.filter((c) => c.primaryKey).map((c) => c.name).join(", ") || "-",
      t.comment || "",
    ]),
  ];

  const colRows = [
    ["Table", "Column", "Data Type", "Nullable", "Key", "Auto Inc", "Default", "Comment / Description"],
  ];
  for (const t of tbls) {
    for (const c of t.columns) {
      const keys = [c.primaryKey ? "PK" : "", c.foreignKey ? "FK" : "", c.unique ? "UK" : ""].filter(Boolean).join("/") || "-";
      colRows.push([
        t.name,
        c.name,
        c.type,
        c.nullable ? "YES" : "NO",
        keys,
        c.autoIncrement ? "YES" : "NO",
        c.defaultValue || "",
        c.comment || "",
      ]);
    }
  }

  const idxRows = [
    ["Table", "Index Name", "Unique", "Columns"],
    ...(schema.indexes || [])
      .filter((ix) => allowed.has(ix.table.toLowerCase()))
      .map((ix) => [ix.table, ix.name, ix.unique ? "YES" : "NO", ix.columns]),
  ];

  const fkRows = [
    ["Constraint", "From Table", "From Column", "To Table", "To Column", "Relation"],
    ...(schema.foreignKeys || [])
      .filter((fk) => allowed.has(fk.fromTable.toLowerCase()) || allowed.has(fk.toTable.toLowerCase()))
      .map((fk) => [fk.name, fk.fromTable, fk.fromColumn, fk.toTable, fk.toColumn, fk.relation]),
  ];

  return [
    { name: "Tables", rows: tableRows },
    { name: "Columns", rows: colRows },
    { name: "Indexes", rows: idxRows },
    { name: "ForeignKeys", rows: fkRows },
  ];
}

export function schemaToMarkdown(schema, { maxTables = Infinity } = {}) {
  const tbls = (schema.tables || []).slice(0, maxTables);
  const allowed = new Set(tbls.map((t) => t.name.toLowerCase()));
  const lines = [
    `# ${schema.title}`,
    "",
    `> Source Format: ${schema.format} | Tables: ${tbls.length} | Foreign Keys: ${(schema.foreignKeys || []).filter((f) => allowed.has(f.fromTable.toLowerCase())).length}`,
    "",
    "## Table Overview",
    "",
    "| Table | Columns | Primary Key | Description |",
    "| --- | --- | --- | --- |",
  ];
  for (const t of tbls) {
    const pk = t.columns.filter((c) => c.primaryKey).map((c) => c.name).join(", ") || "-";
    lines.push(`| \`${t.name}\` | ${t.columns.length} | ${pk} | ${(t.comment || "-").replace(/\|/g, "/")} |`);
  }
  lines.push("", "## Data Dictionary", "");
  for (const t of tbls) {
    lines.push(`### Table: \`${t.name}\``, "");
    if (t.comment) lines.push(t.comment, "");
    lines.push("| Column | Type | Nullable | Key | Default | Description |", "| --- | --- | --- | --- | --- | --- |");
    for (const c of t.columns) {
      const keys = [c.primaryKey ? "PK" : "", c.foreignKey ? "FK" : "", c.unique ? "UK" : ""].filter(Boolean).join("/") || "-";
      lines.push(`| \`${c.name}\` | \`${c.type}\` | ${c.nullable ? "YES" : "NO"} | ${keys} | ${c.defaultValue || "-"} | ${(c.comment || "-").replace(/\|/g, "/")} |`);
    }
    lines.push("");
  }
  lines.push("## Entity-Relationship Diagram (Mermaid)", "", "```mermaid", schemaToMermaidEr(schema, { maxTables }), "```", "");
  return lines.join("\n").trim() + "\n";
}

export function schemaToDocxConversation(schema, parseMarkdownToBlocks, options = {}) {
  const md = schemaToMarkdown(schema, options);
  const blocks = parseMarkdownToBlocks(md);
  return {
    title: `${schema.title} — Data Dictionary`,
    platform: `${schema.format} · SchemaSnap`,
    messages: [{ id: "schema1", role: "assistant", blocks }],
  };
}
