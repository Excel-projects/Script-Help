export type ScriptOption =
  | "dql-append"
  | "dql-append-locked"
  | "dql-create"
  | "dql-truncate-append"
  | "dql-update"
  | "dql-update-locked"
  | "tsql-create-table"
  | "tsql-insert-values"
  | "tsql-merge-values"
  | "tsql-select-values"
  | "tsql-select-union"
  | "tsql-update-values"
  | "plsql-create-table"
  | "plsql-insert-values"
  | "plsql-merge-values"
  | "plsql-select-values"
  | "plsql-select-union"
  | "plsql-update-values"
  | "markdown-table"
  | "html-table"
  | "xml-values"
  | "dax-data-table";

export type ScriptCellValue = string | number | boolean | Date | null;

export interface ScriptTableData {
  headers: string[];
  rows: Array<ScriptCellValue[]>;
}

const defaultTableAlias = "tbl";
const nullToken = "NULL";

export function isValidTableAlias(tableAlias: string): boolean {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(tableAlias);
}

export function generateScript(
  option: ScriptOption,
  table: ScriptTableData,
  tableAlias = defaultTableAlias
): string {
  if (!isValidTableAlias(tableAlias)) {
    throw new Error(
      "Table alias must start with a letter or underscore and contain only letters, numbers, and underscores."
    );
  }
  if (table.headers.length === 0) {
    throw new Error("The selected table has no columns.");
  }
  if (table.rows.length === 0) {
    throw new Error("The selected table has no data rows.");
  }

  switch (option) {
    case "dql-append":
      return generateDql(table, "append", tableAlias);
    case "dql-append-locked":
      return generateDql(table, "append-locked", tableAlias);
    case "dql-create":
      return generateDql(table, "create", tableAlias);
    case "dql-truncate-append":
      return generateDql(table, "truncate-append", tableAlias);
    case "dql-update":
      return generateDql(table, "update", tableAlias);
    case "dql-update-locked":
      return generateDql(table, "update-locked", tableAlias);
    case "tsql-create-table":
      return generateSql(table, "tsql", "create", tableAlias);
    case "tsql-insert-values":
      return generateSql(table, "tsql", "insert", tableAlias);
    case "tsql-merge-values":
      return generateSql(table, "tsql", "merge", tableAlias);
    case "tsql-select-values":
      return generateSql(table, "tsql", "select-values", tableAlias);
    case "tsql-select-union":
      return generateSql(table, "tsql", "select-union", tableAlias);
    case "tsql-update-values":
      return generateSql(table, "tsql", "update", tableAlias);
    case "plsql-create-table":
      return generateSql(table, "plsql", "create", tableAlias);
    case "plsql-insert-values":
      return generateSql(table, "plsql", "insert", tableAlias);
    case "plsql-merge-values":
      return generateSql(table, "plsql", "merge", tableAlias);
    case "plsql-select-values":
      return generateSql(table, "plsql", "select-values", tableAlias);
    case "plsql-select-union":
      return generateSql(table, "plsql", "select-union", tableAlias);
    case "plsql-update-values":
      return generateSql(table, "plsql", "update", tableAlias);
    case "markdown-table":
      return generateMarkdown(table);
    case "html-table":
      return generateHtml(table);
    case "xml-values":
      return generateXml(table);
    case "dax-data-table":
      return generateDax(table, tableAlias);
  }
}

type DqlMode =
  "append" | "append-locked" | "create" | "truncate-append" | "update" | "update-locked";
type SqlDialect = "tsql" | "plsql";
type SqlMode = "create" | "insert" | "merge" | "select-values" | "select-union" | "update";

function generateDql(table: ScriptTableData, mode: DqlMode, tableAlias: string): string {
  const statements = table.rows.map((row) => {
    const fields = table.headers.map((header, index) => ({ header, value: row[index] ?? null }));
    const whereFields = fields.filter(({ header }) => /^where\s+/i.test(header));
    const updateFields = fields.filter(({ header }) => !/^where\s+/i.test(header));
    const whereClause = whereFields.length
      ? whereFields
          .map(
            ({ header, value }) => `${header.replace(/^where\s+/i, "")} = ${formatDqlValue(value)}`
          )
          .join(" AND ")
      : "/* TODO: add a WHERE condition */";

    if (mode === "create") {
      const values = fields
        .map(({ header, value }) => `${header} = ${formatDqlValue(value)}`)
        .join("\n  ");
      return `CREATE ${tableAlias} objects\n  ${values};\nGO`;
    }

    const assignments = updateFields.map(({ header, value }) => {
      const verb =
        mode === "truncate-append"
          ? `TRUNCATE ${header}, APPEND`
          : mode.startsWith("append")
            ? "APPEND"
            : "";
      return `${verb ? `${verb} ` : ""}${header} = ${formatDqlValue(value)}`;
    });
    const update = `UPDATE ${tableAlias} objects ${assignments.join(" ")} WHERE ${whereClause}\nGO`;
    if (mode === "append-locked" || mode === "update-locked") {
      return [
        `UPDATE ${tableAlias}(all) objects SET r_immutable_flag = 0 WHERE ${whereClause}\nGO`,
        update,
        `UPDATE ${tableAlias}(all) objects SET r_immutable_flag = 1 WHERE ${whereClause}\nGO`,
      ].join("\n\n");
    }
    return update;
  });

  return statements.join("\n\n");
}

function generateSql(
  table: ScriptTableData,
  dialect: SqlDialect,
  mode: SqlMode,
  tableAlias: string
): string {
  const quoteIdentifier =
    dialect === "tsql"
      ? (value: string) => `[${value.replace(/]/g, "]]")}]`
      : (value: string) => `"${value.replace(/"/g, '""')}"`;
  const tableName = quoteIdentifier(tableAlias);
  const quotedTableAlias = quoteIdentifier(tableAlias);
  const columnNames = table.headers.map(quoteIdentifier);
  const rowValues = table.rows.map((row) => row.map(formatSqlValue));

  if (mode === "create") {
    const columns = table.headers.map(
      (header) =>
        `    ${quoteIdentifier(header)} ${dialect === "tsql" ? "VARCHAR(MAX) NULL" : "VARCHAR2(4000)"}`
    );
    const identity =
      dialect === "tsql"
        ? `    ${quoteIdentifier(`${tableAlias}_ID`)} INT PRIMARY KEY IDENTITY(1,1) NOT NULL`
        : `    ${quoteIdentifier(`${tableAlias}_ID`)} NUMBER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY NOT NULL`;
    return dialect === "tsql"
      ? `IF OBJECT_ID(N'${tableName}', N'U') IS NOT NULL DROP TABLE ${tableName};\nCREATE TABLE ${tableName} (\n${identity},\n${columns.join(",\n")}\n);\n\n${generateSql(table, dialect, "insert", tableAlias)}`
      : `BEGIN\n    EXECUTE IMMEDIATE 'DROP TABLE ${tableName}';\nEXCEPTION\n    WHEN OTHERS THEN\n        IF SQLCODE != -942 THEN RAISE; END IF;\nEND;\n/\nCREATE TABLE ${tableName} (\n${identity},\n${columns.join(",\n")}\n);\n\n${generateSql(table, dialect, "insert", tableAlias)}`;
  }

  if (mode === "insert") {
    return rowValues
      .map(
        (values) =>
          `INSERT INTO ${tableName} (${columnNames.join(", ")}) VALUES (${values.join(", ")});`
      )
      .join("\n");
  }

  if (mode === "select-values") {
    const rows = rowValues.map((values) => `    (${values.join(", ")})`).join(",\n");
    return dialect === "tsql"
      ? `SELECT ${quotedTableAlias}.*\nFROM (VALUES\n${rows}\n) AS ${quotedTableAlias} (${columnNames.join(", ")});`
      : `SELECT ${quotedTableAlias}.*\nFROM (\n${rowValues.map((values) => `    SELECT ${values.map((value, index) => `${value} AS ${columnNames[index]}`).join(", ")} FROM DUAL`).join("\n    UNION ALL\n")}\n) ${quotedTableAlias};`;
  }

  if (mode === "select-union") {
    const selectRows = rowValues.map(
      (values) =>
        `SELECT ${values.map((value, index) => `${value} AS ${columnNames[index]}`).join(", ")}${dialect === "plsql" ? " FROM DUAL" : ""}`
    );
    return selectRows.join("\nUNION\n") + ";";
  }

  if (mode === "update") {
    const statements = table.rows.map((row) => {
      const whereParts: string[] = [];
      const setParts: string[] = [];
      table.headers.forEach((header, index) => {
        const whereMatch = /^where\s+(.+)$/i.exec(header);
        if (whereMatch) {
          whereParts.push(
            `${quoteIdentifier(whereMatch[1])} = ${formatSqlValue(row[index] ?? null)}`
          );
        } else {
          setParts.push(`${quoteIdentifier(header)} = ${formatSqlValue(row[index] ?? null)}`);
        }
      });
      return `UPDATE ${tableName}\nSET ${setParts.join(",\n    ")}\nWHERE ${whereParts.length ? whereParts.join(" AND ") : "/* TODO: add a WHERE condition */"};`;
    });
    return statements.join("\n\n");
  }

  if (dialect === "tsql") {
    const values = rowValues.map((row) => `    (${row.join(", ")})`).join(",\n");
    return `MERGE ${tableName} AS T\nUSING (\n    SELECT * FROM (VALUES\n${values}\n    ) AS ${quotedTableAlias} (${columnNames.join(", ")})\n) AS S\nON /* TODO: set the match key */\nWHEN NOT MATCHED BY TARGET THEN\n    INSERT (${columnNames.join(", ")})\n    VALUES (${table.headers.map((header) => `S.${quoteIdentifier(header)}`).join(", ")})\nWHEN MATCHED THEN\n    UPDATE SET ${table.headers.map((header) => `T.${quoteIdentifier(header)} = S.${quoteIdentifier(header)}`).join(", ")};`;
  }

  const source = rowValues
    .map(
      (values) =>
        `    SELECT ${values.map((value, index) => `${value} AS ${columnNames[index]}`).join(", ")} FROM DUAL`
    )
    .join("\n    UNION ALL\n");
  return `MERGE INTO ${tableName} T\nUSING (\n${source}\n) S\nON (/* TODO: set the match key */)\nWHEN NOT MATCHED THEN\n    INSERT (${columnNames.join(", ")})\n    VALUES (${table.headers.map((header) => `S.${quoteIdentifier(header)}`).join(", ")})\nWHEN MATCHED THEN\n    UPDATE SET ${table.headers.map((header) => `T.${quoteIdentifier(header)} = S.${quoteIdentifier(header)}`).join(", ")};`;
}

function generateMarkdown(table: ScriptTableData): string {
  const escape = (value: ScriptCellValue) =>
    formatTextValue(value)
      .replace(/\|/g, "\\|")
      .replace(/[\r\n]+/g, " ");
  return [
    `| ${table.headers.map(escape).join(" | ")} |`,
    `| ${table.headers.map(() => "---").join(" | ")} |`,
    ...table.rows.map(
      (row) => `| ${table.headers.map((_, index) => escape(row[index] ?? null)).join(" | ")} |`
    ),
  ].join("\n");
}

function generateHtml(table: ScriptTableData): string {
  const escape = (value: ScriptCellValue) =>
    formatTextValue(value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  const headers = table.headers.map((header) => `    <th>${escape(header)}</th>`).join("\n");
  const rows = table.rows.map(
    (row) =>
      `  <tr>\n${table.headers.map((_, index) => `    <td>${escape(row[index] ?? null)}</td>`).join("\n")}\n  </tr>`
  );
  return [
    `<table>`,
    `  <thead>`,
    `  <tr>`,
    headers,
    `  </tr>`,
    `  </thead>`,
    `  <tbody>`,
    ...rows,
    `  </tbody>`,
    `</table>`,
  ].join("\n");
}

function generateXml(table: ScriptTableData): string {
  const tagName = (header: string) => {
    const normalized = header
      .trim()
      .replace(/[^\p{L}\p{N}_.-]+/gu, "_")
      .replace(/^[^\p{L}_]+/u, "_");
    return normalized || "column";
  };
  const escape = (value: ScriptCellValue) =>
    formatTextValue(value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  return table.rows
    .map(
      (row) =>
        `  <row>\n${table.headers.map((header, index) => `    <${tagName(header)}>${escape(row[index] ?? null)}</${tagName(header)}>`).join("\n")}\n  </row>`
    )
    .join("\n");
}

function generateDax(table: ScriptTableData, tableAlias: string): string {
  const types = table.headers.map((_, columnIndex) =>
    inferDaxType(table.rows.map((row) => row[columnIndex] ?? null))
  );
  const definitions = table.headers.map(
    (header, index) => `    "${header.replace(/"/g, '""')}", ${types[index]}`
  );
  const rows = table.rows.map(
    (row) =>
      `        { ${table.headers.map((_, index) => formatDaxValue(row[index] ?? null, types[index])).join(", ")} }`
  );
  return `${tableAlias} =\nDATATABLE (\n${definitions.join(",\n")},\n    {\n${rows.join(",\n")}\n    }\n)`;
}

function inferDaxType(
  values: ScriptCellValue[]
): "STRING" | "BOOLEAN" | "INTEGER" | "DOUBLE" | "DATETIME" {
  const nonBlank = values.filter((value) => value !== null && value !== "");
  if (nonBlank.length === 0 || nonBlank.some((value) => typeof value === "string")) return "STRING";
  if (nonBlank.every((value) => value instanceof Date)) return "DATETIME";
  if (nonBlank.some((value) => value instanceof Date)) return "STRING";
  if (nonBlank.every((value) => typeof value === "boolean")) return "BOOLEAN";
  if (nonBlank.every((value) => typeof value === "number" && Number.isInteger(value)))
    return "INTEGER";
  return "DOUBLE";
}

function formatDaxValue(value: ScriptCellValue, type: string): string {
  if (value === null || value === "") return "BLANK()";
  if (value instanceof Date) return `dt"${formatIsoDateTime(value, true)}"`;
  if (type === "STRING") return `"${String(value).replace(/"/g, '""')}"`;
  if (type === "BOOLEAN") return value ? "TRUE" : "FALSE";
  return String(value).replace(",", ".");
}

function formatDqlValue(value: ScriptCellValue): string {
  if (value === null || value === "") return nullToken.toLowerCase();
  if (typeof value === "number")
    return Number.isFinite(value) ? String(value) : nullToken.toLowerCase();
  if (typeof value === "boolean") return value ? "true" : "false";
  if (value instanceof Date) return `'${formatIsoDateTime(value)}'`;
  return `'${value.replace(/'/g, "''")}'`;
}

function formatSqlValue(value: ScriptCellValue): string {
  if (value === null || value === "") return nullToken;
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : nullToken;
  if (typeof value === "boolean") return value ? "1" : "0";
  if (value instanceof Date) return `'${formatIsoDateTime(value)}'`;
  return `'${value.replace(/'/g, "''")}'`;
}

function formatTextValue(value: ScriptCellValue): string {
  return value instanceof Date ? formatIsoDateTime(value) : String(value ?? "");
}

function formatIsoDateTime(value: Date, includeTime = false): string {
  const date = value.toISOString();
  if (!includeTime && date.endsWith("T00:00:00.000Z")) return date.slice(0, 10);
  return date.replace(/\.000Z$/, "").replace(/Z$/, "");
}
