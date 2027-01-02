import assert from "node:assert/strict";
import test from "node:test";
import { generateScript } from "../src/taskpane/scriptGenerators.ts";

const table = {
  headers: ["id", "name"],
  rows: [
    [1, "O'Reilly"],
    [2, null],
  ],
};

test("generates DQL variants with the requested alias and values", () => {
  assert.match(
    generateScript("dql-append", table, "records"),
    /UPDATE records objects APPEND id = 1/
  );
  assert.match(
    generateScript("dql-append-locked", table, "records"),
    /records\(all\) objects SET r_immutable_flag = 0/
  );
  assert.match(generateScript("dql-create", table, "records"), /CREATE records objects/);
  assert.match(generateScript("dql-truncate-append", table, "records"), /TRUNCATE id, APPEND/);
  assert.match(generateScript("dql-update", table, "records"), /UPDATE records objects id = 1/);
  assert.match(generateScript("dql-update-locked", table, "records"), /r_immutable_flag = 1/);
  assert.match(generateScript("dql-append", table), /UPDATE tbl objects/);
  assert.match(generateScript("dql-append", table), /name = 'O''Reilly'/);
  assert.match(generateScript("dql-append", table), /name = null/);
});

test("generates T-SQL variants with quoted identifiers and recursive aliases", () => {
  const create = generateScript("tsql-create-table", table, "select");
  assert.match(create, /CREATE TABLE \[select\]/);
  assert.match(create, /\[select_ID\]/);
  assert.match(create, /INSERT INTO \[select\]/);
  assert.match(generateScript("tsql-insert-values", table, "records"), /INSERT INTO \[records\]/);
  assert.match(generateScript("tsql-merge-values", table, "records"), /AS \[records\]/);
  assert.match(generateScript("tsql-select-values", table, "select"), /SELECT \[select\]\.[*]/);
  assert.match(generateScript("tsql-select-union", table), /UNION/);
  assert.match(
    generateScript("tsql-update-values", { headers: ["where id", "name"], rows: [[1, "A"]] }),
    /WHERE \[id\] = 1/
  );
});

test("generates PL/SQL variants with quoted identifiers and aliases", () => {
  const create = generateScript("plsql-create-table", table, "records");
  assert.match(create, /CREATE TABLE "records"/);
  assert.match(create, /"records_ID"/);
  assert.match(create, /INSERT INTO "records"/);
  assert.match(generateScript("plsql-insert-values", table, "records"), /INSERT INTO "records"/);
  assert.match(generateScript("plsql-merge-values", table, "records"), /MERGE INTO "records"/);
  assert.match(generateScript("plsql-select-values", table, "select"), /SELECT "select"\.[*]/);
  assert.match(generateScript("plsql-select-union", table), /FROM DUAL/);
  assert.match(
    generateScript("plsql-update-values", { headers: ["where id", "name"], rows: [[1, "A"]] }),
    /WHERE "id" = 1/
  );
});

test("formats SQL values including escaped strings, dates, booleans, nulls, and numbers", () => {
  const values = {
    headers: ["text", "date", "flag", "empty", "amount"],
    rows: [["O'Reilly", new Date("2027-01-02T03:04:05.000Z"), true, null, 12.5]],
  };
  const script = generateScript("tsql-insert-values", values);
  assert.match(script, /'O''Reilly'/);
  assert.match(script, /'2027-01-02T03:04:05'/);
  assert.match(script, /, 1, NULL, 12\.5\)/);
});

test("escapes generated Markdown, HTML, and XML output", () => {
  const escaped = { headers: ["bad name"], rows: [["<tag>&|\nnext"]] };
  assert.match(generateScript("markdown-table", escaped), /\\\|/);
  assert.match(generateScript("markdown-table", escaped), /<tag>&/);
  assert.match(generateScript("html-table", escaped), /&lt;tag&gt;&amp;\|\nnext/);
  assert.match(
    generateScript("xml-values", escaped),
    /<bad_name>&lt;tag&gt;&amp;\|\nnext<\/bad_name>/
  );
});

test("generates DAX type and date literals", () => {
  const script = generateScript(
    "dax-data-table",
    {
      headers: ["when", "count", "active"],
      rows: [[new Date("2027-01-02T03:04:05.000Z"), 3, true]],
    },
    "events"
  );
  assert.match(script, /^events =/);
  assert.match(script, /"when", DATETIME/);
  assert.match(script, /dt"2027-01-02T03:04:05"/);
  assert.match(script, /"count", INTEGER/);
  assert.match(script, /"active", BOOLEAN/);
});

test("rejects invalid aliases and empty tables", () => {
  for (const alias of ["", "has space", "x; DROP TABLE users", "x] --", "x' OR 1=1--"]) {
    assert.throws(
      () => generateScript("tsql-insert-values", table, alias),
      /Table alias must start/
    );
  }
  assert.throws(
    () => generateScript("tsql-insert-values", { headers: [], rows: [[1]] }),
    /no columns/
  );
  assert.throws(
    () => generateScript("tsql-insert-values", { headers: ["id"], rows: [] }),
    /no data rows/
  );
});
