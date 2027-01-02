import assert from "node:assert/strict";
import test from "node:test";
import { toScriptCellValue } from "../src/taskpane/tableValueFormatting.ts";

test("converts Excel date serials using UTC dates and preserves fractional time", () => {
  assert.equal(toScriptCellValue(1, "dd-mmm-yyyy").toISOString(), "1900-01-01T00:00:00.000Z");
  assert.equal(
    toScriptCellValue(45000.5, "yyyy-mm-dd h:mm").toISOString(),
    "2023-03-15T12:00:00.000Z"
  );
});

test("does not treat ordinary numbers, times, or quoted date text as dates", () => {
  assert.equal(toScriptCellValue(42, "General"), 42);
  assert.equal(toScriptCellValue(0.5, "h:mm:ss"), 0.5);
  assert.equal(toScriptCellValue(3, '0 "days"'), 3);
});

test("recognizes date formats with literals and color codes", () => {
  const date = toScriptCellValue(45000, '[Red]dd-mmm-yyyy "year"');
  assert.ok(date instanceof Date);
  assert.equal(date.toISOString(), "2023-03-15T00:00:00.000Z");
});

test("normalizes blank values and preserves supported scalar values", () => {
  assert.equal(toScriptCellValue(null, "General"), null);
  assert.equal(toScriptCellValue(undefined, "General"), null);
  assert.equal(toScriptCellValue("", "General"), null);
  assert.equal(toScriptCellValue("text", "General"), "text");
  assert.equal(toScriptCellValue(true, "General"), true);
});
