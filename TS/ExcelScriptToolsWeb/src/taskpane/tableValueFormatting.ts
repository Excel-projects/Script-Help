export function toScriptCellValue(
  value: unknown,
  numberFormat: unknown
): string | number | boolean | Date | null {
  if (value === null || value === undefined || value === "") return null;
  if (typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number" && Number.isFinite(value)) {
    return isDateNumberFormat(numberFormat) ? excelSerialToDate(value) : value;
  }
  return String(value);
}

function isDateNumberFormat(numberFormat: unknown): boolean {
  if (typeof numberFormat !== "string") return false;
  const tokens = numberFormat.replace(/"(?:""|[^"])*"/g, "").replace(/\\.|_.|\*./g, "");
  const formatCodes = tokens.replace(/\[[^\]]*\]/g, "");
  return /[yd]/i.test(formatCodes) || (/[m]/i.test(formatCodes) && !/[hs]/i.test(formatCodes));
}

function excelSerialToDate(serial: number): Date {
  const adjustedSerial = serial < 60 ? serial + 1 : serial;
  return new Date(Date.UTC(1899, 11, 30) + adjustedSerial * 24 * 60 * 60 * 1000);
}
