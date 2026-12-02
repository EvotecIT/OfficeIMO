/** SpreadsheetML escapes are decoded once. An escaped underscore keeps the following escape literal. */
export function decodeSpreadsheetText(text: string): string {
  return text.replace(/_x([0-9a-f]{4})_/gi, (_, code: string) => String.fromCharCode(parseInt(code, 16)));
}
