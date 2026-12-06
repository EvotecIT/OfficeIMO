import { OfficeIMOError } from "../core/errors.js";

export type InvalidCharacterPolicy = "strip" | "reject";

/** XML 1.0 characters; Unicode mode retains valid surrogate pairs. */
export function cleanXml(value: unknown, policy: InvalidCharacterPolicy = "strip"): string {
  if (policy !== "strip" && policy !== "reject") throw new TypeError("Invalid XML character policy.");
  const text = String(value), invalid = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/gu;
  if (policy === "reject" && invalid.test(text)) throw new OfficeIMOError("INVALID_XML", "Text contains XML 1.0-invalid characters.");
  return text.replace(invalid, "");
}
