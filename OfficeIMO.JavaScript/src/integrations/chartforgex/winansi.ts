import { standardCode } from "../../pdf/font-support.js";

const replacements: ReadonlyMap<number, string> = new Map([[0x2212, "-"], [0x2010, "-"], [0x2011, "-"], [0x2012, "-"], [0x2009, " "], [0x200a, " "],
  [0x202f, " "], [0x2007, " "], [0x2002, " "], [0x2003, " "], [0x200b, ""], [0x200e, ""], [0x200f, ""], [0x2060, ""], [0xfeff, ""]]);

// Latin letters whose stroke or form has no canonical decomposition to a base letter.
const baseLetters: ReadonlyMap<number, string> = new Map([[0x141, "L"], [0x142, "l"], [0x110, "D"], [0x111, "d"], [0x126, "H"], [0x127, "h"],
  [0x131, "i"], [0x13f, "L"], [0x140, "l"], [0x166, "T"], [0x167, "t"], [0x180, "b"], [0x197, "I"], [0x1b5, "Z"], [0x1b6, "z"], [0x1e9e, "SS"]]);

/** A Latin letter outside WinAnsi without its diacritic, for example `Ł` → `L` and `ą` → `a`. */
function baseLetter(character: string): string | undefined {
  const base = baseLetters.get(character.codePointAt(0)!);
  if (base !== undefined) return base;
  if (!/\p{Script=Latin}/u.test(character)) return undefined;
  const stripped = character.normalize("NFD").replace(/\p{Mark}+/gu, "");
  return stripped && stripped !== character && [...stripped].every(part => standardCode(part.codePointAt(0)!) !== undefined) ? stripped : undefined;
}

/** Keep text within the standard PDF fonts' WinAnsi repertoire: typographic minus and spaces get their ASCII
 * equivalents, invisible marks are dropped, other Latin letters lose their diacritics and any other character becomes
 * `?`. Every changed letter or `?` is reported through `substituted`. */
export function winAnsiText(text: string, substituted: () => void): string {
  let result = "";
  // Canonically equivalent Latin spellings should keep the same WinAnsi accents.
  const composed = text.normalize("NFC").replace(/(\p{Script=Latin})\p{Mark}+/gu, (_sequence, letter: string) => {
    substituted();
    return letter;
  });
  for (const character of composed) {
    const scalar = character.codePointAt(0)!;
    if (scalar === 0xad) continue; // A soft hyphen is invisible on an unbroken line.
    if (standardCode(scalar) !== undefined) { result += character; continue; }
    if (scalar === 10 || scalar === 13 || scalar === 9) { result += character; continue; }
    const replacement = replacements.get(scalar);
    if (replacement !== undefined) { result += replacement; continue; }
    substituted();
    result += baseLetter(character) ?? "?";
  }
  return result;
}
