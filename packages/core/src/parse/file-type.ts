import * as CFB from "cfb";

const startsWith = (data: Uint8Array, signature: number[]): boolean =>
  signature.every((byte, i) => data[i] === byte);

/** What to tell a person who opens a file that is not a .docx package, or
 * null when the bytes look like a zip. */
export function unsupportedFileMessage(data: Uint8Array): string | null {
  if (startsWith(data, [0x50, 0x4b])) return null; // "PK"
  if (startsWith(data, [0xd0, 0xcf, 0x11, 0xe0])) return compoundFileMessage(data);
  if (startsWith(data, [0x7b, 0x5c, 0x72, 0x74, 0x66])) { // "{\rtf"
    return "This is a Rich Text (.rtf) file. Save it as .docx in Word, then open it again.";
  }
  return "This file is not a Word .docx document.";
}

/** Word uses the same container for .doc files and for encrypted .docx files. */
function compoundFileMessage(data: Uint8Array): string {
  let names: string[] = [];
  try {
    names = CFB.read(data, { type: "array" }).FileIndex.map((entry) => entry.name);
  } catch {
    // A damaged container gets the general message below.
  }
  if (names.includes("EncryptedPackage")) {
    return "This document is password-protected. Remove the password in Word, then open it again.";
  }
  if (names.includes("WordDocument")) {
    return "This is an older Word (.doc) file. Save it as .docx in Word, then open it again.";
  }
  return "This file is not a Word .docx document.";
}
