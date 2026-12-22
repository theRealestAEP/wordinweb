const startsWith = (data: Uint8Array, signature: number[]): boolean =>
  signature.every((byte, i) => data[i] === byte);

/** What to tell a person who opens a file that is not a .docx package, or
 * null when the bytes look like a zip. */
export function unsupportedFileMessage(data: Uint8Array): string | null {
  if (startsWith(data, [0x50, 0x4b])) return null; // "PK"
  if (startsWith(data, [0x7b, 0x5c, 0x72, 0x74, 0x66])) { // "{\rtf"
    return "This is a Rich Text (.rtf) file. Save it as .docx in Word, then open it again.";
  }
  return "This file is not a Word document.";
}
