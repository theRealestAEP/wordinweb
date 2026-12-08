/** A document that needs a password to open, opened without one or with a wrong one. */
export class PasswordError extends Error {
  constructor(readonly reason: "required" | "incorrect") {
    super(reason === "required" ? "password required: the document is encrypted" : "incorrect password");
    this.name = "PasswordError";
  }
}

/** A password as Office hashes it: UTF-16LE, no terminator. */
export function utf16le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) {
    out[i * 2] = text.charCodeAt(i) & 0xff;
    out[i * 2 + 1] = text.charCodeAt(i) >> 8;
  }
  return out;
}
