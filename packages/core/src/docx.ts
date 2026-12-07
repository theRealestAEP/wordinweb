import { DocxDocument as DocxOnlyDocument, type FromFilesOptions } from "./docx-document.js";
import { Package, holdXmlCounts, mainDocumentPart } from "./zip.js";
import { normalizeStrictPackage } from "./strict.js";
import { docPackageFiles } from "./doc/hooks.js";
import { isEncryptedDoc, isOleFile } from "./doc/streams.js";
import { isOldWordFile, oldWordPackageFiles } from "./oldword/hooks.js";
import { decryptPackage, encryptPackage, isEncryptedPackage } from "./encryption.js";
import { PasswordError } from "./password.js";

export type { DocumentProtection, EditRestriction, FromFilesOptions, NotePart, ProtectionElement } from "./docx-document.js";

export interface LoadOptions {
  /** The password of a password-encrypted .docx or .doc. Without it, such a
   * file throws PasswordError("required"); with a wrong one, PasswordError("incorrect"). */
  password?: string;
}

/** Word documents, including binary .doc and the oldest Word formats. */
export class DocxDocument extends DocxOnlyDocument {
  /**
   * The password the file was opened with, or that Encrypt with Password
   * set; undefined for a document without one. save() ignores it, since
   * collaboration and autosave keep the plain package: saveFile() encrypts.
   */
  password: string | undefined;

  private constructor(pkg: Package, options: FromFilesOptions = {}) {
    super(pkg, options);
  }

  static override load(data: ArrayBuffer | Uint8Array, options: LoadOptions = {}): DocxDocument {
    let bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    const encrypted = isEncryptedPackage(bytes);
    if (encrypted) {
      if (options.password === undefined) throw new PasswordError("required");
      bytes = decryptPackage(bytes, options.password);
    }
    const pkg = isOleFile(bytes) ? Package.fromFiles(docPackageFiles(bytes, undefined, options.password)) : isOldWordFile(bytes) ? Package.fromFiles(oldWordPackageFiles(bytes)) : Package.from(bytes);
    normalizeStrictPackage(pkg.raw());
    holdXmlCounts(pkg.raw(), mainDocumentPart(pkg.binary("_rels/.rels")));
    const doc = new DocxDocument(pkg);
    if (encrypted || (options.password !== undefined && isEncryptedDoc(bytes))) doc.password = options.password;
    return doc;
  }

  static override fromFiles(files: Record<string, Uint8Array>, options: FromFilesOptions = {}): DocxDocument {
    return new DocxDocument(Package.fromFiles(files), options);
  }

  override clone(): DocxDocument {
    return new DocxDocument(Package.fromFiles(this.saveFiles()));
  }

  /** The .docx to write to a file: save(), encrypted as Word encrypts it when the document has a password. */
  saveFile(): Uint8Array {
    const zip = this.save();
    return this.password === undefined ? zip : encryptPackage(zip, this.password);
  }
}
