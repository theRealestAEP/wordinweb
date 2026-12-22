import { describe, expect, it } from "vitest";
import { readLanguage } from "../src/language.js";

describe("readLanguage", () => {
  it("reads a language tag, written with hyphens or underscores", () => {
    expect(readLanguage("ar-SA")?.toString()).toBe("ar-SA");
    expect(readLanguage("he_IL")?.toString()).toBe("he-IL");
    expect(readLanguage("en_US")?.toString()).toBe("en-US");
  });

  it("reads a Windows language id of a complex-script language by its primary language", () => {
    expect(readLanguage("0401")?.toString()).toBe("ar");
    expect(readLanguage("0c01")?.toString()).toBe("ar");
    expect(readLanguage("040D")?.toString()).toBe("he");
    expect(readLanguage("041E")?.toString()).toBe("th");
  });

  it("names no language for x-none, another language id or a value that is no tag", () => {
    for (const value of ["x-none", "0409", "", "ar-SÄ", undefined]) expect(readLanguage(value)).toBeUndefined();
  });
});
