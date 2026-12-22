import { useState } from "react";

/**
 * Word's Password dialog for a password-encrypted document: the document
 * opens only with its password. Shown in place of the pages until it does.
 */
export function PasswordPrompt({ incorrect, onSubmit }: { incorrect: boolean; onSubmit: (password: string) => void }) {
  const [value, setValue] = useState("");
  return (
    <form
      role="dialog"
      aria-label="Password"
      data-dxw-password-prompt=""
      onSubmit={(event) => {
        event.preventDefault();
        onSubmit(value);
        setValue("");
      }}
      style={{
        margin: "48px auto", maxWidth: 340, padding: 18, display: "grid", gap: 10, boxSizing: "border-box",
        fontFamily: "system-ui", fontSize: 13, color: "var(--dxw-toolbar-fg, #3c4043)",
        background: "var(--dxw-popover-bg, #fff)", border: "1px solid var(--dxw-toolbar-border, #dadce0)",
        borderRadius: 12, boxShadow: "var(--dxw-popover-shadow, 0 4px 16px rgba(0,0,0,.15))",
      }}
    >
      <strong style={{ fontSize: 14 }}>This document is password-protected</strong>
      <label style={{ display: "grid", gap: 6 }}>
        <span>Enter the password to open it.</span>
        <input
          type="password"
          aria-label="Password"
          autoComplete="current-password"
          autoFocus
          value={value}
          onChange={(event) => setValue(event.target.value)}
          style={{ padding: "6px 8px", fontSize: 13, border: "1px solid var(--dxw-toolbar-border, #dadce0)", borderRadius: 6 }}
        />
      </label>
      {incorrect && (
        <span role="alert" style={{ color: "#b00020" }}>
          The password is incorrect. Passwords are case-sensitive.
        </span>
      )}
      <button
        type="submit"
        style={{
          justifySelf: "end", padding: "6px 16px", border: 0, borderRadius: 16, cursor: "pointer",
          background: "var(--dxw-accent, #1a73e8)", color: "var(--dxw-accent-fg, #fff)", fontSize: 13,
        }}
      >
        Open
      </button>
    </form>
  );
}
