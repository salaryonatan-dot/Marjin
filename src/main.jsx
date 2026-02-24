import React from "react";
import ReactDOM from "react-dom/client";
import App from "./App";

// ── Marjin Storage Shim ───────────────────────────────────────────────────────
// Wraps localStorage so App.jsx runs without changes
window.storage = {
  get: async (key, shared) => {
    try {
      const val = localStorage.getItem((shared ? "shared:" : "user:") + key);
      if (val === null) throw new Error("not found");
      return { key, value: val, shared: !!shared };
    } catch {
      throw new Error("not found");
    }
  },
  set: async (key, value, shared) => {
    try {
      localStorage.setItem((shared ? "shared:" : "user:") + key, value);
      return { key, value, shared: !!shared };
    } catch {
      return null;
    }
  },
  delete: async (key, shared) => {
    localStorage.removeItem((shared ? "shared:" : "user:") + key);
    return { key, deleted: true, shared: !!shared };
  },
  list: async (prefix, shared) => {
    const pfx = (shared ? "shared:" : "user:") + (prefix || "");
    const keys = Object.keys(localStorage)
      .filter(k => k.startsWith(pfx))
      .map(k => k.replace(/^(shared:|user:)/, ""));
    return { keys, prefix, shared: !!shared };
  },
};

ReactDOM.createRoot(document.getElementById("root")).render(<App />);
