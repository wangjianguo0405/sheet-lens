import React from "react";
import ReactDOM from "react-dom/client";
import App from "./App";
import { readerLocale, shortDatePattern, tellReaderLocale, tellShortDate } from "@/lib/data/excel";
import "@/lib/ui/i18n";
import "./index.css";

// Before any workbook: the built-in short-date formats are drawn in the
// reader's own pattern, and the locale-dependent built-in ids are read through
// the reader's language — the parser is told both once. See `shortDatePattern`
// and `readerLocale`.
void tellShortDate(shortDatePattern()).catch(() => {
  // A parser that could not be told keeps its own default, which is the
  // American pattern every version before this call drew.
});
void tellReaderLocale(readerLocale()).catch(() => {
  // A parser that could not be told keeps the Japanese readings.
});

// The webview's own right-click menu — Back, Reload, Print — belongs to a
// browser, not to a document viewer: every menu the app shows is its own, and
// a surface without one should show nothing. Text fields keep theirs, since
// that is where cut, copy and paste live.
document.addEventListener("contextmenu", (event) => {
  const target = event.target instanceof Element ? event.target : null;
  if (target?.closest("input, textarea, [contenteditable='true']")) return;
  event.preventDefault();
});

ReactDOM.createRoot(document.getElementById("root") as HTMLElement).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
);
