/**
 * Writes text to the system clipboard.
 *
 * The async clipboard API needs a permission the Tauri webview does not always
 * grant, so this falls back to the old selection-based command, which works
 * without one.
 */
export async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    // The fallback has to move the focus onto its scratch textarea — that is what
    // makes `execCommand` copy at all — so removing the textarea afterwards
    // leaves the focus on the body. Everything the app binds to the sheet then
    // stops answering until something is clicked, which reads as the shortcut
    // that just ran being the last one that works. Focus goes back where it was.
    const previous = document.activeElement as HTMLElement | null;
    try {
      const area = document.createElement("textarea");
      area.value = text;
      area.setAttribute("readonly", "");
      area.style.position = "fixed";
      area.style.top = "-1000px";
      document.body.appendChild(area);
      area.select();
      const copied = document.execCommand("copy");
      document.body.removeChild(area);
      return copied;
    } catch {
      return false;
    } finally {
      if (previous?.isConnected) previous.focus({ preventScroll: true });
    }
  }
}

/**
 * Writes text and HTML to the system clipboard.
 *
 * The HTML flavor is what lets a paste into Excel carry the cells' formatting,
 * and the legacy `copy` event is the one place both flavors can be set exactly
 * and without a permission — the async API is text-only. The scratch selection
 * exists just to make `execCommand` fire; the handler replaces what it holds.
 * When even that is refused, the copy falls back to the plain text.
 */
export async function copyRich(text: string, html: string): Promise<boolean> {
  const previous = document.activeElement as HTMLElement | null;
  const onCopy = (event: ClipboardEvent) => {
    if (!event.clipboardData) return;
    event.preventDefault();
    event.clipboardData.setData("text/plain", text);
    event.clipboardData.setData("text/html", html);
  };
  document.addEventListener("copy", onCopy);
  const area = document.createElement("textarea");
  try {
    area.value = text;
    area.setAttribute("readonly", "");
    area.style.position = "fixed";
    area.style.top = "-1000px";
    document.body.appendChild(area);
    area.select();
    if (document.execCommand("copy")) return true;
  } catch {
    // Fall through to the async API, which is text-only.
  } finally {
    area.remove();
    document.removeEventListener("copy", onCopy);
    if (previous?.isConnected) previous.focus({ preventScroll: true });
  }
  return copyText(text);
}
