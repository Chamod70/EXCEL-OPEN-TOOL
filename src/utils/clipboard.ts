/**
 * Write TSV/CSV text reliably to the system clipboard for instant Excel paste.
 */
export async function writeTextToClipboard(text: string): Promise<{ ok: boolean; error?: string }> {
  // Primary modern Clipboard API
  if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    try {
      await navigator.clipboard.writeText(text);
      return { ok: true };
    } catch {
      // Fall through to execCommand fallback
    }
  }

  // Fallback for HTTP / older contexts / transient activation nuances
  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.top = '-9999px';
    textarea.style.left = '-9999px';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    textarea.setSelectionRange(0, text.length);
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    if (ok) return { ok: true };
    return { ok: false, error: 'Browser blocked clipboard write' };
  } catch (err) {
    return {
      ok: false,
      error: err instanceof Error ? err.message : 'Clipboard copy failed',
    };
  }
}
