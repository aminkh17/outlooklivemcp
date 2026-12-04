/**
 * Appends the account's configured signature to an outgoing body.
 * Plain text gets the standard "\n\n" separator; HTML inserts before
 * </body> when the body is a full document.
 */
export function appendSignature(body: string, html: boolean, signature: string | undefined): string {
  if (!signature || signature.trim().length === 0) return body;

  if (!html) {
    return `${body.replace(/\s+$/, "")}\n\n${signature.trim()}`;
  }

  const lines = signature
    .trim()
    .split(/\r?\n/)
    .map((line) => escapeHtml(line))
    .join("<br>");
  const block = `<div style="margin-top:16px">${lines}</div>`;

  if (/<\/body>/i.test(body)) {
    return body.replace(/<\/body>/i, `${block}</body>`);
  }
  return `${body}<br>${block}`;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
