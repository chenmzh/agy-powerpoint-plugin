/**
 * Single-pass streaming-safe Markdown -> HTML renderer (shared by browser sidebar & tests).
 * Zero placeholder strings (no @@TOKEN@@ collision), handles unclosed fences & protects `*` inside inline code.
 */
export const escapeHtml = (str) =>
  String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");

function formatInline(text) {
  // Split around `inline code` spans so `*` / `**` inside code are never formatted as <em>/<strong>
  return String(text)
    .split(/(`[^`]+`)/g)
    .map((part) => {
      if (part.length >= 2 && part[0] === "`" && part[part.length - 1] === "`") {
        return `<code>${escapeHtml(part.slice(1, -1))}</code>`;
      }
      return escapeHtml(part)
        .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
        .replace(/\*([^*]+)\*/g, "<em>$1</em>");
    })
    .join("");
}

export function renderMarkdown(md) {
  const out = [];
  let inCode = false;
  let inList = false;
  let code = [];
  const flushList = () => {
    if (inList) {
      out.push("</ul>");
      inList = false;
    }
  };

  for (const line of String(md || "").replace(/\r\n?/g, "\n").split("\n")) {
    if (/^\s*```/.test(line)) {
      flushList();
      if (!inCode) {
        inCode = true;
        code = [];
      } else {
        out.push(`<pre><code>${escapeHtml(code.join("\n"))}</code></pre>`);
        inCode = false;
        code = [];
      }
      continue;
    }
    if (inCode) {
      code.push(line);
      continue;
    }
    const bullet = line.match(/^\s*[-*]\s+(.+)$/);
    if (bullet) {
      if (!inList) {
        out.push("<ul>");
        inList = true;
      }
      out.push(`<li>${formatInline(bullet[1])}</li>`);
      continue;
    }
    flushList();
    if (!line.trim()) continue;
    out.push(
      /^#{1,3}\s+/.test(line)
        ? `<p><strong>${formatInline(line.replace(/^#{1,3}\s+/, ""))}</strong></p>`
        : `<p>${formatInline(line)}</p>`
    );
  }
  flushList();
  if (inCode) out.push(`<pre><code>${escapeHtml(code.join("\n"))}</code></pre>`);
  return out.join("");
}
