// #popclip
// name: Strikethrough
// icon: symbol:strikethrough
// language: javascript
// requirements: [paste]
// captureHtml: true
const text = popclip.input.text;
const mark = "\u0336";
const url = popclip.context.browserUrl || "";
const app = popclip.context.appIdentifier || "";

// Apps where Cmd+Shift+X is the built-in strikethrough toggle
const shortcutSites = ["docs.google.com/document", "mail.google.com"];
const shortcutApps = ["com.microsoft.Word", "com.tinyspeck.slackmacgap"];
const useShortcut =
  shortcutSites.some((s) => url.includes(s)) || shortcutApps.includes(app);

function unicodeStrike() {
  const out = text.includes(mark)
    ? text.replaceAll(mark, "")
    : Array.from(text)
        .map((c) => (c === "\n" || c === "\r" ? c : c + mark))
        .join("");
  return popclip.pasteText(out);
}

async function richStrike() {
  // Prefer the untouched HTML from the selection; fall back to PopClip's version
  let html = popclip.input.content["public.html"] || popclip.input.html;
  if (!html) throw new Error("no html");
  if (/<(s|strike|del)\b|line-through/i.test(html)) {
    // already struck through: remove it
    html = html
      .replace(/<\/?(s|strike|del)\b[^>]*>/gi, "")
      .replace(/line-through/gi, "none");
  } else {
    const open = '<s style="text-decoration:line-through">';
    html = /<body[^>]*>/i.test(html)
      ? html.replace(/(<body[^>]*>)([\s\S]*)(<\/body>)/i, `$1${open}$2</s>$3`)
      : `${open}${html}</s>`;
  }
  const rich = new RichString(html, { format: "html" });
  await popclip.pasteContent({
    "public.utf8-plain-text": text,
    "public.html": html,
    "public.rtf": rich.rtf,
  });
}

if (text.includes(mark)) {
  await unicodeStrike(); // remove Unicode strikethrough wherever it is
} else if (useShortcut) {
  await popclip.pressKey("command shift x");
} else if (popclip.context.hasFormatting) {
  try {
    await richStrike();
  } catch (e) {
    await unicodeStrike();
  }
} else {
  await unicodeStrike();
}
