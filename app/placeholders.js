// @ts-check
// Placeholder fields — scan {{name}} tokens and fill via XML replace.

async function scanPlaceholders(bytes) {
  const texts = await extractParagraphTextsFromDocx(bytes);
  const fields = new Map();
  let total = 0;
  const record = (text, paraIndex) => {
    scanPlaceholdersInText(text).forEach((hit) => {
      total++;
      const entry = fields.get(hit.name) || { name: hit.name, count: 0, samples: [] };
      entry.count++;
      if (entry.samples.length < 4) entry.samples.push({ paraIndex, token: hit.token });
      fields.set(hit.name, entry);
    });
  };
  texts.forEach((text, paraIndex) => record(text, paraIndex));
  // Skanuj także nagłówki, stopki i przypisy (wypełnianie i Mail Merge obejmują te części)
  if (window.JSZip && bytes) {
    try {
      const zip = await window.JSZip.loadAsync(bytes);
      const extraParts = Object.keys(zip.files).filter((f) => !zip.files[f].dir && /^word\/(header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(f));
      for (const path of extraParts) {
        const xml = await zip.file(path).async("string");
        const doc = new DOMParser().parseFromString(xml, "application/xml");
        Array.from(doc.getElementsByTagNameNS(W_NS, "p")).forEach((p) => record(getParagraphText(p), -1));
      }
    } catch (_) { /* uszkodzona część poboczna nie blokuje skanu */ }
  }
  return {
    fields: [...fields.values()].sort((a, b) => a.name.localeCompare(b.name, "pl")),
    total,
  };
}

function placeholderFieldLabel(name) {
  return name.replace(/_/g, " ").replace(/-/g, " ");
}
