// @ts-check
// Placeholder fields — scan {{name}} tokens and fill via XML replace.

async function scanPlaceholders(bytes) {
  const texts = await extractParagraphTextsFromDocx(bytes);
  const fields = new Map();
  let total = 0;
  const record = (hits, paraIndex) => {
    hits.forEach((hit) => {
      total++;
      const entry = fields.get(hit.name) || { name: hit.name, count: 0, blocked: 0, samples: [] };
      entry.count++;
      if (hit.blocked) entry.blocked++;
      if (entry.samples.length < 4) entry.samples.push({ paraIndex, token: hit.token });
      fields.set(hit.name, entry);
    });
  };
  texts.forEach((text, paraIndex) => record(scanPlaceholdersInText(text), paraIndex));
  // Skanuj także nagłówki, stopki i przypisy (wypełnianie i Mail Merge obejmują te części)
  if (window.JSZip && bytes) {
    try {
      const zip = await window.JSZip.loadAsync(bytes);
      for (const path of docxOtherPartNames(zip)) {
        const xml = await zip.file(path).async("string");
        const doc = new DOMParser().parseFromString(xml, "application/xml");
        Array.from(doc.getElementsByTagNameNS(W_NS, "p")).forEach((p) => record(otherPartPlaceholders(p), -1));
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
