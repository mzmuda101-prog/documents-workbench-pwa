// @ts-check
// Próbny PDF dla testów: dowolna liczba stron, opcjonalnie z hasłem albo z zepsutą stroną.
import { createHash } from "node:crypto";

const PAD = Buffer.from("28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A", "hex");
const md5 = (/** @type {Buffer} */ b) => createHash("md5").update(b).digest();
const rc4 = (/** @type {Buffer} */ key, /** @type {Buffer} */ data) => {
  const s = [...Array(256).keys()];
  for (let i = 0, j = 0; i < 256; i++) { j = (j + s[i] + key[i % key.length]) & 255; [s[i], s[j]] = [s[j], s[i]]; }
  let i = 0, j = 0;
  return Buffer.from(data.map((b) => { i = (i + 1) & 255; j = (j + s[i]) & 255; [s[i], s[j]] = [s[j], s[i]]; return b ^ s[(s[i] + s[j]) & 255]; }));
};
/** PDF z kilkoma stronami; password = szyfrowanie RC4 40 bit, brokenPage = ta strona wskazuje na obiekt, którego nie ma. */
export const pdf = (/** @type {{ pages?: number, password?: string, brokenPage?: number }} */ { pages = 5, password = "", brokenPage = 0 } = {}) => {
  const id = md5(Buffer.from("dwb")), n = 2 + pages * 2;
  const owner = rc4(md5(PAD).subarray(0, 5), PAD);
  const padded = Buffer.concat([Buffer.from(password, "latin1"), PAD]).subarray(0, 32);
  const key = md5(Buffer.concat([padded, owner, Buffer.from([0xfc, 0xff, 0xff, 0xff]), id])).subarray(0, 5);
  /** @type {Buffer[]} */ const out = [];
  /** @type {number[]} */ const at = [];
  let size = 0;
  const add = (/** @type {string | Buffer} */ x) => { const b = Buffer.from(/** @type {any} */ (x), "latin1"); out.push(b); size += b.length; };
  const obj = (/** @type {number} */ num, /** @type {string} */ body, /** @type {Buffer | null} */ stream = null) => {
    at[num] = size;
    if (stream && password) stream = rc4(md5(Buffer.concat([key, Buffer.from([num, 0, 0, 0, 0])])).subarray(0, 10), stream);
    add(`${num} 0 obj\n${body}\n`); if (stream) { add("stream\n"); add(stream); add("\nendstream\n"); } add("endobj\n");
  };
  add("%PDF-1.4\n");
  obj(1, "<< /Type /Catalog /Pages 2 0 R >>");
  obj(2, `<< /Type /Pages /Count ${pages} /Kids [${Array.from({ length: pages }, (_, i) => `${i + 1 === brokenPage ? 999 : 3 + i * 2} 0 R`).join(" ")}] >>`);
  for (let i = 0; i < pages; i++) {
    const text = Buffer.from(`BT /F1 24 Tf 72 700 Td (Strona ${i + 1}) Tj ET`);
    obj(3 + i * 2, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> /Contents ${4 + i * 2} 0 R >>`);
    obj(4 + i * 2, `<< /Length ${text.length} >>`, text);
  }
  if (password) obj(n + 1, `<< /Filter /Standard /V 1 /R 2 /O <${owner.toString("hex")}> /U <${rc4(key, PAD).toString("hex")}> /P -4 >>`);
  const count = at.length, start = size;
  add(`xref\n0 ${count}\n0000000000 65535 f \n${at.slice(1).map((o) => `${String(o).padStart(10, "0")} 00000 n \n`).join("")}`);
  add(`trailer\n<< /Size ${count} /Root 1 0 R /ID [<${id.toString("hex")}> <${id.toString("hex")}>]${password ? ` /Encrypt ${n + 1} 0 R` : ""} >>\nstartxref\n${start}\n%%EOF\n`);
  return Buffer.concat(out);
};
