import * as pdfjs from "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.min.mjs";
pdfjs.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.10.38/pdf.worker.min.mjs";

const $ = id => document.getElementById(id);
const BUYERS = ["SEMERU", "FAYAT"];
const words = s => s.normalize("NFD").replace(/\p{M}/gu, "").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
const safe = s => (s || "").replace(/[<>:"\/\\|?*]/g, "_").replace(/^[ .]+|[ .]+$/g, "").slice(0, 80);

// ---------- mémorisation du dossier et de l'Excel ----------
function store(key, value) {
  return new Promise((res, rej) => {
    const open = indexedDB.open("rangement", 1);
    open.onupgradeneeded = () => open.result.createObjectStore("h");
    open.onerror = () => rej(open.error);
    open.onsuccess = () => {
      const s = open.result.transaction("h", "readwrite").objectStore("h");
      const r = value ? s.put(value, key) : s.get(key);
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    };
  });
}
let dir, xls, queue = [], busy = false;
const show = () => { $("dirName").textContent = dir?.name || "aucun"; $("xlsName").textContent = xls?.name || "aucune";
  $("run").disabled = busy || !dir || !queue.length; $("run").textContent = `Lancer le rangement (${queue.length})`; };
async function allowed(handle) {
  const o = { mode: "readwrite" };
  return await handle.queryPermission(o) === "granted" || await handle.requestPermission(o) === "granted";
}

// Excel rangé dans le dossier de classement : pris automatiquement
async function findXls() {
  try { xls = await dir.getFileHandle("fournisseurs.xlsx"); } catch {}
  show();
}

// ---------- lecture du PDF ----------
async function readPdf(file) {
  const doc = await pdfjs.getDocument({ data: await file.arrayBuffer(), isEvalSupported: false }).promise;
  const lines = [], blocks = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const items = (await (await doc.getPage(p)).getTextContent()).items.filter(i => i.str.trim())
      .map(i => ({ s: i.str, x: i.transform[4], y: i.transform[5], w: i.width }))
      .sort((a, b) => b.y - a.y);
    const rows = [];
    for (const i of items) {
      const r = rows.at(-1);
      if (r && Math.abs(r.y - i.y) < 3) r.items.push(i); else rows.push({ y: i.y, items: [i] });
    }
    for (const r of rows) {
      r.items.sort((a, b) => a.x - b.x);
      lines.push(r.items.map(i => i.s).join(" ").replace(/\s+/g, " "));
      let seg;  // morceaux séparés par un grand blanc : pour ne pas mélanger les colonnes
      for (const i of r.items) {
        if (seg && i.x - seg.end < 25) { seg.s += " " + i.s; seg.end = i.x + i.w; }
        else blocks.push(seg = { p, x: i.x, end: i.x + i.w, s: i.s });
      }
    }
  }
  return { text: lines.join("\n"), head: lines.slice(0, 40).join("\n"), blocks };
}

// ---------- extraction ----------
function validName(v) {
  v = (v || "").replace(/[\s,]+(SAS|SASU|SARL|EURL|SA|SNC|SCOP)\.?$/i, "").replace(/^[ \-:.,;|]+|[ \-:.,;|]+$/g, "");
  if (v.length < 2 || v.length > 60 || v.split(/\s+/).length > 6 || /^[\d\W]+$/.test(v) || v.includes("@")) return null;
  return BUYERS.some(b => words(v).includes(b)) ? null : v;
}
function fromAddress(blocks) {
  const street = /^(\d+\s*(bis|ter)?\b|(rue|avenue|av\.?|bd|boulevard|route|chemin|impasse|all[ée]e|zone|z\.?\s?[iac]\.?|zac|za|bp|cs|parc|place|quai|lieu[- ]dit|b[âa]t|rn|rd|immeuble)\b)/i;
  for (const [i, b] of blocks.entries()) {
    if (!/^(F[- ])?\d{5}\s+\p{L}/u.test(b.s.trim())) continue;
    const above = blocks.slice(0, i).filter(o => o.p === b.p && Math.abs(o.x - b.x) < 15).reverse();
    const k = above.findIndex(o => !street.test(o.s.trim()));
    if (k > 0) { const n = validName(above[k].s); if (n) return n; }
  }
  return null;
}
function findKnown(head, list) {
  const hay = ` ${words(head)} `;
  let best = null, len = 1;
  for (const { name, variants } of list)
    for (const v of variants.map(words))
      if (v.length > len && hay.includes(` ${v} `)) { best = name; len = v.length; }
  return best;
}
export function extract({ text, head, blocks }, filename, list) {
  const f = filename.match(/commande\s*n?[°o]?\s*(?:CDE)?([A-Z0-9\-.]*\d)\s+affaire\s*[:\-]?\s*([A-Z0-9\-.]+?)(?:\s+(.+?))?(?:\s*\(\d+\))?\.pdf$/i) || [];
  const commande = text.match(/\bCDE[\s\-_\/.:]*(\d[A-Z0-9\-\/.]{2,})/i)?.[1] || f[1];
  const affaire = text.match(/\baffaire\s*(?:n[°o])?\s*[:\-]?\s*(?=[A-Z0-9\-\/.]*\d)([A-Z0-9][A-Z0-9\-\/.]{2,})/i)?.[1] || f[2];
  const known = findKnown(head, list);
  const raw = known || fromAddress(blocks) || validName(f[3]) || validName(text.match(/^\s*fournisseur\s*:\s*(.{2,50})$/im)?.[1]);
  const same = raw && list.find(s => s.variants.some(v => words(v) === words(raw)));
  return { commande: commande?.replace(/[.\-\/]+$/, ""), affaire: affaire?.replace(/[.\-\/]+$/, ""),
    fournisseur: same ? same.name : raw, isNew: !!raw && !known && !same };
}

// ---------- Excel ----------
async function openBook() {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await (await xls.getFile()).arrayBuffer());
  return wb;
}
async function suppliers() {
  if (!xls) return [];
  const list = [];
  (await openBook()).worksheets[0].eachRow((row, n) => {
    const name = row.getCell(1).text.trim();
    if (n > 1 && name) list.push({ name, variants: [name, ...row.getCell(2).text.split(";").filter(a => a.trim())] });
  });
  return list;
}
async function addSupplier(name) {
  const wb = await openBook();
  // le nouveau fournisseur est inséré à sa place, la liste reste en ordre alphabétique
  const ws = wb.worksheets[0], rows = [];
  ws.eachRow((row, n) => { if (n > 1 && row.getCell(1).text.trim()) rows.push([1, 2, 3, 4].map(c => row.getCell(c).value)); });
  rows.push([name, "", "Oui", new Date().toISOString().slice(0, 10)]);
  const key = r => words(String(r[0]));
  rows.sort((p, q) => (key(p) < key(q) ? -1 : key(p) > key(q) ? 1 : 0));
  rows.forEach((v, i) => v.forEach((x, c) => ws.getRow(i + 2).getCell(c + 1).value = x));
  const out = await xls.createWritable();
  await out.write(await wb.xlsx.writeBuffer()); await out.close();
}

// ---------- rangement ----------
async function folders(handle) {
  const list = [];
  for await (const h of handle.values()) if (h.kind === "directory") list.push(h);
  return list.sort((a, b) => a.name.length - b.name.length);
}
async function findAffaire(num) {
  const esc = num.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`(?<!\\d)${esc}(?!\\d)`, "i");
  let level = [dir];
  for (let depth = 0; depth < 2; depth++) {
    const next = [];
    for (const d of level) next.push(...(await folders(d)).filter(h => !h.name.startsWith("_")));
    const hit = next.filter(h => re.test(h.name)).sort((a, b) => a.name.length - b.name.length)[0];
    if (hit) return hit;
    level = next;
  }
}
async function fileOne(file, info) {
  if (!info.affaire) throw Error("n° d'affaire non trouvé");
  if (!info.commande) throw Error("n° de commande non trouvé");
  const test = $("test").checked;
  let aff = await findAffaire(info.affaire);
  if (!aff && test) aff = await dir.getDirectoryHandle(safe(info.affaire), { create: true });
  if (!aff) throw Error(`le dossier de l'affaire « ${info.affaire} » n'est pas créé`);
  let parent = (await folders(aff)).find(h => ` ${words(h.name).replace(/S(?= |$)/g, "")} `.includes(" COMMANDE FOURNISSEUR "));
  if (!parent && test) parent = await aff.getDirectoryHandle("100-Commandes fournisseurs", { create: true });
  if (!parent) throw Error(`pas de dossier « Commandes fournisseurs » dans « ${aff.name} »`);
  const name = [safe(info.commande), safe(info.fournisseur)].filter(Boolean).join(" ");
  const where = `${aff.name} / ${parent.name} / `;
  const old = (await folders(parent)).find(h => h.name.toLowerCase() === name.toLowerCase() || words(h.name.split(" ")[0]) === words(info.commande));
  // Le dossier peut exister : seule la présence du même document bloque
  const target = old || await parent.getDirectoryHandle(name, { create: true });
  const present = [];
  for await (const h of target.values()) {
    if (h.kind !== "file") continue;
    present.push(h.name.toLowerCase());
    if (/\.pdf$/i.test(h.name) && await sameDocument(file, await h.getFile()))
      throw Error(`déjà rangé : ${where}${target.name} / ${h.name}`);
  }
  const base = safe([`Commande N°${info.commande}`, `Affaire ${info.affaire}`, info.fournisseur].filter(Boolean).join("  "));
  let pdfName = base + ".pdf";  // ne jamais écraser un autre document
  for (let n = 1; present.includes(pdfName.toLowerCase()); n++) pdfName = `${base}_${n}.pdf`;
  const out = await (await target.getFileHandle(pdfName, { create: true })).createWritable();
  await out.write(file); await out.close();
  return where + target.name;
}

// ---------- doublons ----------
const bytes = async f => new Uint8Array(await f.arrayBuffer());
async function sameDocument(a, b) {
  const x = await bytes(a), y = await bytes(b);
  if (x.length === y.length && x.every((v, i) => v === y[i])) return true;
  // fichiers différents au bit près : on compare le texte (PDF retéléchargé)
  try {
    const t = (await readPdf(a)).text.replace(/\s+/g, "");
    return !!t && t === (await readPdf(b)).text.replace(/\s+/g, "");
  } catch { return false; }
}

// ---------- type de document ----------
const TYPES = [
  ["devis", "Devis", /\bdevis\b/i],
  ["commande", "Bon de commande", /bon\s+de\s+commande/i],
  ["livraison", "Bon de livraison", /bon\s+de\s+livraison|bordereau\s+de\s+livraison/i],
  ["facture", "Facture", /\bfacture\b/i],
];
function docType(head, name) {
  for (const line of head.split("\n").slice(0, 15))  // le titre est en haut de page
    for (const [key, label, re] of TYPES) if (re.test(line)) return { key, label };
  if (/commande/i.test(name)) return { key: "commande", label: "Bon de commande" };
  return { key: null, label: "?" };
}

// ---------- interface ----------
function add(files) {
  for (const file of files) {
    if (!/\.pdf$/i.test(file.name)) continue;
    const tr = $("rows").insertRow();
    for (const v of [file.name, "", "", "", "", "En attente"]) tr.insertCell().textContent = v;
    queue.push({ file, tr });
  }
  show();
}
$("files").onchange = e => { add(e.target.files); e.target.value = ""; };
document.ondragover = e => e.preventDefault();
document.ondrop = e => { e.preventDefault(); add(e.dataTransfer.files); };
$("clear").onclick = () => { if (!busy) { queue = []; $("rows").replaceChildren(); show(); } };
$("test").onchange = () => localStorage.setItem("test", $("test").checked ? "1" : "");
$("pickDir").onclick = async () => { try { dir = await showDirectoryPicker({ mode: "readwrite" }); await store("dir", dir); await findXls(); } catch {} };
$("pickXls").onclick = async () => { try { [xls] = await showOpenFilePicker({ types: [{ accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }] }); await store("xls", xls); show(); } catch {} };
$("run").onclick = async () => {
  if (!await allowed(dir)) return alert("Autorisation refusée.");
  await findXls();
  if (xls && !await allowed(xls)) return alert("Autorisation refusée.");
  const jobs = queue, errors = []; queue = []; busy = true; show();
  for (const { file, tr } of jobs) {
    const cell = (i, v) => tr.cells[i].textContent = v;
    try {
      const pdf = await readPdf(file), type = docType(pdf.head, file.name);
      cell(1, type.label);
      if (type.key !== "commande")
        throw Error(type.key ? `ce type de document (${type.label}) n'est pas encore pris en charge` : "type de document non reconnu");
      const info = extract(pdf, file.name, await suppliers());
      [info.fournisseur, info.affaire, info.commande].forEach((v, i) => cell(i + 2, v || "?"));
      let status = "Rangé : " + await fileOne(file, info);
      if (info.isNew && xls) status += await addSupplier(info.fournisseur).then(() => " [fournisseur ajouté]", () => " [Excel non mis à jour : est-il ouvert ?]");
      cell(5, status); tr.className = info.fournisseur ? "ok" : "warn";
    } catch (e) { cell(5, "Rien rangé : " + e.message); tr.className = "warn"; errors.push(`${file.name} : ${e.message}`); }
  }
  busy = false; show();
  if (errors.length) alert(errors.join("\n"));
};

if (!window.showDirectoryPicker) alert("Utilisez Edge ou Chrome sur PC.");
$("test").checked = !!localStorage.getItem("test");
dir = await store("dir"); xls = await store("xls"); show();
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
