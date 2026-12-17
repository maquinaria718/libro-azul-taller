// Guardar comentarios del Libro Azul Taller en GitHub (lo mismo que usa la página web).
// Pégalo en Excel: Automatizar > Nuevo script > borra todo > pega esto > Guardar como "Guardar comentarios".
async function main(workbook: ExcelScript.Workbook) {
  const cfg = workbook.getWorksheet("Configuracion");
  const token = String(cfg.getRange("B5").getValue()).trim();
  const autor = String(cfg.getRange("B3").getValue()).trim() || "Excel";
  const repo = String(cfg.getRange("B4").getValue()).trim() || "maquinaria718/libro-azul-taller";
  if (!token) { console.log("Falta el token de GitHub en Configuracion!B5."); return; }

  const CAMPOS = ["Clave", "Nivel", "Período", "Coordinador/Jefe", "Rubro Libro Azul", "Centro de coste", "Clase de coste",
    "Denom.clase de coste", "Real", "Flexible", "R - F", "Comentario", "Autor", "Fecha", "Material", "Descripción material"];
  const fecha = new Date().toISOString();

  // 1) Cambios: filas donde Comentario es distinto de lo que vino de la web
  type Cambio = { fila: { [k: string]: string }, tabla: ExcelScript.Table, i: number, texto: string };
  const cambios: Cambio[] = [];
  for (const nombre of ["SegGeneral", "SegDetalle"]) {
    const t = workbook.getTable(nombre);
    if (!t) continue;
    const head = t.getHeaderRowRange().getValues()[0].map(v => String(v));
    const vals = t.getRangeBetweenHeaderAndTotal().getValues();
    const ix = (n: string) => head.indexOf(n);
    for (let i = 0; i < vals.length; i++) {
      const r = vals[i];
      const clave = String(r[ix("Clave")] ?? "");
      if (!clave || clave.startsWith("CAT|")) continue;
      const com = String(r[ix("Comentario")] ?? "").trim();
      const web = String(r[ix("ComentarioWeb")] ?? "").trim();
      if (com === web || com === "Sobregiro" || com === "Ahorro") continue;
      const p = clave.split("|");
      const real = Number(r[ix("Real")]) || 0, flex = Number(r[ix("Flexible")]) || 0;
      const f: { [k: string]: string } = {};
      CAMPOS.forEach(c => f[c] = "");
      f["Clave"] = clave; f["Comentario"] = com; f["Autor"] = autor; f["Fecha"] = fecha;
      f["Real"] = real.toFixed(2); f["Flexible"] = flex.toFixed(2); f["R - F"] = (real - flex).toFixed(2);
      if (p[0] === "G") { f["Nivel"] = "General"; f["Período"] = p[1]; f["Coordinador/Jefe"] = p[2]; f["Rubro Libro Azul"] = p[3]; f["Centro de coste"] = p[3]; }
      else { f["Nivel"] = "Material"; f["Período"] = p[1]; f["Centro de coste"] = p[2];
             f["Material"] = String(r[ix("Código SAP")] ?? ""); f["Descripción material"] = String(r[ix("Descripción")] ?? ""); }
      cambios.push({ fila: f, tabla: t, i: i, texto: com });
    }
  }
  if (cambios.length === 0) { console.log("No hay comentarios nuevos para guardar."); return; }

  // 2) Leer comentarios.csv de GitHub
  const url = `https://api.github.com/repos/${repo}/contents/data/comentarios.csv`;
  const h = { "Authorization": "Bearer " + token, "Accept": "application/vnd.github+json" };
  const res = await fetch(url + "?ref=main", { headers: h });
  let sha = "", texto = "";
  if (res.status === 200) { const j: { sha: string, content: string } = await res.json(); sha = j.sha; texto = utf8Dec(b64Dec(j.content.replace(/\s/g, ""))); }
  else if (res.status !== 404) { console.log("GitHub respondió " + res.status + ". Revisa el token."); return; }

  // 3) Mezclar
  const filas = parseCsv(texto);
  const cab = filas.length ? filas[0] : CAMPOS;
  const mapa = new Map<string, { [k: string]: string }>();
  for (const r of filas.slice(1)) { const o: { [k: string]: string } = {}; cab.forEach((c, i) => o[c] = r[i] ?? ""); if (o["Clave"]) mapa.set(o["Clave"], o); }
  for (const c of cambios) { if (c.texto === "") mapa.delete(c.fila["Clave"]); else mapa.set(c.fila["Clave"], c.fila); }
  const q = (s: string) => /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  const out = [CAMPOS.join(",")].concat([...mapa.values()].map(o => CAMPOS.map(c => q(o[c] ?? "")).join(","))).join("\n") + "\n";

  // 4) Subir
  const body = { message: `Comentarios desde Excel (${autor})`, branch: "main", content: b64Enc(utf8Enc(out)), sha: sha || undefined };
  const put = await fetch(url, { method: "PUT", headers: { ...h, "Content-Type": "application/json" }, body: JSON.stringify(body) });
  if (put.status !== 200 && put.status !== 201) { console.log("No se pudo guardar (" + put.status + ")."); return; }

  // 5) Marcar como guardados
  for (const c of cambios) {
    const head = c.tabla.getHeaderRowRange().getValues()[0].map(v => String(v));
    c.tabla.getRangeBetweenHeaderAndTotal().getCell(c.i, head.indexOf("ComentarioWeb")).setValue(c.texto);
  }
  console.log(`Listo: ${cambios.length} comentario(s) guardado(s). Ya se ven en la página.`);
}

function parseCsv(s: string): string[][] {
  const rows: string[][] = []; let row: string[] = [], f = "", q = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (q) { if (ch === '"') { if (s[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
    else if (ch === '"') q = true;
    else if (ch === ",") { row.push(f); f = ""; }
    else if (ch === "\n" || ch === "\r") { if (ch === "\r" && s[i + 1] === "\n") i++; row.push(f); rows.push(row); row = []; f = ""; }
    else f += ch;
  }
  if (f !== "" || row.length) { row.push(f); rows.push(row); }
  if (rows.length && rows[0].length) rows[0][0] = rows[0][0].replace(/^\uFEFF/, "");
  return rows.filter(r => r.length > 1 || r[0] !== "");
}
const B64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
function b64Enc(b: number[]): string {
  let o = "";
  for (let i = 0; i < b.length; i += 3) {
    const n = (b[i] << 16) | ((b[i + 1] ?? 0) << 8) | (b[i + 2] ?? 0);
    o += B64[(n >> 18) & 63] + B64[(n >> 12) & 63] + (i + 1 < b.length ? B64[(n >> 6) & 63] : "=") + (i + 2 < b.length ? B64[n & 63] : "=");
  }
  return o;
}
function b64Dec(s: string): number[] {
  const o: number[] = []; let buf = 0, bits = 0;
  for (const ch of s) { if (ch === "=") break; buf = (buf << 6) | B64.indexOf(ch); bits += 6; if (bits >= 8) { bits -= 8; o.push((buf >> bits) & 255); } }
  return o;
}
function utf8Enc(s: string): number[] {
  const o: number[] = [];
  for (const ch of s) {
    const c = ch.codePointAt(0) as number;
    if (c < 0x80) o.push(c);
    else if (c < 0x800) o.push(0xC0 | (c >> 6), 0x80 | (c & 63));
    else if (c < 0x10000) o.push(0xE0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
    else o.push(0xF0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
  }
  return o;
}
function utf8Dec(b: number[]): string {
  let o = "";
  for (let i = 0; i < b.length;) {
    const c = b[i];
    let cp: number;
    if (c < 0x80) { cp = c; i += 1; }
    else if (c < 0xE0) { cp = ((c & 31) << 6) | (b[i + 1] & 63); i += 2; }
    else if (c < 0xF0) { cp = ((c & 15) << 12) | ((b[i + 1] & 63) << 6) | (b[i + 2] & 63); i += 3; }
    else { cp = ((c & 7) << 18) | ((b[i + 1] & 63) << 12) | ((b[i + 2] & 63) << 6) | (b[i + 3] & 63); i += 4; }
    o += String.fromCodePoint(cp);
  }
  return o;
}
