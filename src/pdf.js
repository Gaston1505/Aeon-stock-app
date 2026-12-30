import { PDFDocument, rgb, StandardFonts } from "pdf-lib";
import { Document, Packer, Paragraph, TextRun, AlignmentType } from "docx";
import JSZip from "jszip";
import { obtenerFirmaBytes } from "./firma";

// ---------- Company letterhead (matches the real quotes) ----------
export const COMPANY = {
  razonSocial: "Quantum Investments S.A.",
  direccion: "San Juan XXIII esq Juan Max Boettner.",
  direccion2: "Edif. Park Plaza Piso 11 Oficina D. Asunción - Paraguay",
  telefonos: "+595 976 167335    +595 976 144599",
  emails: "ggibernau@aeon.com.py    info@aeon.com.py",
  firmante: "Gaston Gibernau",
  ruc: "RUC 80116329-3",
  web: "aeon.com.py",
  instagram: "@aeon.py",
  // Mismos datos que el cartel "Datos bancarios" que se comparte suelto desde Reportes
  // (public/datos-bancarios.jpeg) — acá en texto plano para poder incluirlos dentro de otros PDFs
  // (ej. el detalle de mantenimiento) con el mismo estilo/color del resto del documento.
  banco: "Sudameris Bank Saeca",
  cuentaBancaria: "4150199",
  tipoCuenta: "Cuenta Unificada",
  monedasCuenta: "Dólares – Guaraníes",
};

// Los documentos de Mantenimiento postventa (Recibo de servicio y Factura de mantenimiento) van
// con un único número de contacto, no los dos de COMPANY.telefonos.
const TEL_MANTENIMIENTO = "+595 976 167335";

// Texto del certificado de garantía (no de una cotización) — misma cláusula de alcance que
// Certificado_Garantia_AEON_v4.docx, sin las menciones a precios/vigencia de cotización que
// no aplican a una venta ya confirmada. Se aplica a toda venta por igual — qué productos tienen
// service oficial en la práctica es un juicio caso por caso, no algo que valga la pena tratar
// de derivar automáticamente de la categoría del producto.
const LEGAL_TEXT =
  "AEON Home Tech Paraguay garantiza al comprador, dentro del territorio nacional, por un plazo de un (1) año " +
  "contado a partir de la fecha de entrega, el correcto funcionamiento de los equipos de la marca, cubriendo " +
  "defectos de fabricación y fallas en materiales bajo condiciones normales de uso. La cobertura podrá extenderse " +
  "hasta un total de treinta y seis (36) meses, siempre que el equipo sea sometido a los servicios de mantenimiento " +
  "oficial programados antes de los doce (12) y veinticuatro (24) meses desde la fecha de entrega.";

// Para el certificado corto: deja aclarado, sin entrar en el detalle de artículos del certificado
// completo, que la garantía no cubre la instalación ni fallas originadas por una instalación
// incorrecta — útil sobre todo cuando el equipo se vendió sin instalación de AEON.
const CLAUSULA_INSTALACION_CORTA =
  "La garantía es válida siempre que el equipo haya sido instalado correctamente por personal calificado; no cubre " +
  "la instalación en sí ni daños derivados de una instalación incorrecta.";

// Texto de garantía por defecto de cada certificado — editable por venta (venta.garantiaTexto)
// para obras con un plazo distinto por contrato (ej. 12 meses sin extensión, en vez del plazo
// estándar de AEON de 1 año extendible a 36 meses con service oficial).
export const TEXTO_GARANTIA_CORTO_DEFAULT = `${LEGAL_TEXT} ${CLAUSULA_INSTALACION_CORTA}`;
export const TEXTO_GARANTIA_COMPLETO_DEFAULT =
  LEGAL_TEXT +
  " Es responsabilidad del cliente coordinar el service dentro de los plazos establecidos; AEON Home Tech podrá " +
  "notificar proactivamente estos vencimientos, sin que ello constituya una obligación de seguimiento indefinido, " +
  "y el vencimiento del plazo sin haberse realizado el service correspondiente implica la pérdida de la extensión " +
  "de garantía.";

// Texto de la cotización (no del certificado de garantía) — acá sí corresponde mencionar precio
// en dólares y vigencia (editable por cotización, 30 días por defecto), porque todavía es una
// cotización. La cláusula de instalación depende de si esta cotización puntual la incluye — si
// el cliente pagó instalación no tiene sentido que el mismo texto diga "no incluye".
export function legalTextCotizacion(incluyeInstalacion, diasValidez, moneda, tipoCambio) {
  const dias = Number(diasValidez) || 30;
  // La cotización se arma siempre en dólares (catálogo en U$S) — en guaraníes es solo la
  // conversión del documento final con el tipo de cambio cargado, así que la cláusula lo aclara
  // en vez de decir simplemente "todo en guaraníes" (que sugeriría precios fijados en esa moneda).
  const precioTxt = moneda === "PYG"
    ? `TODOS LOS PRECIOS SE EXPRESAN EN GUARANÍES, CONVERTIDOS A UN TIPO DE CAMBIO DE GS. ${fmtGs(tipoCambio)} POR U$S, E IVA INCLUIDO.`
    : "TODOS LOS PRECIOS SON EN DOLARES E IVA INCLUIDO.";
  return (
    `${precioTxt} La cotización es válida por ${dias} día${dias === 1 ? "" : "s"}. ` +
    (incluyeInstalacion ? "" : "No incluye instalación. ") +
    "Garantía 1 año por daños de fábrica desde su instalación, extendible a 36 meses, siempre y cuando se realice " +
    "servicio de mantenimiento oficial antes de los 12 y 24 meses respectivamente desde su instalacion."
  );
}

// Paleta derivada del gris del logo AEON (#686D73), igual que en la app.
const ACCENT = rgb(0x56 / 255, 0x5a / 255, 0x5f / 255);
const ACCENT_LIGHT = rgb(0xeb / 255, 0xeb / 255, 0xec / 255);
const BORDER = rgb(0xe4 / 255, 0xe5 / 255, 0xe5 / 255);
const INK = rgb(0x1c / 255, 0x1e / 255, 0x20 / 255);
const MUTED = rgb(0x68 / 255, 0x6d / 255, 0x73 / 255);
const WHITE = rgb(1, 1, 1);
// Mismos colores de estado que ya se usan en pantalla (Pendiente/Ganada/En curso/Cobrada/Perdida, saldo por cobrar).
const AMBAR = rgb(0xb4 / 255, 0x53 / 255, 0x09 / 255);
const VERDE = rgb(0x15 / 255, 0x80 / 255, 0x3d / 255);
const ROJO = rgb(0xb9 / 255, 0x1c / 255, 0x1c / 255);
const MORADO = rgb(0x93 / 255, 0x33 / 255, 0xea / 255);
const AZUL = rgb(0x1d / 255, 0x4e / 255, 0xd8 / 255);

// ---------- Número a letras (Español) ----------
const UNIDADES = ["", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve"];
const DIECIS = ["diez", "once", "doce", "trece", "catorce", "quince", "dieciséis", "diecisiete", "dieciocho", "diecinueve"];
const VEINTIS = ["veinte", "veintiuno", "veintidós", "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete", "veintiocho", "veintinueve"];
const DECENAS = ["", "", "veinte", "treinta", "cuarenta", "cincuenta", "sesenta", "setenta", "ochenta", "noventa"];
const CENTENAS = ["", "ciento", "doscientos", "trescientos", "cuatrocientos", "quinientos", "seiscientos", "setecientos", "ochocientos", "novecientos"];

function tresDigitos(n) {
  if (n === 0) return "";
  if (n === 100) return "cien";
  const c = Math.floor(n / 100);
  const resto = n % 100;
  let out = c > 0 ? CENTENAS[c] : "";
  if (resto > 0) {
    let parte;
    if (resto < 10) parte = UNIDADES[resto];
    else if (resto < 20) parte = DIECIS[resto - 10];
    else if (resto < 30) parte = VEINTIS[resto - 20];
    else {
      const d = Math.floor(resto / 10);
      const u = resto % 10;
      parte = DECENAS[d] + (u > 0 ? " y " + UNIDADES[u] : "");
    }
    out = out ? `${out} ${parte}` : parte;
  }
  return out;
}

// Delante de "mil" y "millones", "uno" se acorta: veintiún mil, treinta y un millones.
function acortarUno(letras) {
  return letras.replace(/veintiuno$/, "veintiún").replace(/uno$/, "un");
}

function numeroALetras(num) {
  num = Math.floor(Math.max(0, Number(num) || 0));
  if (num === 0) return "cero";
  const millones = Math.floor(num / 1000000);
  const miles = Math.floor((num % 1000000) / 1000);
  const resto = num % 1000;
  const partes = [];
  if (millones > 0) partes.push(millones === 1 ? "un millón" : `${acortarUno(numeroALetras(millones))} millones`);
  if (miles > 0) partes.push(miles === 1 ? "mil" : `${acortarUno(tresDigitos(miles))} mil`);
  if (resto > 0) partes.push(tresDigitos(resto));
  return partes.join(" ");
}

// Mismo redondeo que fmtNum/fmtGs, para que las letras nunca digan otra cosa que el número impreso
// al lado (629,998 se imprime 630,00: tiene que leerse "Seiscientos treinta con 00/100").
function redondearComoSeImprime(monto, decimales) {
  return (Number(monto) || 0).toLocaleString("en-US", { useGrouping: false, minimumFractionDigits: decimales, maximumFractionDigits: decimales });
}

export function montoEnLetras(monto) {
  const [entero, centavos] = redondearComoSeImprime(monto, 2).split(".");
  const letras = numeroALetras(entero);
  const cap = letras.charAt(0).toUpperCase() + letras.slice(1);
  return `${cap} con ${centavos}/100`;
}

// ---------- Helpers ----------
// Las fuentes estándar de pdf-lib (Helvetica) solo soportan WinAnsi — texto de fichas técnicas
// copiado de fábricas chinas a veces trae símbolos como ℃ que no entran ahí y hacen explotar la
// generación del PDF entero. Se reemplazan los casos conocidos y, si queda algo fuera de rango, se
// cae a "?" en vez de romper el documento.
function sanitizePdfText(str) {
  return String(str ?? "")
    .replace(/℃/g, "°C")
    .replace(/℉/g, "°F")
    .replace(/[^\x00-\xFF]/g, "?");
}

function wrapText(font, text, size, maxWidth) {
  const words = sanitizePdfText(text).split(/\s+/).filter(Boolean);
  const lines = [];
  let current = "";
  for (const word of words) {
    const test = current ? `${current} ${word}` : word;
    if (current && font.widthOfTextAtSize(test, size) > maxWidth) {
      lines.push(current);
      current = word;
    } else {
      current = test;
    }
  }
  lines.push(current);
  return lines;
}

// Como wrapText, pero para texto SIN espacios que igual puede no entrar en una línea — los
// códigos comerciales (ej. "AE-AI210-A35E0-T0300-ON") no tienen dónde cortar por palabra, así que
// wrapText los dejaría enteros en una sola línea que se sale de la celda. Corta en el último
// guión que entre dentro del ancho disponible, o a la fuerza si ni así entra.
function wrapCodigo(font, texto, size, maxWidth) {
  const lineas = [];
  let resto = sanitizePdfText(texto);
  while (resto && font.widthOfTextAtSize(resto, size) > maxWidth) {
    let corte = resto.length - 1;
    while (corte > 1 && font.widthOfTextAtSize(resto.slice(0, corte), size) > maxWidth) corte--;
    const guion = resto.lastIndexOf("-", corte - 1);
    if (guion > 2) corte = guion + 1;
    lineas.push(resto.slice(0, corte));
    resto = resto.slice(corte);
  }
  if (resto) lineas.push(resto);
  return lineas.length ? lineas : [""];
}

export function dataUrlToBytes(dataUrl) {
  const base64 = dataUrl.split(",")[1] || "";
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

// Las fotos de producto en el catálogo no son todas el mismo formato (la mayoría son JPEG, pero
// varias — Multi Split Interior, Termocalefones — son PNG). embedJpg tira si los bytes no son
// JPEG de verdad, así que asumirlo siempre rompía en silencio (el catch de "skip broken image"
// se comía el error y la foto no salía) para cualquier línea con foto PNG. Se elige el método
// según lo que diga el propio data URL, con la otra opción como respaldo si no coincide.
async function embedImagenDataUrl(pdf, dataUrl) {
  const bytes = dataUrlToBytes(dataUrl);
  const esPng = dataUrl.startsWith("data:image/png");
  try {
    return esPng ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes);
  } catch (e) {
    return esPng ? await pdf.embedJpg(bytes) : await pdf.embedPng(bytes);
  }
}

async function fetchBytes(url) {
  const res = await fetch(url);
  if (!res.ok) return null;
  return new Uint8Array(await res.arrayBuffer());
}

function downloadBlob(bytes, filename, type) {
  const blob = new Blob([bytes], { type });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

// Abre directo el diálogo de imprimir del navegador con el PDF ya cargado, sin que el usuario
// tenga que descargarlo primero y abrirlo aparte — un iframe oculto carga el PDF y dispara su
// propio print() al terminar de cargar. El iframe se deja un rato antes de sacarlo: en Chrome/
// Firefox el diálogo de impresión sigue leyendo del mismo documento mientras está abierto, así
// que sacarlo apenas se llama a print() cortaría la vista previa a mitad de camino.
function imprimirBlob(bytes, type) {
  const blob = new Blob([bytes], { type });
  const url = URL.createObjectURL(blob);
  const iframe = document.createElement("iframe");
  iframe.style.position = "fixed";
  iframe.style.right = "0";
  iframe.style.bottom = "0";
  iframe.style.width = "0";
  iframe.style.height = "0";
  iframe.style.border = "0";
  iframe.onload = () => {
    try {
      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    } catch (e) {
      console.error("No se pudo abrir el diálogo de impresión, se abre el PDF en una pestaña aparte", e);
      window.open(url, "_blank");
    }
  };
  iframe.src = url;
  document.body.appendChild(iframe);
  setTimeout(() => {
    iframe.remove();
    URL.revokeObjectURL(url);
  }, 60000);
}

// ---------- Cotización PDF ----------
const PAGE_W = 595.28;
const PAGE_H = 841.89;
const MARGIN = 40;
const CONTENT_W = PAGE_W - MARGIN * 2;

export async function generateCotizacionPdf(cotizacion, productos = []) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const [logoBytes, firmaBytes] = await Promise.all([
    fetchBytes(`${base}aeon-logo.jpg`),
    obtenerFirmaBytes(),
  ]);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const firmaImg = firmaBytes ? await pdf.embedPng(firmaBytes) : null;

  const lineas = cotizacion.lineas || [];
  const showEspec = lineas.some((l) => l.especValor);

  // La cotización siempre guarda sus montos en dólares — en guaraníes, lo único que cambia es
  // cómo se MUESTRA cada monto en el documento (convertido al tipo de cambio cargado), nunca el
  // dato guardado. Ver misma idea en legalTextCotizacion.
  const esGs = cotizacion.moneda === "PYG";
  const tipoCambio = Number(cotizacion.tipoCambio) || 0;
  const conv = (usd) => (esGs ? (Number(usd) || 0) * tipoCambio : Number(usd) || 0);
  const fmtMonto = (usd) => (esGs ? fmtGs(conv(usd)) : fmtNum(usd));
  const etiquetaMoneda = esGs ? "Gs." : "U$S";

  // Column layout
  const colCodigo = 75;
  const colFoto = 55;
  const colEspec = showEspec ? 55 : 0;
  const colCant = 32;
  const colPrecio = 62;
  const colTotal = 68;
  const colDescripcion = CONTENT_W - colCodigo - colFoto - colEspec - colCant - colPrecio - colTotal;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  // Centers a single line of text both horizontally and vertically inside a
  // table cell whose top-left-ish corner is (cellX, cellTopY) with cellTopY
  // being the current "y" cursor (top of the row) — matches how rows are drawn.
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 6.5, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  // Scales the image to fit entirely inside the cell (preserving aspect
  // ratio, like CSS object-fit: contain) and centers it — never distorts it.
  function drawImageContained(img, cellX, cellTopY, cellW, cellH, pad = 4) {
    const maxW = cellW - pad * 2;
    const maxH = cellH - pad * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const iw = img.width * scale;
    const ih = img.height * scale;
    page.drawImage(img, { x: cellX + cellW / 2 - iw / 2, y: cellTopY - cellH / 2 - ih / 2, width: iw, height: ih });
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  // Fecha (top right)
  const fechaLabel = "Fecha:";
  const fechaVal = fmtFecha(cotizacion.fecha);
  text(fechaLabel, PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fechaVal, PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });

  y -= 14;

  // Title bar
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = "COTIZACIÓN ELECTRODOMÉSTICOS";
  const titleW = bold.widthOfTextAtSize(title, 10);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;

  // Cliente / Obra
  const rowH = 16;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Cliente:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(cotizacion.cliente || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;
  if (cotizacion.clienteRuc) {
    rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
    text("RUC:", MARGIN + 4, y - 11, { bold: true, size: 8 });
    text(cotizacion.clienteRuc, MARGIN + 60, y - 11, { size: 8 });
    y -= rowH;
  }
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Obra:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(cotizacion.obra || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;

  // Table header
  function drawTableHeader() {
    const startX = MARGIN;
    rect(startX, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
    let cx = startX;
    const headers = [
      ["Producto", colCodigo],
      ["Foto Ref.", colFoto],
      ["Descripción", colDescripcion],
      ...(showEspec ? [[lineas.find((l) => l.especLabel)?.especLabel || "Espec.", colEspec]] : []),
      ["Cant.", colCant],
      [`Precio Unit. ${etiquetaMoneda}`, colPrecio],
      [`TOTAL ${etiquetaMoneda}`, colTotal],
    ];
    headers.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 6.5);
      text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
      cx += w;
    });
    y -= 20;
  }
  drawTableHeader();

  // Rows
  let subtotal = 0;
  for (const linea of lineas) {
    const cant = Number(linea.cantidad) || 0;
    const precio = Number(linea.precioUnit) || 0;
    const total = cant * precio;
    subtotal += total;

    const descLines = wrapText(font, linea.descripcion, 6.5, colDescripcion - 6);
    // Un código comercial largo (ej. "AE-AI210-A35E0-T0300-ON") no entra en una sola línea dentro
    // de la columna angosta de Producto — se corta en los guiones, igual que Descripción se corta
    // por palabra, en vez de dejarlo salirse de la celda.
    const codigoLines = wrapCodigo(font, linea.codigo || "", 6.5, colCodigo - 6);
    // Las líneas de una cotización nunca guardaron su propia foto — se resuelve acá contra el
    // Catálogo por código, igual que ya hacía la UI del Panel de simulación. `linea.foto` queda
    // como respaldo por si alguna línea manual la trae puesta directamente.
    const foto = productos.find((p) => p.nombre === linea.codigo)?.foto || linea.foto || "";
    const fotoH = foto ? 34 : 0;
    const rowH2 = Math.max(descLines.length * 8 + 6, codigoLines.length * 8 + 6, fotoH + 6, 22);

    ensureSpace(rowH2 + 20);
    if (y === PAGE_H - MARGIN) drawTableHeader(); // continued on new page

    let cx = MARGIN;
    rect(cx, y - rowH2, colCodigo, rowH2, { border: BORDER });
    const codigoBlockH = codigoLines.length * 8;
    const codigoTop = y - (rowH2 - codigoBlockH) / 2 - 6;
    codigoLines.forEach((ln, i) => {
      const w = font.widthOfTextAtSize(ln, 6.5);
      text(ln, cx + colCodigo / 2 - w / 2, codigoTop - i * 8, { size: 6.5 });
    });
    cx += colCodigo;

    rect(cx, y - rowH2, colFoto, rowH2, { border: BORDER });
    if (foto) {
      try {
        const img = await embedImagenDataUrl(pdf, foto);
        drawImageContained(img, cx, y, colFoto, rowH2, 4);
      } catch (e) { /* skip broken image */ }
    }
    cx += colFoto;

    rect(cx, y - rowH2, colDescripcion, rowH2, { border: BORDER });
    const descBlockH = descLines.length * 8;
    const descTop = y - (rowH2 - descBlockH) / 2 - 6;
    descLines.forEach((line, i) => text(line, cx + 3, descTop - i * 8, { size: 6.5 }));
    cx += colDescripcion;

    if (showEspec) {
      rect(cx, y - rowH2, colEspec, rowH2, { border: BORDER });
      centerText(linea.especValor || "", cx, y, colEspec, rowH2);
      cx += colEspec;
    }

    rect(cx, y - rowH2, colCant, rowH2, { border: BORDER });
    centerText(String(cant), cx, y, colCant, rowH2);
    cx += colCant;

    rect(cx, y - rowH2, colPrecio, rowH2, { border: BORDER });
    centerText(fmtMonto(precio), cx, y, colPrecio, rowH2);
    cx += colPrecio;

    rect(cx, y - rowH2, colTotal, rowH2, { border: BORDER });
    centerText(fmtMonto(total), cx, y, colTotal, rowH2);

    y -= rowH2;
  }

  ensureSpace(170);

  const incluirDescuento = !!cotizacion.incluirDescuento;
  const incluirInstalacion = !!cotizacion.incluirInstalacion;
  const descuentoValor = incluirDescuento ? Number(cotizacion.descuento) || 0 : 0;
  const descuentoEsPorcentaje = !!cotizacion.descuentoEsPorcentaje;
  const descuentoMonto = descuentoEsPorcentaje ? subtotal * descuentoValor / 100 : descuentoValor;
  const totalConDescuento = subtotal - descuentoMonto;
  const instalacionMonto = incluirInstalacion ? Number(cotizacion.instalacionMonto) || 0 : 0;
  const totalFinal = totalConDescuento + instalacionMonto;

  // Sub-total
  rect(MARGIN, y - 16, CONTENT_W - colTotal, 16, { fill: ACCENT_LIGHT });
  text("Sub-total", MARGIN + 4, y - 11, { bold: true, size: 8, color: ACCENT });
  rect(MARGIN + CONTENT_W - colTotal, y - 16, colTotal, 16, { fill: ACCENT_LIGHT });
  const subStr = fmtMonto(subtotal);
  text(subStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(subStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
  y -= 16;

  // Descuento + Total Descuento Incluido — opcionales: solo si se marcó "Incluir descuento".
  if (incluirDescuento) {
    rect(MARGIN, y - 16, CONTENT_W - colTotal, 16, { border: BORDER });
    text("Descuento", MARGIN + 4, y - 11, { bold: true, size: 8 });
    rect(MARGIN + CONTENT_W - colTotal, y - 16, colTotal, 16, { border: BORDER });
    const descStr = descuentoValor === 0 ? "-" : (descuentoEsPorcentaje ? `${fmtNum(descuentoValor)}%` : fmtMonto(descuentoValor));
    text(descStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(descStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
    y -= 16;

    rect(MARGIN, y - 16, CONTENT_W - colTotal, 16, { fill: ACCENT_LIGHT });
    text("Total Descuento Incluido", MARGIN + 4, y - 11, { bold: true, size: 8, color: ACCENT });
    rect(MARGIN + CONTENT_W - colTotal, y - 16, colTotal, 16, { fill: ACCENT_LIGHT });
    const totalDescStr = fmtMonto(totalConDescuento);
    text(totalDescStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalDescStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
    y -= 16;
  }

  y -= 6;

  // Instalaciones — opcional: solo si se marcó "Incluir instalación". Misma
  // estructura de 3 celdas que la fila de Comentarios (label / texto / monto),
  // con el monto alineado a la columna TOTAL U$S de la tabla de productos.
  if (incluirInstalacion) {
    const instLabelW = 80;
    const instDescW = CONTENT_W - instLabelW - colTotal;
    const instLines = wrapText(font, cotizacion.instalacionDescripcion, 7, instDescW - 8);
    const instH = Math.max(instLines.length * 9 + 6, 16);
    let cx2 = MARGIN;
    rect(cx2, y - instH, instLabelW, instH, { border: BORDER });
    text("Instalaciones", cx2 + 4, y - 11, { bold: true, size: 7.5 });
    cx2 += instLabelW;
    rect(cx2, y - instH, instDescW, instH, { border: BORDER });
    instLines.forEach((line, i) => text(line, cx2 + 4, y - 11 - i * 9, { size: 7 }));
    cx2 += instDescW;
    rect(cx2, y - instH, colTotal, instH, { border: BORDER });
    const instStr = instalacionMonto === 0 ? "-" : fmtMonto(instalacionMonto);
    text(instStr, cx2 + colTotal - 4 - bold.widthOfTextAtSize(instStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
    y -= instH;
  }

  // Total IVA incluido + Dólares
  rect(MARGIN, y - 16, CONTENT_W - colTotal, 16, { border: BORDER });
  text("TOTAL IVA INCLUIDO", MARGIN + 4, y - 11, { bold: true, size: 8 });
  rect(MARGIN + CONTENT_W - colTotal, y - 16, colTotal, 16, { fill: ACCENT_LIGHT });
  const totalStr = fmtMonto(totalFinal);
  text(totalStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
  y -= 16;

  rect(MARGIN, y - 16, CONTENT_W, 16, { border: BORDER });
  text(esGs ? "Guaraníes:" : "Dólares Americanos:", MARGIN + 4, y - 11, { bold: true, size: 7.5 });
  text(esGs ? montoEnLetrasGuaranies(conv(totalFinal)) : montoEnLetras(totalFinal), MARGIN + 110, y - 11, { size: 7.5 });
  y -= 24;

  // Fecha entrega estimada
  const entregaTxt = cotizacion.fechaEntregaEstimada || "";
  const entregaLines = wrapText(font, entregaTxt, 8, CONTENT_W - 130);
  const entregaH = Math.max(entregaLines.length * 10 + 6, 20);
  rect(MARGIN, y - entregaH, CONTENT_W, entregaH, { border: BORDER });
  text("Fecha entrega estimada:", MARGIN + 4, y - 13, { bold: true, size: 8 });
  entregaLines.forEach((line, i) => text(line, MARGIN + 130, y - 13 - i * 10, { size: 8 }));
  y -= entregaH + 10;

  // Comentarios — va acá, junto con forma de pago y OBS, no entre los costos de productos e
  // instalación (eran números/totales en secuencia; un comentario de texto suelto ahí cortaba
  // esa lectura).
  if (cotizacion.comentarios) {
    const cLines = wrapText(font, cotizacion.comentarios, 7, CONTENT_W - 90);
    const h = Math.max(cLines.length * 9 + 6, 16);
    rect(MARGIN, y - h, 80, h, { border: BORDER });
    text("Comentarios", MARGIN + 4, y - 11, { bold: true, size: 7.5 });
    rect(MARGIN + 80, y - h, CONTENT_W - 80, h, { border: BORDER });
    cLines.forEach((line, i) => text(line, MARGIN + 84, y - 11 - i * 9, { size: 7 }));
    y -= h + 10;
  }

  // Legal terms
  ensureSpace(70);
  const legalLines = wrapText(font, legalTextCotizacion(!!cotizacion.incluirInstalacion, cotizacion.diasValidez, cotizacion.moneda, cotizacion.tipoCambio), 6.5, CONTENT_W - 10);
  const formaPagoLine = `Forma de pago sugerida: ${cotizacion.formaPago || "A conversar"}.`;
  const obsLine = `OBS: ${cotizacion.obs || "Productos a retirar de depósito."}`;
  const allLegal = [...legalLines, formaPagoLine, obsLine];
  const legalH = allLegal.length * 8 + 8;
  rect(MARGIN, y - legalH, CONTENT_W, legalH, { border: BORDER });
  allLegal.forEach((line, i) => text(line, MARGIN + 4, y - 10 - i * 8, { size: 6.5 }));
  y -= legalH + 30;

  // Firma
  ensureSpace(70);
  const sigX = PAGE_W - MARGIN - 160;
  if (firmaImg) {
    const w = 110;
    const h = (firmaImg.height / firmaImg.width) * w;
    page.drawImage(firmaImg, { x: sigX + 25, y: y - h + 6, width: w, height: h });
    y -= h - 4;
  } else {
    y -= 30;
  }
  page.drawLine({ start: { x: sigX, y }, end: { x: sigX + 160, y }, thickness: 0.5, color: MUTED });
  y -= 11;
  const nameW = font.widthOfTextAtSize(COMPANY.firmante, 8);
  text(COMPANY.firmante, sigX + 80 - nameW / 2, y, { size: 8 });
  y -= 10;
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, sigX + 80 - razW / 2, y, { size: 7.5 });
  y -= 9;
  const rucW = font.widthOfTextAtSize(COMPANY.ruc, 7.5);
  text(COMPANY.ruc, sigX + 80 - rucW / 2, y, { size: 7.5 });

  return pdf.save();
}

export function fmtNum(n) {
  return (Number(n) || 0).toLocaleString("es-PY", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
export function fmtGs(n) {
  return (Number(n) || 0).toLocaleString("es-PY", { minimumFractionDigits: 0, maximumFractionDigits: 0 });
}
export function montoEnLetrasGuaranies(monto) {
  const letras = numeroALetras(redondearComoSeImprime(monto, 0));
  return letras.charAt(0).toUpperCase() + letras.slice(1);
}
export function fmtFecha(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
}

// El service de mantenimiento postventa lo hace una empresa instaladora tercerizada (ej. Delta
// SRL) o un técnico independiente (ej. Luis Leguizamón): se le cobra al cliente un monto, se le
// paga a la instaladora/técnico un costo menor (ya acordado de antemano, ver
// DEFAULTS_COSTO_POR_REALIZADOR en App.jsx), y toda la diferencia queda para AEON — no se reparte
// más nada con quien hizo el service. Confirmado por Gastón el 2026-12-18 (antes se dividía mitad y
// mitad, eso ya no aplica). Vive acá (no en App.jsx) para que postventaExcel.js la reuse en vez de
// duplicarla a mano — si un día cambia la fórmula de reparto, se actualiza en un solo lugar.
export function gananciaAeonService(montoCliente, montoInstalador) {
  return (Number(montoCliente) || 0) - (Number(montoInstalador) || 0);
}

// Nombre de archivo a prueba de WhatsApp/Android: sin tildes ni eñes, porque viajan rotos (ej.
// "Electrodomésticos" llegaba como "ElectrodomÃ©sticos") en algunos de los pasos que atraviesa un
// nombre de archivo compartido por Web Share — normaliza a la letra base (é→e, ñ→n) en vez de
// simplemente borrar el caracter, para que siga siendo legible.
const RANGO_MARCAS_COMBINANTES = new RegExp("[" + String.fromCharCode(0x0300) + "-" + String.fromCharCode(0x036f) + "]", "g");
export function limpiarNombreArchivo(s) {
  return (s || "")
    .toString()
    .normalize("NFD").replace(RANGO_MARCAS_COMBINANTES, "")
    .trim().replace(/\s+/g, "_")
    .replace(/[^a-zA-Z0-9_-]/g, "");
}
// Orden pedido: Fecha, Empresa, Obra, Categoría — así, de paso, los archivos quedan ordenados
// cronológicamente si se listan por nombre, no por empresa.
export function nombreArchivoCotizacion(cotizacion) {
  const partes = [
    "Cotizacion",
    cotizacion.fecha || "",
    limpiarNombreArchivo(cotizacion.cliente) || "cliente",
    limpiarNombreArchivo(cotizacion.obra),
    limpiarNombreArchivo(cotizacion.categoria),
  ].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadCotizacionPdf(cotizacion, productos = []) {
  const bytes = await generateCotizacionPdf(cotizacion, productos);
  downloadBlob(bytes, nombreArchivoCotizacion(cotizacion), "application/pdf");
}

export async function imprimirCotizacionPdf(cotizacion, productos = []) {
  const bytes = await generateCotizacionPdf(cotizacion, productos);
  imprimirBlob(bytes, "application/pdf");
}

// ---------- Fichas técnicas combinadas ----------
// Núcleo compartido: junta en un solo PDF la ficha técnica de cada item con fichaTecnicaData,
// sin repetir el mismo código dos veces. Devuelve null si no hay ninguna ficha para combinar.
async function combinarFichasTecnicas(items) {
  const vistos = new Set();
  const fichas = [];
  for (const it of items) {
    if (it.fichaTecnicaData && !vistos.has(it.codigo)) {
      vistos.add(it.codigo);
      fichas.push(it);
    }
  }
  if (fichas.length === 0) return null;

  const out = await PDFDocument.create();
  for (const f of fichas) {
    try {
      const bytes = dataUrlToBytes(f.fichaTecnicaData);
      const src = await PDFDocument.load(bytes);
      const pages = await out.copyPages(src, src.getPageIndices());
      pages.forEach((p) => out.addPage(p));
    } catch (e) {
      console.error("No se pudo incorporar la ficha técnica de", f.codigo, e);
    }
  }
  if (out.getPageCount() === 0) return null;

  return out.save();
}

// Devuelve los bytes del PDF combinado, o null si ninguna línea tiene ficha técnica cargada.
export async function generateFichasTecnicasPdf(cotizacion) {
  return combinarFichasTecnicas(cotizacion.lineas || []);
}

export function nombreArchivoFichasTecnicas(cotizacion) {
  const partes = [
    "Fichas_tecnicas",
    cotizacion.fecha || "",
    limpiarNombreArchivo(cotizacion.cliente) || "cliente",
    limpiarNombreArchivo(cotizacion.obra),
    limpiarNombreArchivo(cotizacion.categoria),
  ].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadFichasTecnicasPdf(cotizacion) {
  const bytes = await generateFichasTecnicasPdf(cotizacion);
  if (!bytes) return false;
  downloadBlob(bytes, nombreArchivoFichasTecnicas(cotizacion), "application/pdf");
  return true;
}

// Misma idea pero a partir de una selección libre de productos del catálogo (sin pasar por una
// cotización) — para cuando el cliente pregunta por uno o varios modelos sueltos.
export async function generateFichasTecnicasPdfDeProductos(productos) {
  return combinarFichasTecnicas((productos || []).map((p) => ({ codigo: p.nombre, fichaTecnicaData: p.fichaTecnicaData })));
}

export function nombreArchivoFichasTecnicasProductos() {
  return `Fichas_tecnicas_${new Date().toISOString().slice(0, 10)}.pdf`;
}

export async function downloadFichasTecnicasPdfDeProductos(productos) {
  const bytes = await generateFichasTecnicasPdfDeProductos(productos);
  if (!bytes) return false;
  downloadBlob(bytes, nombreArchivoFichasTecnicasProductos(), "application/pdf");
  return true;
}

// ---------- Presupuesto de Reparación / Repuestos / Mantenimiento (vía separada de Cotizaciones) ----------
const LEGAL_TEXT_REPARACION =
  "Este presupuesto corresponde a una falla NO cubierta por la garantía de fábrica Aeon (ej. golpes, uso indebido, " +
  "desgaste, u otras causas ajenas a defectos de fabricación). El trabajo se realizará únicamente una vez confirmada " +
  "la aceptación de este presupuesto por parte del cliente. Todos los precios son en dólares e IVA incluido. " +
  "Presupuesto válido por 15 días desde la fecha de emisión. La instalación es opcional y no siempre está a cargo " +
  "de Aeon; de no incluirse, el repuesto se entrega para su instalación por terceros. Forma de pago sugerida: " +
  "contado contra confirmación del trabajo realizado.";

const LEGAL_TEXT_MANTENIMIENTO =
  "Este presupuesto corresponde a un servicio de mantenimiento preventivo. Los precios de mano de obra están " +
  "expresados en guaraníes e incluyen IVA; los repuestos, si los hubiera, se cotizan por separado en dólares. " +
  "El trabajo se realizará únicamente una vez confirmada la aceptación de este presupuesto por parte del cliente. " +
  "Presupuesto válido por 15 días desde la fecha de emisión. Forma de pago sugerida: contado contra confirmación " +
  "del trabajo realizado.";

export async function generatePresupuestoReparacionPdf(presupuesto) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const tipo = presupuesto.tipo === "mantenimiento" ? "mantenimiento" : "reparacion";
  const lineas = presupuesto.lineas || [];
  const lineasMantenimiento = tipo === "mantenimiento" ? (presupuesto.lineasMantenimiento || []) : [];

  const colItem = 85;
  const colModelo = 105;
  const colCant = 35;
  const colCosto = 75;
  const colDescripcion = CONTENT_W - colItem - colModelo - colCant - colCosto;

  const colCategoria = 110;
  const colCantMtto = 40;
  const colPrecioMtto = 95;
  const colDetalleMtto = CONTENT_W - colCategoria - colCantMtto - colPrecioMtto;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 6.5, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  const fechaLabel = "Fecha:";
  const fechaVal = fmtFecha(presupuesto.fecha);
  text(fechaLabel, PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fechaVal, PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });

  y -= 14;

  // Title bar
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = tipo === "mantenimiento" ? "PRESUPUESTO DE MANTENIMIENTO" : "PRESUPUESTO DE REPARACIÓN / REPUESTOS";
  const titleW = bold.widthOfTextAtSize(title, 9.5);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 9.5, color: WHITE });
  y -= 18;

  // Cliente / Obra / Equipo afectado
  const rowH = 16;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Cliente:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(presupuesto.cliente || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Obra:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(presupuesto.obra || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  const equipoLabel = tipo === "mantenimiento" ? "Equipo(s) a mantener:" : "Equipo / Producto afectado:";
  text(equipoLabel, MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(presupuesto.equipoAfectado || "", MARGIN + 155, y - 11, { size: 8 });
  y -= rowH;

  // Falla reportada / Detalle (alto dinámico según el texto)
  const detalleLabel = tipo === "mantenimiento" ? "Detalle / Observaciones:" : "Falla reportada:";
  const fallaLines = wrapText(font, presupuesto.fallaReportada || "", 7, CONTENT_W - 90);
  const fallaH = Math.max(fallaLines.length * 9 + 6, 16);
  rect(MARGIN, y - fallaH, 80, fallaH, { border: BORDER });
  text(detalleLabel, MARGIN + 4, y - 11, { bold: true, size: 7.5 });
  rect(MARGIN + 80, y - fallaH, CONTENT_W - 80, fallaH, { border: BORDER });
  fallaLines.forEach((line, i) => text(line, MARGIN + 84, y - 11 - i * 9, { size: 7 }));
  y -= fallaH;

  y -= 6;

  // Tabla de mantenimiento (₲): Categoría | Detalle | Cant. | Precio Unitario
  let subtotalMtto = 0;
  if (lineasMantenimiento.length > 0) {
    function drawMttoHeader() {
      const startX = MARGIN;
      rect(startX, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
      let cx = startX;
      const headers = [
        ["Categoría", colCategoria], ["Detalle", colDetalleMtto],
        ["Cant.", colCantMtto], ["Precio Unitario Gs.", colPrecioMtto],
      ];
      headers.forEach(([label, w]) => {
        const lw = bold.widthOfTextAtSize(label, 6.5);
        text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
        cx += w;
      });
      y -= 20;
    }
    drawMttoHeader();

    for (const linea of lineasMantenimiento) {
      const cant = Number(linea.cantidad) || 0;
      const precio = Number(linea.precioUnitario) || 0;
      subtotalMtto += cant * precio;

      const detLines = wrapText(font, linea.detalle || "", 6.5, colDetalleMtto - 6);
      const rowH2 = Math.max(detLines.length * 8 + 6, 22);
      ensureSpace(rowH2 + 20);
      if (y === PAGE_H - MARGIN) drawMttoHeader();

      let cx = MARGIN;
      rect(cx, y - rowH2, colCategoria, rowH2, { border: BORDER });
      centerText(linea.categoria || "", cx, y, colCategoria, rowH2);
      cx += colCategoria;

      rect(cx, y - rowH2, colDetalleMtto, rowH2, { border: BORDER });
      const detBlockH = detLines.length * 8;
      const detTop = y - (rowH2 - detBlockH) / 2 - 6;
      detLines.forEach((line, i) => text(line, cx + 3, detTop - i * 8, { size: 6.5 }));
      cx += colDetalleMtto;

      rect(cx, y - rowH2, colCantMtto, rowH2, { border: BORDER });
      centerText(String(cant), cx, y, colCantMtto, rowH2);
      cx += colCantMtto;

      rect(cx, y - rowH2, colPrecioMtto, rowH2, { border: BORDER });
      centerText(fmtGs(precio), cx, y, colPrecioMtto, rowH2);

      y -= rowH2;
    }

    ensureSpace(70);
    const colTotalMtto = colPrecioMtto;
    rect(MARGIN, y - 16, CONTENT_W - colTotalMtto, 16, { fill: ACCENT_LIGHT });
    text("Sub-total mantenimiento", MARGIN + 4, y - 11, { bold: true, size: 8, color: ACCENT });
    rect(MARGIN + CONTENT_W - colTotalMtto, y - 16, colTotalMtto, 16, { fill: ACCENT_LIGHT });
    const subMttoStr = `Gs. ${fmtGs(subtotalMtto)}`;
    text(subMttoStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(subMttoStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
    y -= 16;

    rect(MARGIN, y - 16, CONTENT_W, 16, { border: BORDER });
    text("Guaraníes:", MARGIN + 4, y - 11, { bold: true, size: 7.5 });
    text(montoEnLetrasGuaranies(subtotalMtto), MARGIN + 60, y - 11, { size: 7.5 });
    y -= 24;
  }

  // Tabla de repuestos (U$S): Ítem | Descripción | Modelo del equipo | Cant. | Costo x Unidad U$S
  if (lineas.length > 0) {
    if (lineasMantenimiento.length > 0) {
      ensureSpace(30);
      text("Repuestos", MARGIN, y, { bold: true, size: 9 });
      y -= 14;
    }

    function drawTableHeader() {
      const startX = MARGIN;
      rect(startX, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
      let cx = startX;
      const headers = [
        ["Ítem", colItem], ["Descripción", colDescripcion], ["Modelo del equipo", colModelo],
        ["Cant.", colCant], ["Costo x Unidad U$S", colCosto],
      ];
      headers.forEach(([label, w]) => {
        const lw = bold.widthOfTextAtSize(label, 6.5);
        text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
        cx += w;
      });
      y -= 20;
    }
    drawTableHeader();

    let subtotal = 0;
    for (const linea of lineas) {
      const cant = Number(linea.cantidad) || 0;
      const costo = Number(linea.costoUnitario) || 0;
      subtotal += cant * costo;

      const descLines = wrapText(font, linea.descripcion, 6.5, colDescripcion - 6);
      const rowH2 = Math.max(descLines.length * 8 + 6, 22);
      ensureSpace(rowH2 + 20);
      if (y === PAGE_H - MARGIN) drawTableHeader();

      let cx = MARGIN;
      rect(cx, y - rowH2, colItem, rowH2, { border: BORDER });
      centerText(linea.item || "", cx, y, colItem, rowH2);
      cx += colItem;

      rect(cx, y - rowH2, colDescripcion, rowH2, { border: BORDER });
      const descBlockH = descLines.length * 8;
      const descTop = y - (rowH2 - descBlockH) / 2 - 6;
      descLines.forEach((line, i) => text(line, cx + 3, descTop - i * 8, { size: 6.5 }));
      cx += colDescripcion;

      rect(cx, y - rowH2, colModelo, rowH2, { border: BORDER });
      centerText(linea.modeloEquipo || "", cx, y, colModelo, rowH2);
      cx += colModelo;

      rect(cx, y - rowH2, colCant, rowH2, { border: BORDER });
      centerText(String(cant), cx, y, colCant, rowH2);
      cx += colCant;

      rect(cx, y - rowH2, colCosto, rowH2, { border: BORDER });
      centerText(fmtNum(costo), cx, y, colCosto, rowH2);

      y -= rowH2;
    }

    ensureSpace(150);

    const incluirInstalacion = tipo === "reparacion" && !!presupuesto.incluirInstalacion;
    const instalacionMonto = incluirInstalacion ? Number(presupuesto.instalacionMonto) || 0 : 0;
    const totalFinal = subtotal + instalacionMonto;

    // Sub-total
    const colTotalLedger = colCosto;
    rect(MARGIN, y - 16, CONTENT_W - colTotalLedger, 16, { fill: ACCENT_LIGHT });
    text("Sub-total", MARGIN + 4, y - 11, { bold: true, size: 8, color: ACCENT });
    rect(MARGIN + CONTENT_W - colTotalLedger, y - 16, colTotalLedger, 16, { fill: ACCENT_LIGHT });
    const subStr = fmtNum(subtotal);
    text(subStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(subStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
    y -= 16;

    // Instalación (opcional)
    if (incluirInstalacion) {
      rect(MARGIN, y - 16, CONTENT_W - colTotalLedger, 16, { border: BORDER });
      text("Instalación (opcional)", MARGIN + 4, y - 11, { size: 8 });
      rect(MARGIN + CONTENT_W - colTotalLedger, y - 16, colTotalLedger, 16, { border: BORDER });
      const instStr = fmtNum(instalacionMonto);
      text(instStr, MARGIN + CONTENT_W - 4 - font.widthOfTextAtSize(instStr, 8), y - 11, { size: 8 });
      y -= 16;
    }

    // Total IVA incluido + Dólares
    rect(MARGIN, y - 16, CONTENT_W - colTotalLedger, 16, { border: BORDER });
    text("TOTAL IVA INCLUIDO", MARGIN + 4, y - 11, { bold: true, size: 8 });
    rect(MARGIN + CONTENT_W - colTotalLedger, y - 16, colTotalLedger, 16, { fill: ACCENT_LIGHT });
    const totalStr = fmtNum(totalFinal);
    text(totalStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalStr, 8), y - 11, { bold: true, size: 8, color: ACCENT });
    y -= 16;

    rect(MARGIN, y - 16, CONTENT_W, 16, { border: BORDER });
    text("Dólares Americanos:", MARGIN + 4, y - 11, { bold: true, size: 7.5 });
    text(montoEnLetras(totalFinal), MARGIN + 110, y - 11, { size: 7.5 });
    y -= 24;
  }

  // Plazo estimado
  const plazoLines = wrapText(font, presupuesto.plazoEstimado || "", 8, CONTENT_W - 90);
  const plazoH = Math.max(plazoLines.length * 10 + 6, 20);
  rect(MARGIN, y - plazoH, CONTENT_W, plazoH, { border: BORDER });
  text("Plazo estimado:", MARGIN + 4, y - 13, { bold: true, size: 8 });
  plazoLines.forEach((line, i) => text(line, MARGIN + 90, y - 13 - i * 10, { size: 8 }));
  y -= plazoH + 10;

  // Texto legal
  ensureSpace(60);
  const legalText = tipo === "mantenimiento" ? LEGAL_TEXT_MANTENIMIENTO : LEGAL_TEXT_REPARACION;
  const legalLines = wrapText(font, legalText, 6.5, CONTENT_W - 10);
  const legalH = legalLines.length * 8 + 8;
  rect(MARGIN, y - legalH, CONTENT_W, legalH, { border: BORDER });
  legalLines.forEach((line, i) => text(line, MARGIN + 4, y - 10 - i * 8, { size: 6.5 }));
  y -= legalH + 24;

  // Aceptación del cliente
  ensureSpace(80);
  text("ACEPTACIÓN DEL CLIENTE", MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text("(confirmar antes de iniciar el trabajo)", MARGIN, y, { size: 7, color: MUTED });
  y -= 36;

  const clienteLineX = MARGIN;
  const aeonLineX = PAGE_W - MARGIN - 160;
  page.drawLine({ start: { x: clienteLineX, y }, end: { x: clienteLineX + 200, y }, thickness: 0.5, color: MUTED });
  page.drawLine({ start: { x: aeonLineX, y }, end: { x: aeonLineX + 160, y }, thickness: 0.5, color: MUTED });
  y -= 11;
  text("Firma / Aclaración / C.I. N°", clienteLineX, y, { size: 7.5 });
  const nameW = font.widthOfTextAtSize(COMPANY.firmante, 8);
  text(COMPANY.firmante, aeonLineX + 80 - nameW / 2, y, { size: 8 });
  y -= 12;
  text("Fecha: ___/___/______", clienteLineX, y, { size: 7.5 });
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, aeonLineX + 80 - razW / 2, y, { size: 7.5 });
  y -= 9;
  const rucW = font.widthOfTextAtSize(COMPANY.ruc, 7.5);
  text(COMPANY.ruc, aeonLineX + 80 - rucW / 2, y, { size: 7.5 });

  return pdf.save();
}

export function nombreArchivoPresupuesto(presupuesto) {
  const prefijo = presupuesto.tipo === "mantenimiento" ? "Presupuesto_Mantenimiento" : "Presupuesto_Reparacion";
  const partes = [prefijo, presupuesto.fecha || "", limpiarNombreArchivo(presupuesto.cliente) || "cliente", limpiarNombreArchivo(presupuesto.obra)].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function imprimirPresupuestoReparacionPdf(presupuesto) {
  const bytes = await generatePresupuestoReparacionPdf(presupuesto);
  imprimirBlob(bytes, "application/pdf");
}

export async function downloadPresupuestoReparacionPdf(presupuesto) {
  const bytes = await generatePresupuestoReparacionPdf(presupuesto);
  downloadBlob(bytes, nombreArchivoPresupuesto(presupuesto), "application/pdf");
}

// ---------- Certificado de garantía (obra vendida desde una cotización Ganada) ----------
export async function generateGarantiaPdf(venta, productos = []) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const [logoBytes, firmaBytes] = await Promise.all([
    fetchBytes(`${base}aeon-logo.jpg`),
    obtenerFirmaBytes(),
  ]);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const firmaImg = firmaBytes ? await pdf.embedPng(firmaBytes) : null;

  const lineas = venta.lineas || [];

  const colModelo = 110;
  const colFoto = 45;
  const colCant = 50;
  const colDescripcion = CONTENT_W - colModelo - colFoto - colCant;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 7, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  function drawImageContained(img, cellX, cellTopY, cellW, cellH, pad = 3) {
    const maxW = cellW - pad * 2;
    const maxH = cellH - pad * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const iw = img.width * scale;
    const ih = img.height * scale;
    page.drawImage(img, { x: cellX + cellW / 2 - iw / 2, y: cellTopY - cellH / 2 - ih / 2, width: iw, height: ih });
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  y -= 14;

  // Title bar
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = "CERTIFICADO DE GARANTÍA";
  const titleW = bold.widthOfTextAtSize(title, 10);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;

  // Cliente / Obra / Fecha de venta
  const rowH = 16;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Cliente:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(venta.cliente || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Obra:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(venta.obra || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;
  if (venta.apartamento) {
    rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
    text("Apartamento / unidad:", MARGIN + 4, y - 11, { bold: true, size: 8 });
    text(venta.apartamento, MARGIN + 110, y - 11, { size: 8 });
    y -= rowH;
  }
  if (venta.clienteFinal) {
    rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
    text("Cliente final:", MARGIN + 4, y - 11, { bold: true, size: 8 });
    text(venta.clienteFinal, MARGIN + 60, y - 11, { size: 8 });
    y -= rowH;
  }
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Fecha de venta:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(fmtFecha(venta.fechaVenta), MARGIN + 90, y - 11, { size: 8 });
  y -= rowH;

  y -= 10;

  // Intro
  const introLines = wrapText(
    font,
    "Quantum Investments S.A. (AEON) certifica que los siguientes equipos, vendidos e instalados en la obra " +
      "indicada arriba, cuentan con la garantía de fábrica detallada al pie de este documento.",
    7.5, CONTENT_W
  );
  introLines.forEach((line, i) => text(line, MARGIN, y - i * 10, { size: 7.5, color: MUTED }));
  y -= introLines.length * 10 + 10;

  // Tabla de equipos: Modelo | Foto | Descripción | Cantidad
  ensureSpace(40);
  function drawHeader() {
    const startX = MARGIN;
    rect(startX, y - 18, CONTENT_W, 18, { fill: ACCENT_LIGHT });
    let cx = startX;
    [["Modelo", colModelo], ["Foto", colFoto], ["Descripción", colDescripcion], ["Cantidad", colCant]].forEach(([label, w]) => {
      centerText(label, cx, y, w, 18, { bold: true, color: ACCENT });
      cx += w;
    });
    y -= 18;
  }
  drawHeader();
  for (const l of lineas) {
    const modeloLines = wrapCodigo(font, l.modelo || "", 7.5, colModelo - 8);
    const descLines = wrapText(font, l.descripcion || "", 7.5, colDescripcion - 8);
    const foto = productos.find((p) => p.nombre === l.modelo)?.foto || "";
    const h = Math.max(modeloLines.length * 9 + 7, descLines.length * 9 + 7, foto ? colFoto - 4 : 0, 16);
    ensureSpace(h);
    if (y === PAGE_H - MARGIN) drawHeader();
    rect(MARGIN, y - h, colModelo, h, { border: BORDER });
    const modeloTop = y - (h - modeloLines.length * 9) / 2 - 7;
    modeloLines.forEach((line, i) => text(line, MARGIN + 4, modeloTop - i * 9, { size: 7.5 }));
    rect(MARGIN + colModelo, y - h, colFoto, h, { border: BORDER });
    if (foto) {
      try {
        const img = await embedImagenDataUrl(pdf, foto);
        drawImageContained(img, MARGIN + colModelo, y, colFoto, h);
      } catch (e) { /* skip broken image */ }
    }
    rect(MARGIN + colModelo + colFoto, y - h, colDescripcion, h, { border: BORDER });
    const descTop = y - (h - descLines.length * 9) / 2 - 7;
    descLines.forEach((line, i) => text(line, MARGIN + colModelo + colFoto + 4, descTop - i * 9, { size: 7.5 }));
    rect(MARGIN + colModelo + colFoto + colDescripcion, y - h, colCant, h, { border: BORDER });
    centerText(String(l.cantidad ?? ""), MARGIN + colModelo + colFoto + colDescripcion, y, colCant, h, { size: 7.5 });
    y -= h;
  }

  y -= 14;

  // Vencimientos de service — si la venta es sin service (solo accesorios), no hay nada que mostrar
  if (!venta.sinService) {
    ensureSpace(40);
    rect(MARGIN, y - 32, CONTENT_W, 32, { border: BORDER });
    text("Vencimiento service 1 (12 meses):", MARGIN + 6, y - 13, { bold: true, size: 8 });
    text(fmtFecha(venta.vtoService1), MARGIN + 180, y - 13, { size: 8 });
    text("Vencimiento service 2 (24 meses):", MARGIN + 6, y - 27, { bold: true, size: 8 });
    text(fmtFecha(venta.vtoService2), MARGIN + 180, y - 27, { size: 8 });
    y -= 32 + 14;
  }

  // Texto legal
  ensureSpace(60);
  const legalLines = wrapText(font, venta.garantiaTexto || TEXTO_GARANTIA_CORTO_DEFAULT, 6.5, CONTENT_W - 10);
  const legalH = legalLines.length * 8 + 8;
  rect(MARGIN, y - legalH, CONTENT_W, legalH, { border: BORDER });
  legalLines.forEach((line, i) => text(line, MARGIN + 4, y - 10 - i * 8, { size: 6.5 }));
  y -= legalH + 30;

  // Firma AEON
  ensureSpace(70);
  const aeonLineX = PAGE_W - MARGIN - 160;
  if (firmaImg) {
    const w = 110;
    const h = (firmaImg.height / firmaImg.width) * w;
    page.drawImage(firmaImg, { x: aeonLineX + 25, y: y - h + 6, width: w, height: h });
    y -= h - 4;
  } else {
    y -= 30;
  }
  page.drawLine({ start: { x: aeonLineX, y }, end: { x: aeonLineX + 160, y }, thickness: 0.5, color: MUTED });
  y -= 11;
  const nameW = font.widthOfTextAtSize(COMPANY.firmante, 8);
  text(COMPANY.firmante, aeonLineX + 80 - nameW / 2, y, { size: 8 });
  y -= 10;
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, aeonLineX + 80 - razW / 2, y, { size: 7.5 });
  y -= 9;
  const rucW = font.widthOfTextAtSize(COMPANY.ruc, 7.5);
  text(COMPANY.ruc, aeonLineX + 80 - rucW / 2, y, { size: 7.5 });

  return pdf.save();
}

export function nombreArchivoGarantia(venta) {
  const partes = ["Garantia", venta.fechaVenta || "", limpiarNombreArchivo(venta.cliente) || "cliente", limpiarNombreArchivo(venta.obra)].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadGarantiaPdf(venta, productos = []) {
  const bytes = await generateGarantiaPdf(venta, productos);
  downloadBlob(bytes, nombreArchivoGarantia(venta), "application/pdf");
}

// ---------- Factura de mantenimiento (un solo documento: para el cliente Y para cobrarle) ----------
// Antes eran dos PDFs separados (un recibo sin montos para el cliente, y esta factura con montos
// para uso interno) — ahora es uno solo, con todo: equipo + categoría + capacidad + costo, total,
// qué se hizo, garantía y próximo mantenimiento recomendado. Nunca lleva el reparto interno
// AEON/instaladora, que es de uso interno y queda solo en la planilla de Mantenimiento postventa.
export async function generateFacturaMantenimientoPdf(datos) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const [logoBytes, firmaBytes] = await Promise.all([
    fetchBytes(`${base}aeon-logo.jpg`),
    obtenerFirmaBytes(),
  ]);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const firmaImg = firmaBytes ? await pdf.embedPng(firmaBytes) : null;

  const equipos = datos.equipos || [];
  const costos = datos.costosPorEquipo || [];
  const colModelo = CONTENT_W * 0.33;
  const colCategoria = CONTENT_W * 0.24;
  const colCapacidad = CONTENT_W * 0.18;
  const colCosto = CONTENT_W - colModelo - colCategoria - colCapacidad;
  const total = costos.reduce((acc, c) => acc + (Number(c?.montoCliente) || 0), 0);

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 7, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  function rightText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 7, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW - 5 - w, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  function box(titulo, lineas, sizeTexto = 7.5) {
    ensureSpace(30);
    const wrapped = lineas.flatMap((l) => wrapText(font, l, sizeTexto, CONTENT_W - 10));
    const h = 14 + wrapped.length * 9 + 4;
    ensureSpace(h + 10);
    rect(MARGIN, y - h, CONTENT_W, h, { border: BORDER });
    text(titulo, MARGIN + 5, y - 11, { bold: true, size: 8, color: ACCENT });
    wrapped.forEach((line, i) => text(line, MARGIN + 5, y - 22 - i * 9, { size: sizeTexto }));
    y -= h + 10;
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(TEL_MANTENIMIENTO, MARGIN, y, { size: 7.5, color: MUTED });

  y -= 14;

  // Title bar
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = "DETALLE DE MANTENIMIENTO";
  const titleW = bold.widthOfTextAtSize(title, 10);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;

  // Cliente / Edificio-Depto / Fecha
  const rowH = 16;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Cliente:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(datos.cliente || "", MARGIN + 60, y - 11, { size: 8 });
  y -= rowH;
  if (datos.ruc) {
    rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
    text("RUC:", MARGIN + 4, y - 11, { bold: true, size: 8 });
    text(datos.ruc, MARGIN + 60, y - 11, { size: 8 });
    y -= rowH;
  }
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Edificio / Unidad:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(`${datos.edificioNombre || ""}${datos.apartamento ? ` — Depto ${datos.apartamento}` : ""}`, MARGIN + 100, y - 11, { size: 8 });
  y -= rowH;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Fecha de servicio:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(fmtFecha(datos.fechaServicio), MARGIN + 100, y - 11, { size: 8 });
  y -= rowH + 10;

  // Tabla de equipos con su costo — el total es la suma de esta columna, no un monto aparte.
  // Categoría (Split Pared, Cassette, Termocalefón...) viene de datos.equipos[i].categoria, que
  // arma quien llama (UnidadVisitaRow) resolviendo el modelo contra el catálogo.
  ensureSpace(36);
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT_LIGHT });
  centerText("Equipo", MARGIN, y, colModelo, 18, { bold: true, color: ACCENT });
  centerText("Categoría", MARGIN + colModelo, y, colCategoria, 18, { bold: true, color: ACCENT });
  centerText("Capacidad", MARGIN + colModelo + colCategoria, y, colCapacidad, 18, { bold: true, color: ACCENT });
  centerText("Costo (Gs.)", MARGIN + colModelo + colCategoria + colCapacidad, y, colCosto, 18, { bold: true, color: ACCENT });
  y -= 18;
  equipos.forEach((eq, i) => {
    ensureSpace(16);
    const h = 16;
    const cant = Number(eq.cantidad) || 1;
    const monto = Number(costos[i]?.montoCliente) || 0;
    rect(MARGIN, y - h, colModelo, h, { border: BORDER });
    text(`${cant > 1 ? `${cant}× ` : ""}${eq.modelo || ""}`, MARGIN + 4, y - 11, { size: 7.5 });
    rect(MARGIN + colModelo, y - h, colCategoria, h, { border: BORDER });
    centerText(eq.categoria || "—", MARGIN + colModelo, y, colCategoria, h, { size: 7.5 });
    rect(MARGIN + colModelo + colCategoria, y - h, colCapacidad, h, { border: BORDER });
    centerText(eq.capacidad || "—", MARGIN + colModelo + colCategoria, y, colCapacidad, h, { size: 7.5 });
    rect(MARGIN + colModelo + colCategoria + colCapacidad, y - h, colCosto, h, { border: BORDER });
    rightText(`Gs. ${fmtGs(monto)}`, MARGIN + colModelo + colCategoria + colCapacidad, y, colCosto, h, { size: 7.5 });
    y -= h;
  });
  rect(MARGIN, y - 18, colModelo + colCategoria + colCapacidad, 18, { fill: ACCENT_LIGHT });
  text("TOTAL A FACTURAR", MARGIN + 6, y - 12, { bold: true, size: 8.5, color: ACCENT });
  rect(MARGIN + colModelo + colCategoria + colCapacidad, y - 18, colCosto, 18, { fill: ACCENT_LIGHT });
  rightText(`Gs. ${fmtGs(total)}`, MARGIN + colModelo + colCategoria + colCapacidad, y, colCosto, 18, { bold: true, size: 9, color: ACCENT });
  y -= 18 + 10;

  box("Detalle de tareas realizadas", [datos.informe || "Mantenimiento preventivo según protocolo AEON."]);
  if (datos.garantiaTexto) box("Garantía", [datos.garantiaTexto]);
  if (datos.proximoServicioTexto) box("Próximo mantenimiento", [datos.proximoServicioTexto]);

  // Datos bancarios — mismo cuadro (color/estilo) que Garantía/Próximo mantenimiento de arriba,
  // para que el cliente tenga ahí mismo a qué cuenta transferir sin pedirlo aparte.
  box("Datos bancarios para transferencia", [
    `${COMPANY.razonSocial} — ${COMPANY.ruc}`,
    `Banco: ${COMPANY.banco} — Cuenta N°: ${COMPANY.cuentaBancaria} (${COMPANY.tipoCuenta})`,
    `Monedas: ${COMPANY.monedasCuenta}`,
  ]);

  // Contacto
  ensureSpace(46);
  const contactoH = 32;
  rect(MARGIN, y - contactoH, CONTENT_W, contactoH, { fill: ACCENT_LIGHT });
  text("¿Consultas sobre esta factura?", MARGIN + 6, y - 12, { bold: true, size: 8, color: ACCENT });
  text(`Tel.: ${TEL_MANTENIMIENTO}`, MARGIN + 6, y - 23, { size: 7.5 });
  y -= contactoH + 24;

  // Firma AEON
  ensureSpace(70);
  const aeonLineX = PAGE_W - MARGIN - 160;
  if (firmaImg) {
    const w = 110;
    const h = (firmaImg.height / firmaImg.width) * w;
    page.drawImage(firmaImg, { x: aeonLineX + 25, y: y - h + 6, width: w, height: h });
    y -= h - 4;
  } else {
    y -= 30;
  }
  page.drawLine({ start: { x: aeonLineX, y }, end: { x: aeonLineX + 160, y }, thickness: 0.5, color: MUTED });
  y -= 11;
  const nameW = font.widthOfTextAtSize(COMPANY.firmante, 8);
  text(COMPANY.firmante, aeonLineX + 80 - nameW / 2, y, { size: 8 });
  y -= 10;
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, aeonLineX + 80 - razW / 2, y, { size: 7.5 });
  y -= 9;
  const rucW = font.widthOfTextAtSize(COMPANY.ruc, 7.5);
  text(COMPANY.ruc, aeonLineX + 80 - rucW / 2, y, { size: 7.5 });

  return pdf.save();
}

export function nombreArchivoFacturaMantenimiento(datos) {
  const partes = ["Factura_Mantenimiento", datos.fechaServicio || "", limpiarNombreArchivo(datos.cliente) || "cliente", limpiarNombreArchivo(datos.apartamento)].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadFacturaMantenimientoPdf(datos) {
  const bytes = await generateFacturaMantenimientoPdf(datos);
  downloadBlob(bytes, nombreArchivoFacturaMantenimiento(datos), "application/pdf");
}

// ---------- Mail al cliente final (detalle del trabajo + factura recibida de Administración) ----------
export function asuntoMailMantenimientoCliente(datos) {
  return `Servicio de mantenimiento de equipos AEON — ${datos.edificioNombre || ""}${datos.apartamento ? " Depto " + datos.apartamento : ""}`;
}
// El cuerpo lleva siempre el detalle (equipos, trabajo realizado, garantía) en texto, igual que el
// mail de Pedido de facturación a Administración — así el cliente tiene la info aunque no abra los
// adjuntos. `tieneFacturaAdjunta` distingue "te paso el detalle" de "te paso el detalle y la
// factura" según si ya se cargó la foto de la factura real en "Fotos de factura".
export function textoMailMantenimientoCliente(datos) {
  const equipos = datos.equipos || [];
  const lineas = [
    `Hola${datos.cliente ? " " + datos.cliente : ""},`,
    "",
    `Te confirmamos el mantenimiento realizado el ${fmtFecha(datos.fechaServicio)} en ${datos.edificioNombre || ""}${datos.apartamento ? `, Depto ${datos.apartamento}` : ""}.`,
    "",
    "Equipos atendidos:",
    ...equipos.map((eq) => `- ${eq.modelo || "Equipo"}${eq.categoria ? ` (${eq.categoria})` : ""}${eq.capacidad ? ` · ${eq.capacidad}` : ""}`),
    "",
    "Trabajo realizado:",
    datos.informe || "Mantenimiento preventivo según protocolo AEON.",
  ];
  if (datos.garantiaTexto) lineas.push("", "Garantía:", datos.garantiaTexto);
  if (datos.proximoServicioTexto) lineas.push("", "Próximo mantenimiento:", datos.proximoServicioTexto);
  lineas.push(
    "",
    datos.tieneFacturaAdjunta
      ? "Te adjuntamos el detalle del trabajo y la factura correspondiente."
      : "Te adjuntamos el detalle del trabajo realizado.",
    "",
    "Cualquier consulta, quedamos a disposición.",
    "",
    "Saludos,",
    COMPANY.firmante,
    COMPANY.razonSocial,
  );
  return lineas.join("\n");
}

// ---------- Certificado de garantía completo (para obras con contrato) ----------
// Mismo contenido que Certificado_Garantia_AEON_v4.docx: ficha para completar a mano en la
// entrega + los 10 artículos de términos y condiciones. El certificado corto (arriba) alcanza
// para una venta chica (un control, un anafe suelto); este es para obras con contrato, donde
// conviene entregar la letra chica completa.
const SECCION_ALCANCE_GARANTIA = {
  n: "01", titulo: "ALCANCE DE LA GARANTÍA",
  parrafos: [TEXTO_GARANTIA_COMPLETO_DEFAULT],
};
const TERMINOS_GARANTIA_BASE = [
  {
    n: "02", titulo: "CONDICIONES DE VALIDEZ",
    intro: "La presente garantía será válida únicamente si:",
    items: [
      "El producto fue instalado correctamente por personal calificado.",
      "El equipo se encuentra identificado en el presente certificado, registrado en los registros de venta de AEON Home Tech asociados a la obra/edificio correspondiente.",
      "El equipo fue utilizado conforme a las instrucciones del fabricante.",
      "No presenta signos de manipulación indebida.",
    ],
  },
  {
    n: "03", titulo: "QUÉ CUBRE LA GARANTÍA",
    intro: "La garantía cubre exclusivamente:",
    items: [
      "Fallas de funcionamiento por defectos de fábrica.",
      "Reemplazo o reparación de piezas defectuosas atribuibles a defectos de fabricación.",
    ],
  },
  {
    n: "04", titulo: "QUÉ NO CUBRE LA GARANTÍA",
    intro: "La garantía no cubre:",
    items: [
      "La instalación del equipo ni la mano de obra asociada a la misma.",
      "Daños derivados de una instalación incorrecta (por ej., conexión eléctrica inadecuada).",
      "Uso indebido, negligente o no conforme a las indicaciones del fabricante.",
      "Golpes, caídas o daños estéticos.",
      "Manipulación por personal no autorizado.",
      "Desgaste normal de componentes (perillas, encendido, rejillas, entre otros).",
      "Problemas derivados de variaciones de tensión eléctrica.",
    ],
  },
  {
    n: "05", titulo: "PROCEDIMIENTO PARA HACER VÁLIDA LA GARANTÍA",
    intro: "Para solicitar servicio técnico, el cliente deberá:",
    items: [
      "Contactar al servicio técnico autorizado de AEON Home Tech.",
      "Indicar la obra/edificio, unidad y datos del equipo consignados en el presente certificado.",
      "Describir la falla detectada y completar la ficha de reclamo.",
    ],
    parrafos: [
      "El servicio técnico evaluará el equipo y determinará si corresponde reparación, cambio de piezas o reemplazo " +
        "del producto, conforme a los términos del presente certificado.",
    ],
  },
  {
    n: "06", titulo: "TIEMPOS DE RESPUESTA",
    items: [
      "Diagnóstico: dentro de las 24 a 48 horas hábiles posteriores a la recepción del equipo.",
      "Reparación: la atención técnica se realizará preferentemente in situ. De requerirse una revisión más exhaustiva, " +
        "el equipo será trasladado a nuestro taller autorizado y Aeon proporcionará un equipo de reemplazo de " +
        "prestaciones equivalentes hasta la finalización de la reparación.",
    ],
  },
  {
    n: "07", titulo: "TRANSPORTE DEL PRODUCTO",
    parrafos: [
      "El traslado del equipo para su reparación, cuando la falla esté cubierta por esta garantía, no tiene costo " +
        "para el cliente. El servicio técnico podrá resolver la falla en el propio domicilio (llevando el repuesto " +
        "necesario) o, si se requiere una revisión más exhaustiva, retirar el equipo, repararlo en taller y " +
        "reinstalarlo una vez finalizada la reparación.",
      "Se recomienda conservar el embalaje original para facilitar el traslado seguro del producto.",
    ],
  },
  {
    n: "08", titulo: "PRESUPUESTOS Y REPARACIONES FUERA DE GARANTÍA",
    parrafos: [
      "Ante fallas no cubiertas por esta garantía (por ejemplo, daños por golpes, mal uso o desgaste), AEON Home " +
        "Tech presentará un presupuesto formal antes de realizar cualquier trabajo, detallando por separado el costo " +
        "del repuesto y el costo de instalación. El servicio se ejecutará únicamente una vez que el cliente confirme " +
        "la aceptación del presupuesto presentado.",
    ],
  },
  {
    n: "09", titulo: "RECOMENDACIONES DE USO",
    items: [
      "No obstruir las salidas de ventilación del equipo.",
      "Realizar limpieza periódica utilizando productos adecuados.",
      "Verificar regularmente el estado de las conexiones.",
      "No utilizar el equipo si presenta fallas visibles.",
    ],
  },
  {
    n: "10", titulo: "IMPORTANTE",
    parrafos: [
      "La presente garantía no reemplaza ni limita los derechos del consumidor establecidos por la legislación " +
        "vigente en la República del Paraguay.",
    ],
  },
];

export async function generateGarantiaCompletaPdf(venta, productos = []) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const [logoBytes, firmaBytes] = await Promise.all([
    fetchBytes(`${base}aeon-logo.jpg`),
    obtenerFirmaBytes(),
  ]);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const firmaImg = firmaBytes ? await pdf.embedPng(firmaBytes) : null;

  const lineas = venta.lineas || [];
  const colModelo = 90;
  const colFoto = 45;
  const colCant = 35;
  const colSerie = 70;
  const colDescripcion = CONTENT_W - colModelo - colFoto - colCant - colSerie;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 7, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  function drawImageContained(img, cellX, cellTopY, cellW, cellH, pad = 3) {
    const maxW = cellW - pad * 2;
    const maxH = cellH - pad * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const iw = img.width * scale;
    const ih = img.height * scale;
    page.drawImage(img, { x: cellX + cellW / 2 - iw / 2, y: cellTopY - cellH / 2 - ih / 2, width: iw, height: ih });
  }
  function drawParrafo(str, opts = {}) {
    const size = opts.size || 8;
    const lines = wrapText(font, str, size, CONTENT_W);
    ensureSpace(lines.length * (size + 2.5) + 4);
    lines.forEach((line) => { text(line, MARGIN, y, { size }); y -= size + 2.5; });
    y -= 4;
  }
  function drawItem(str, opts = {}) {
    const size = opts.size || 8;
    const indent = 12;
    const lines = wrapText(font, str, size, CONTENT_W - indent);
    lines.forEach((line, i) => {
      ensureSpace(size + 2.5);
      text(i === 0 ? "•" : "", MARGIN, y, { size });
      text(line, MARGIN + indent, y, { size });
      y -= size + 2.5;
    });
    y -= 2;
  }
  function drawSeccion(s) {
    ensureSpace(24);
    text(s.n, MARGIN, y, { bold: true, size: 10, color: ACCENT });
    text(s.titulo, MARGIN + 22, y, { bold: true, size: 10, color: ACCENT });
    y -= 16;
    if (s.intro) drawParrafo(s.intro);
    (s.items || []).forEach((it) => drawItem(it));
    (s.parrafos || []).forEach((p) => drawParrafo(p));
    y -= 4;
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 14;

  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = "CERTIFICADO DE GARANTÍA";
  const titleW = bold.widthOfTextAtSize(title, 10);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18 + 14;

  // Ficha del cliente y de la obra — lo que ya sabemos viene prellenado, el resto se completa
  // a mano en el momento de la entrega (documento, dirección, instalador, etc.)
  text("FICHA DEL EQUIPO Y DEL CLIENTE", MARGIN, y, { bold: true, size: 9, color: ACCENT });
  y -= 6;
  text("Datos a completar al momento de la entrega del equipo.", MARGIN, y - 8, { size: 7, color: MUTED });
  y -= 20;
  const rowH = 16;
  const fichaRows = [
    ["Cliente:", venta.cliente || ""],
    ["Obra:", venta.obra || ""],
    ["Apartamento / unidad:", venta.apartamento || ""],
    ["Cliente final:", venta.clienteFinal || ""],
    ["Fecha de entrega:", fmtFecha(venta.fechaVenta)],
    ["Documento / RUC:", ""],
    ["Dirección:", ""],
    ["Teléfono:", ""],
    ["Correo electrónico:", ""],
    ["Instalado por:", ""],
  ];
  fichaRows.forEach(([label, value]) => {
    ensureSpace(rowH);
    rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
    text(label, MARGIN + 4, y - 11, { bold: true, size: 8 });
    text(value, MARGIN + 130, y - 11, { size: 8 });
    y -= rowH;
  });
  y -= 14;

  // Equipos incluidos en esta venta
  ensureSpace(40);
  text("EQUIPOS INCLUIDOS EN ESTA VENTA", MARGIN, y, { bold: true, size: 9, color: ACCENT });
  y -= 16;
  function drawHeaderEquipos() {
    const startX = MARGIN;
    rect(startX, y - 18, CONTENT_W, 18, { fill: ACCENT_LIGHT });
    let cx = startX;
    [["Producto / Descripción", colDescripcion], ["Modelo", colModelo], ["Foto", colFoto], ["Cantidad", colCant], ["N° de serie", colSerie]].forEach(([label, w]) => {
      centerText(label, cx, y, w, 18, { bold: true, color: ACCENT });
      cx += w;
    });
    y -= 18;
  }
  drawHeaderEquipos();
  for (const l of lineas) {
    const descLines = wrapText(font, l.descripcion || "", 7.5, colDescripcion - 8);
    const modeloLines = wrapCodigo(font, l.modelo || "", 7.5, colModelo - 8);
    const foto = productos.find((p) => p.nombre === l.modelo)?.foto || "";
    const h = Math.max(descLines.length * 9 + 7, modeloLines.length * 9 + 7, foto ? colFoto - 4 : 0, 16);
    ensureSpace(h);
    if (y === PAGE_H - MARGIN) drawHeaderEquipos();
    let cx = MARGIN;
    rect(cx, y - h, colDescripcion, h, { border: BORDER });
    const descTop = y - (h - descLines.length * 9) / 2 - 7;
    descLines.forEach((line, i) => text(line, cx + 4, descTop - i * 9, { size: 7.5 }));
    cx += colDescripcion;
    rect(cx, y - h, colModelo, h, { border: BORDER });
    const modeloTop = y - (h - modeloLines.length * 9) / 2 - 7;
    modeloLines.forEach((line, i) => text(line, cx + 4, modeloTop - i * 9, { size: 7.5 }));
    cx += colModelo;
    rect(cx, y - h, colFoto, h, { border: BORDER });
    if (foto) {
      try {
        const img = await embedImagenDataUrl(pdf, foto);
        drawImageContained(img, cx, y, colFoto, h);
      } catch (e) { /* skip broken image */ }
    }
    cx += colFoto;
    rect(cx, y - h, colCant, h, { border: BORDER });
    centerText(String(l.cantidad ?? ""), cx, y, colCant, h, { size: 7.5 });
    cx += colCant;
    rect(cx, y - h, colSerie, h, { border: BORDER });
    y -= h;
  }
  y -= 14;

  // Vencimientos de service — si la venta es sin service (solo accesorios), no hay nada que mostrar
  if (!venta.sinService) {
    ensureSpace(40);
    rect(MARGIN, y - 32, CONTENT_W, 32, { border: BORDER });
    text("Vencimiento service 1 (12 meses):", MARGIN + 6, y - 13, { bold: true, size: 8 });
    text(fmtFecha(venta.vtoService1), MARGIN + 180, y - 13, { size: 8 });
    text("Vencimiento service 2 (24 meses):", MARGIN + 6, y - 27, { bold: true, size: 8 });
    text(fmtFecha(venta.vtoService2), MARGIN + 180, y - 27, { size: 8 });
    y -= 32 + 14;
  }

  // Firmas
  ensureSpace(90);
  text("Al firmar este documento, el cliente declara haber recibido el equipo en perfectas condiciones", MARGIN, y, { size: 7, color: MUTED });
  y -= 9;
  text("y aceptar los términos y condiciones detallados en el presente certificado.", MARGIN, y, { size: 7, color: MUTED });
  y -= 10;

  // La línea de ambas firmas va a la misma altura (y) — lo único que cambia es cuánto lugar en
  // blanco se deja arriba: el lado AEON usa la firma escaneada (si está disponible), el del
  // cliente queda en blanco para firmar a mano.
  const aeonLineX = PAGE_W - MARGIN - 160;
  const sigTopY = y;
  let firmaH = 0;
  if (firmaImg) {
    const w = 110;
    firmaH = (firmaImg.height / firmaImg.width) * w;
    page.drawImage(firmaImg, { x: aeonLineX + 25, y: sigTopY - firmaH, width: w, height: firmaH });
  }
  y = sigTopY - Math.max(firmaH + 4, 30);

  const clienteLineX = MARGIN;
  page.drawLine({ start: { x: clienteLineX, y }, end: { x: clienteLineX + 200, y }, thickness: 0.5, color: MUTED });
  text("Firma del cliente", clienteLineX, y - 10, { size: 7.5, color: MUTED });
  text("Aclaración / C.I. N°: ______________________", clienteLineX, y - 22, { size: 7.5, color: MUTED });

  page.drawLine({ start: { x: aeonLineX, y }, end: { x: aeonLineX + 160, y }, thickness: 0.5, color: MUTED });
  y -= 11;
  const nameW = font.widthOfTextAtSize(COMPANY.firmante, 8);
  text(COMPANY.firmante, aeonLineX + 80 - nameW / 2, y, { size: 8 });
  y -= 10;
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, aeonLineX + 80 - razW / 2, y, { size: 7.5 });

  // Términos y condiciones — siempre arrancan en página nueva
  newPage();
  text("TÉRMINOS Y CONDICIONES", MARGIN, y, { bold: true, size: 13, color: ACCENT });
  y -= 20;
  drawParrafo(
    "AEON Home Tech Paraguay agradece su confianza al adquirir uno de nuestros productos. El presente certificado " +
      "describe los términos, condiciones, alcances y limitaciones aplicables a la cobertura del equipo. Se recomienda " +
      "conservarlo junto con la factura o comprobante de compra correspondiente.",
    { size: 8 }
  );
  y -= 6;
  const alcanceGarantiaSeccion = venta.garantiaTexto
    ? { ...SECCION_ALCANCE_GARANTIA, parrafos: [venta.garantiaTexto] }
    : SECCION_ALCANCE_GARANTIA;
  [alcanceGarantiaSeccion, ...TERMINOS_GARANTIA_BASE].forEach(drawSeccion);

  return pdf.save();
}

export function nombreArchivoGarantiaCompleta(venta) {
  const partes = ["Certificado_Garantia", venta.fechaVenta || "", limpiarNombreArchivo(venta.cliente) || "cliente", limpiarNombreArchivo(venta.obra)].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadGarantiaCompletaPdf(venta, productos = []) {
  const bytes = await generateGarantiaCompletaPdf(venta, productos);
  downloadBlob(bytes, nombreArchivoGarantiaCompleta(venta), "application/pdf");
}

// ---------- Acta de entrega de mercadería (cierre de entrega de una obra) ----------
// A diferencia del Certificado de Garantía (que es por cotización/venta y habla de la garantía de
// fábrica), esta acta es por OBRA completa (puede juntar aire + cocina + termo, varias
// cotizaciones) y su único objeto es dejar constancia de que el cliente recibió conforme la
// mercadería — no menciona vencimientos de service ni términos y condiciones de garantía.

// Editable por obra (datos.declaracionTexto) — una entrega parcial o con alguna condición
// particular de la obra puede necesitar otra redacción en vez de "recibido en forma completa, sin
// reclamo alguno".
export const TEXTO_ACTA_DECLARACION_DEFAULT =
  "Mediante la firma del presente documento, el abajo firmante declara haber recibido en forma completa y en " +
  "perfectas condiciones la mercadería detallada en esta acta, no teniendo reclamo ni observación alguna que " +
  "formular, y da por cerrada la entrega de mercadería correspondiente a la obra indicada.";

export async function generateActaEntregaPdf(datos, productos = []) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const [logoBytes, firmaBytes] = await Promise.all([
    fetchBytes(`${base}aeon-logo.jpg`),
    obtenerFirmaBytes(),
  ]);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const firmaImg = firmaBytes ? await pdf.embedPng(firmaBytes) : null;

  const lineas = datos.lineas || [];
  const remisiones = datos.remisiones || [];

  const colModelo = 110;
  const colFoto = 45;
  const colCant = 60;
  const colDescripcion = CONTENT_W - colModelo - colFoto - colCant;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 7, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  function drawImageContained(img, cellX, cellTopY, cellW, cellH, pad = 3) {
    const maxW = cellW - pad * 2;
    const maxH = cellH - pad * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const iw = img.width * scale;
    const ih = img.height * scale;
    page.drawImage(img, { x: cellX + cellW / 2 - iw / 2, y: cellTopY - cellH / 2 - ih / 2, width: iw, height: ih });
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 14;

  // Title bar
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = "ACTA DE ENTREGA DE MERCADERÍA";
  const titleW = bold.widthOfTextAtSize(title, 10);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;

  // Cliente / Razón social / Obra / Fecha
  const rowH = 16;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Cliente:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(datos.cliente || "", MARGIN + 70, y - 11, { size: 8 });
  y -= rowH;
  if (datos.razonSocial && datos.razonSocial !== datos.cliente) {
    rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
    text("Razón social:", MARGIN + 4, y - 11, { bold: true, size: 8 });
    text(datos.razonSocial, MARGIN + 70, y - 11, { size: 8 });
    y -= rowH;
  }
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Obra:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(datos.obra || "", MARGIN + 70, y - 11, { size: 8 });
  y -= rowH;
  rect(MARGIN, y - rowH, CONTENT_W, rowH, { border: BORDER });
  text("Fecha de entrega:", MARGIN + 4, y - 11, { bold: true, size: 8 });
  text(fmtFecha(datos.fecha), MARGIN + 100, y - 11, { size: 8 });
  y -= rowH;

  y -= 10;

  // Intro
  const introLines = wrapText(
    font,
    "Quantum Investments S.A. (AEON Home Tech) deja constancia de haber hecho entrega, a conformidad, de la " +
      "totalidad de la mercadería detallada a continuación, correspondiente a la obra indicada arriba.",
    7.5, CONTENT_W
  );
  introLines.forEach((line, i) => text(line, MARGIN, y - i * 10, { size: 7.5, color: MUTED }));
  y -= introLines.length * 10 + 10;

  // Tabla de equipos: Modelo | Foto | Descripción | Cantidad
  ensureSpace(40);
  function drawHeader() {
    const startX = MARGIN;
    rect(startX, y - 18, CONTENT_W, 18, { fill: ACCENT_LIGHT });
    let cx = startX;
    [["Modelo", colModelo], ["Foto", colFoto], ["Descripción", colDescripcion], ["Cantidad entregada", colCant]].forEach(([label, w]) => {
      centerText(label, cx, y, w, 18, { bold: true, color: ACCENT });
      cx += w;
    });
    y -= 18;
  }
  drawHeader();
  for (const l of lineas) {
    const modeloLines = wrapCodigo(font, l.modelo || "", 7.5, colModelo - 8);
    const descLines = wrapText(font, l.descripcion || "", 7.5, colDescripcion - 8);
    const foto = productos.find((p) => p.nombre === l.modelo)?.foto || "";
    const h = Math.max(modeloLines.length * 9 + 7, descLines.length * 9 + 7, foto ? colFoto - 4 : 0, 16);
    ensureSpace(h);
    if (y === PAGE_H - MARGIN) drawHeader();
    rect(MARGIN, y - h, colModelo, h, { border: BORDER });
    const modeloTop = y - (h - modeloLines.length * 9) / 2 - 7;
    modeloLines.forEach((line, i) => text(line, MARGIN + 4, modeloTop - i * 9, { size: 7.5 }));
    rect(MARGIN + colModelo, y - h, colFoto, h, { border: BORDER });
    if (foto) {
      try {
        const img = await embedImagenDataUrl(pdf, foto);
        drawImageContained(img, MARGIN + colModelo, y, colFoto, h);
      } catch (e) { /* skip broken image */ }
    }
    rect(MARGIN + colModelo + colFoto, y - h, colDescripcion, h, { border: BORDER });
    const descTop = y - (h - descLines.length * 9) / 2 - 7;
    descLines.forEach((line, i) => text(line, MARGIN + colModelo + colFoto + 4, descTop - i * 9, { size: 7.5 }));
    rect(MARGIN + colModelo + colFoto + colDescripcion, y - h, colCant, h, { border: BORDER });
    centerText(String(l.cantidad ?? ""), MARGIN + colModelo + colFoto + colDescripcion, y, colCant, h, { size: 7.5 });
    y -= h;
  }

  y -= 14;

  // Remitos de referencia (opcional) — solo para trazabilidad, no afecta la declaración de abajo.
  if (remisiones.length) {
    ensureSpace(14 + remisiones.length * 10);
    text("Remitos de referencia:", MARGIN, y, { bold: true, size: 7.5 });
    y -= 11;
    remisiones.forEach((r) => {
      ensureSpace(10);
      text(`• ${r.remito ? `Remito ${r.remito}` : "Sin N° de remito"} — ${fmtFecha(r.fecha)}`, MARGIN + 4, y, { size: 7.5, color: MUTED });
      y -= 10;
    });
    y -= 8;
  }

  if (datos.observaciones) {
    ensureSpace(20);
    const obsLines = wrapText(font, `Observaciones: ${datos.observaciones}`, 7.5, CONTENT_W);
    obsLines.forEach((line, i) => text(line, MARGIN, y - i * 10, { size: 7.5 }));
    y -= obsLines.length * 10 + 10;
  }

  // Declaración y firmas
  ensureSpace(90);
  const declaracionLines = wrapText(font, datos.declaracionTexto || TEXTO_ACTA_DECLARACION_DEFAULT, 7, CONTENT_W);
  declaracionLines.forEach((line, i) => text(line, MARGIN, y - i * 9, { size: 7, color: MUTED }));
  y -= declaracionLines.length * 9 + 24;

  // La línea de ambas firmas va a la misma altura (y) — el lado AEON usa la firma escaneada (si
  // está disponible), el del cliente queda en blanco para firmar a mano.
  const aeonLineX = PAGE_W - MARGIN - 160;
  const sigTopY = y;
  let firmaH = 0;
  if (firmaImg) {
    const w = 110;
    firmaH = (firmaImg.height / firmaImg.width) * w;
    page.drawImage(firmaImg, { x: aeonLineX + 25, y: sigTopY - firmaH, width: w, height: firmaH });
  }
  y = sigTopY - Math.max(firmaH + 4, 30);

  const clienteLineX = MARGIN;
  page.drawLine({ start: { x: clienteLineX, y }, end: { x: clienteLineX + 200, y }, thickness: 0.5, color: MUTED });
  text("Firma del cliente / representante de la obra", clienteLineX, y - 10, { size: 7.5, color: MUTED });
  text("Aclaración / C.I. N°: ______________________", clienteLineX, y - 22, { size: 7.5, color: MUTED });

  page.drawLine({ start: { x: aeonLineX, y }, end: { x: aeonLineX + 160, y }, thickness: 0.5, color: MUTED });
  y -= 11;
  const nameW = font.widthOfTextAtSize(COMPANY.firmante, 8);
  text(COMPANY.firmante, aeonLineX + 80 - nameW / 2, y, { size: 8 });
  y -= 10;
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, aeonLineX + 80 - razW / 2, y, { size: 7.5 });

  return pdf.save();
}

export function nombreArchivoActaEntrega(datos) {
  const partes = ["Acta_Entrega", datos.fecha || "", limpiarNombreArchivo(datos.cliente) || "cliente", limpiarNombreArchivo(datos.obra)].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadActaEntregaPdf(datos, productos = []) {
  const bytes = await generateActaEntregaPdf(datos, productos);
  downloadBlob(bytes, nombreArchivoActaEntrega(datos), "application/pdf");
}

// ---------- Contrato de provisión de equipos ----------
// Texto tal cual la plantilla vigente (Manual de procedimientos, 01/09/2026): entrega SOLO en
// depósito de AEON, sin flete/transporte a cargo del PROVEEDOR — a diferencia de una plantilla
// anterior que sí lo incluía. Si el día de mañana cambia la política comercial, este es el único
// lugar que hay que tocar.
const MESES_LARGO = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
function fechaEnPalabras(iso) {
  if (!iso) return { dia: "___", mes: "___", anio: "____" };
  const [y, m, d] = iso.split("-").map(Number);
  return { dia: String(d || "___"), mes: MESES_LARGO[(m || 1) - 1] || "___", anio: String(y || "____") };
}

export async function generateContratoPdf(datos) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const [logoBytes, firmaBytes] = await Promise.all([
    fetchBytes(`${base}aeon-logo.jpg`),
    obtenerFirmaBytes(),
  ]);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const firmaImg = firmaBytes ? await pdf.embedPng(firmaBytes) : null;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function drawParrafo(str, opts = {}) {
    const size = opts.size || 8.5;
    const lines = wrapText(font, str, size, CONTENT_W);
    ensureSpace(lines.length * (size + 3) + 4);
    lines.forEach((line) => { text(line, MARGIN, y, { size }); y -= size + 3; });
    y -= 4;
  }
  function drawItem(str, opts = {}) {
    const size = opts.size || 8.5;
    const indent = 12;
    const lines = wrapText(font, str, size, CONTENT_W - indent);
    lines.forEach((line, i) => {
      ensureSpace(size + 3);
      text(i === 0 ? "•" : "", MARGIN, y, { size });
      text(line, MARGIN + indent, y, { size });
      y -= size + 3;
    });
    y -= 2;
  }
  function drawClausula(titulo) {
    ensureSpace(22);
    text(titulo, MARGIN, y, { bold: true, size: 9.5, color: ACCENT });
    y -= 15;
  }

  // Header
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 14;

  const title = "CONTRATO DE PROVISIÓN DE EQUIPOS";
  const titleW = bold.widthOfTextAtSize(title, 10);
  page.drawRectangle({ x: MARGIN, y: y - 18, width: CONTENT_W, height: 18, color: ACCENT });
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18 + 14;

  const { dia, mes, anio } = fechaEnPalabras(datos.fecha);
  const esGs = datos.moneda === "GS";
  const fmtMonto = (n) => (esGs ? fmtGs(n) : fmtNum(n));
  const simbolo = esGs ? "Gs." : "USD";
  const montoTotal = Number(datos.montoTotal) || 0;
  const pctAnticipo = Number(datos.pctAnticipo) || 0;
  const pctSaldo = 100 - pctAnticipo;
  const montoAnticipo = (montoTotal * pctAnticipo) / 100;
  const montoSaldo = montoTotal - montoAnticipo;
  const montoLetras = esGs ? montoEnLetrasGuaranies(montoTotal) : montoEnLetras(montoTotal);
  const pctAnticipoLetras = numeroALetras(pctAnticipo);

  drawParrafo(
    `En la ciudad de Asunción, Capital de la República del Paraguay, a los ${dia} días del mes de ${mes} de ${anio}, ` +
      "conste por el presente contrato privado de PROVISIÓN DE EQUIPOS suscrito entre las partes intervinientes, que " +
      "con el debido reconocimiento de las firmas y rúbricas surtirá efecto de instrumento público conforme a las " +
      "cláusulas siguientes:"
  );

  drawClausula("CLÁUSULA PRIMERA: PARTES INTERVINIENTES.");
  drawParrafo(
    `1.1. – La empresa ${datos.clienteRazonSocial || "[RAZÓN SOCIAL DEL CLIENTE]"}, sociedad debidamente constituida ` +
      `bajo ley paraguaya, con RUC ${datos.clienteRuc || "[RUC CLIENTE]"}, representada por ` +
      `${datos.clienteRepresentante || "[NOMBRE REPRESENTANTE]"}, con C.I. N° ${datos.clienteCi || "[N° C.I.]"}, con ` +
      `domicilio en ${datos.clienteDomicilio || "[DOMICILIO DEL CLIENTE]"}, de esta capital, que en lo sucesivo y para ` +
      "efectos de este contrato se denominará EL COMPRADOR."
  );
  drawParrafo(
    "1.2. – La empresa QUANTUM INVESTMENTS S.A., sociedad debidamente constituida bajo ley paraguaya, con RUC N° " +
      `80116329-3, representada por ${datos.aeonRepresentante || "[NOMBRE REPRESENTANTE AEON]"} con C.I. N° ` +
      `${datos.aeonCi || "[N° C.I.]"} y domicilio en la Calle San Juan XXIII esquina Juan Max Boettner, edificio Park ` +
      "Plaza, piso 11, oficina D, de esta capital, que en lo sucesivo y para efectos del presente contrato se " +
      "denominará EL PROVEEDOR."
  );

  drawClausula("CLÁUSULA SEGUNDA: OBJETO.");
  drawParrafo(
    "En virtud del presente contrato, el PROVEEDOR se compromete y obliga a la provisión de electrodomésticos de la " +
      `marca AEON Home Tech, importados a nombre del PROVEEDOR, con destino a la obra ${datos.obraNombre || "[NOMBRE DE LA OBRA/EDIFICIO]"}, ` +
      `ubicada en ${datos.obraDireccion || "[DIRECCIÓN DE LA OBRA]"} de la ciudad de ${datos.obraCiudad || "[CIUDAD]"} – Paraguay. ` +
      "Los datos de la obra se consignan a efectos de identificación del proyecto y referencia para garantía y service."
  );
  drawParrafo(
    `La entrega de los equipos se realizará en el depósito de EL PROVEEDOR, sito en ${datos.depositoDireccion || "[DIRECCIÓN DEL DEPÓSITO AEON]"}. ` +
      "EL PROVEEDOR no realiza la entrega de los equipos en la obra; el retiro y transporte de la mercadería desde el " +
      "depósito hasta la obra es responsabilidad exclusiva de EL COMPRADOR."
  );

  drawClausula("CLÁUSULA TERCERA: CARACTERÍSTICAS.");
  drawParrafo("Las características de los equipos suministrados acordados se encuentran descritas en el siguiente anexo:");
  drawItem("ANEXO I: Presupuesto detallado de equipos a suministrar por el PROVEEDOR y especificaciones técnicas.");
  drawParrafo("El Anexo forma parte integrante e inseparable del presente contrato.");

  drawClausula("CLÁUSULA CUARTA: PRECIO.");
  drawParrafo(
    "El precio total de los equipos, conforme a las características descritas en la Cláusula Tercera del presente " +
      `contrato y aceptado por ambas partes, es de ${simbolo} ${fmtMonto(montoTotal)} (${montoLetras}). IVA incluido.`
  );
  drawParrafo(
    "Nota: si la operación corresponde a mercadería ya disponible en depósito físico de Aeon y se abona al contado, " +
      "el monto podrá establecerse en Guaraníes.",
    { size: 7.5 }
  );

  drawClausula("CLÁUSULA QUINTA: FORMA DE PAGO.");
  drawParrafo("La forma de pago establecida es la siguiente:");
  drawItem(
    `Un primer pago del ${pctAnticipo}% (${pctAnticipoLetras} por ciento) en concepto de anticipo, a la firma de este ` +
      `contrato, que asciende a ${simbolo} ${fmtMonto(montoAnticipo)}. Este pago es condición necesaria para que el ` +
      "PROVEEDOR confirme el pedido y proceda a iniciar la fabricación de los equipos."
  );
  drawItem(
    `Un segundo y último pago del ${pctSaldo}% restante, que asciende a ${simbolo} ${fmtMonto(montoSaldo)}, abonadero ` +
      `${datos.condicionSaldo || "contra retiro de los equipos en depósito"}.`
  );
  if (datos.incluirMora) {
    drawItem(
      "En caso de que EL COMPRADOR se atrase en alguno de los pagos según lo pactado en este contrato, devengará un " +
        `recargo de ${Number(datos.pctMora) || 0}% por cada día de atraso sobre el monto adeudado, calculado a partir ` +
        `de los ${Number(datos.diasGraciaMora) || 0} días del vencimiento de la factura.`
    );
  }

  drawClausula("CLÁUSULA SEXTA: PLAZO DE ENTREGA.");
  drawParrafo(
    "Salvo casos fortuitos o de fuerza mayor debidamente comprobados por el PROVEEDOR, el plazo para la provisión de " +
      `los electrodomésticos será de ${datos.plazoEntrega || "[PLAZO ESTIMADO]"} a partir de la confirmación del pedido ` +
      "y acreditación del anticipo."
  );
  drawParrafo(
    "En caso de que el PROVEEDOR incumpla el plazo total comprometido en la presente cláusula, dicho incumplimiento " +
      "estará sujeto a una multa del 0,5% por cada día de atraso, sobre el valor total del contrato."
  );
  drawParrafo("Para el cumplimiento de este plazo, el COMPRADOR deberá efectuar los pagos establecidos en la cláusula anterior en tiempo y forma.");

  drawClausula("CLÁUSULA SÉPTIMA: CAUSAS DE FUERZA MAYOR O CASO FORTUITO.");
  drawParrafo(
    "Se entenderá por causas de fuerza mayor aquellos fenómenos de la naturaleza o actos del hombre que escapan al " +
      "control de las partes contratantes, que impidan la normal provisión e instalación de los equipos, tales como: " +
      "terremotos, incendios, inundaciones, epidemias, cuarentenas, actos de gobierno o autoridades públicas " +
      "nacionales o extranjeras — incluyendo el caso en que la aduana, a través de su Departamento de Fiscalización u " +
      "otro, requiera un control diferido inmediato del objeto de la venta una vez arribada al país. Incluye " +
      "tumultos, insurrecciones, conmociones civiles, condiciones climáticas adversas y severas, y otras causas que " +
      "puedan afectar la normal ejecución del contrato."
  );

  drawClausula("CLÁUSULA OCTAVA: AJUSTES PARA CAMBIO DE NORMATIVA VIGENTE.");
  drawParrafo(
    "En caso de que la normativa legal vigente a la fecha de la firma del presente contrato cambie durante el " +
      "periodo de ejecución y afecte los costos tributarios y/o de importación, el COMPRADOR se compromete al pago de " +
      "acuerdo al ajuste correspondiente en la cuota que afecte el costo conforme al cambio normativo. El porcentaje " +
      "de ajuste será fijado de común acuerdo."
  );

  drawClausula("CLÁUSULA NOVENA: GARANTÍA.");
  drawParrafo(
    "Los equipos objeto del presente contrato cuentan con garantía conforme al Certificado de Garantía Aeon Home " +
      "Tech entregado junto con el producto, cuyos términos principales se resumen a continuación:"
  );
  drawItem(
    "Garantía base de un (1) año desde la fecha de entrega/instalación, por defectos de calidad y fabricación. No " +
      "cubre defectos causados por mala instalación o mantenimiento por terceros no autorizados, sobrecargas " +
      "eléctricas o mal uso de los equipos."
  );
  drawItem("Extensible hasta treinta y seis (36) meses desde la entrega, sujeto a la realización de los services oficiales de Aeon antes de los 12 y 24 meses posteriores a la entrega.");
  drawItem(
    "Es responsabilidad del COMPRADOR coordinar dichos services dentro de los plazos establecidos para mantener " +
      "vigente la extensión de garantía. El PROVEEDOR podrá notificar proactivamente los vencimientos, sin que ello " +
      "constituya obligación de seguimiento indefinido."
  );
  drawItem("Para el detalle completo de alcances, exclusiones y procedimiento de reclamo, rige lo establecido en el Certificado de Garantía entregado junto con los equipos.");

  drawClausula("CLÁUSULA DÉCIMA: DOMICILIO.");
  drawParrafo("Para efectos legales, EL PROVEEDOR señala como domicilio legal el siguiente:");
  drawParrafo("QUANTUM INVESTMENTS S.A. — Calle San Juan XXIII esquina Juan Max Boettner, Edificio Park Plaza, piso 11, oficina D — Asunción, Paraguay.");
  drawParrafo("EL COMPRADOR señala como domicilio legal el siguiente:");
  drawParrafo(
    `${datos.clienteRazonSocial || "[RAZÓN SOCIAL CLIENTE]"} — ` +
      `${datos.clienteDomicilio || "[DOMICILIO CLIENTE]"} — Teléfono: ${datos.clienteTelefono || "___"} — ${datos.clienteCiudad || "[CIUDAD]"}, Paraguay.`
  );

  drawClausula("CLÁUSULA DÉCIMA PRIMERA: RETIRO DE MERCADERÍA.");
  drawParrafo(
    "EL PROVEEDOR entrega la mercadería exclusivamente en su depósito. No presta servicio de transporte, flete ni " +
      "entrega en obra, salvo que se acuerde expresamente y por escrito un servicio adicional de traslado, ajeno al " +
      "presente contrato."
  );
  drawParrafo(
    "EL COMPRADOR deberá coordinar el retiro dentro de un plazo razonable desde la notificación de disponibilidad de " +
      "la mercadería. EL PROVEEDOR no se responsabiliza por daños, pérdidas o costos de almacenamiento derivados de " +
      "la demora en el retiro por parte de EL COMPRADOR más allá de dicho plazo."
  );

  drawClausula("CLÁUSULA DÉCIMA SEGUNDA: DERECHOS DE PROPIEDAD.");
  drawParrafo(
    "El COMPRADOR adquirirá la propiedad de los equipos al pagar la última cuota. El PROVEEDOR, si no se cumple el " +
      "pago de alguna de las cuotas establecidas en este documento, podrá retirar el equipo y sus accesorios, " +
      "quedando la o las cuotas ya pagadas en propiedad de la empresa como resarcimiento convencional de los daños y " +
      "perjuicios ocasionados."
  );

  drawClausula("CLÁUSULA DÉCIMA TERCERA: JURISDICCIÓN Y COMPETENCIA.");
  drawParrafo(
    "Las partes expresan que los términos del presente contrato y las obligaciones que de él emergen se encuentran " +
      "sujetas a la jurisdicción de las leyes y autoridades paraguayas. Las partes constituyen legal y realmente sus " +
      "domicilios en los lugares señalados en la Cláusula Décima de este documento, donde serán válidas las " +
      "notificaciones y citaciones judiciales o extrajudiciales practicadas."
  );

  drawClausula("CLÁUSULA DÉCIMA CUARTA: CONCILIACIÓN Y ARBITRAJE.");
  drawParrafo(
    "Las partes intervinientes acuerdan que todo litigio, discrepancia, cuestión o reclamación resultante del " +
      "presente contrato (y anexos), o relacionado con él directa o indirectamente, se resolverá en primera " +
      "instancia por negociaciones directas entre las partes, las cuales tendrán una duración máxima de 15 (quince) " +
      "días. Si las partes concluyen en un acuerdo, celebrarán un Convenio Conciliatorio que será obligatorio para " +
      "las partes."
  );
  drawParrafo(
    "Si las negociaciones directas resultan infructuosas, o una de las partes incumple el Convenio Conciliatorio " +
      "derivado de las negociaciones directas, las diferencias podrán someterse a un arbitraje ante el Centro de " +
      "Arbitraje y Mediación Paraguay de la Cámara Nacional de Comercio y Servicios de Paraguay, que se desarrollará " +
      "en la sede del Centro, de acuerdo con sus normas de procedimiento, ante un tribunal arbitral conformado por " +
      "tres árbitros designados de la lista del Cuerpo Arbitral del Centro, cuyo laudo será definitivo y vinculante " +
      "para las partes. Las partes declaran conocer y aceptar el reglamento vigente, incluso en orden a su régimen " +
      "de gastos y costas, considerándolo parte integrante del presente contrato."
  );

  drawClausula("CLÁUSULA DÉCIMA QUINTA: EFICACIA DEL CONTRATO.");
  drawParrafo("El presente contrato tiene fuerza de ley entre las partes contratantes.");

  drawClausula("CLÁUSULA DÉCIMA SEXTA: CONFORMIDAD Y ACEPTACIÓN.");
  drawParrafo(
    "Las partes declaramos nuestra plena aceptación y absoluta conformidad con todas las cláusulas que anteceden, " +
      "declarando que las mismas corresponden a nuestra fiel y real voluntad, sin haber mediado vicio de " +
      "consentimiento, sometiéndonos a su fiel cumplimiento; las que surtirán su valor legal y eficacia jurídica, por " +
      "lo que firmamos al pie, en 2 (dos) ejemplares de igual tenor y valor, en la fecha estipulada en el " +
      "encabezado del presente contrato en la ciudad de Asunción, Paraguay."
  );

  // Firmas — igual patrón que el certificado de garantía completo: el lado PROVEEDOR ya lleva la
  // firma escaneada (el contrato sale de acá pre-firmado por AEON), el lado COMPRADOR queda en
  // blanco porque la firma del cliente se hace fuera de la app.
  ensureSpace(90);
  y -= 10;
  const compradorLineX = MARGIN;
  const aeonLineX = PAGE_W - MARGIN - 180;
  const sigTopY = y;
  let firmaH = 0;
  if (firmaImg) {
    const w = 110;
    firmaH = (firmaImg.height / firmaImg.width) * w;
    page.drawImage(firmaImg, { x: aeonLineX + 35, y: sigTopY - firmaH, width: w, height: firmaH });
  }
  y = sigTopY - Math.max(firmaH + 4, 30);

  page.drawLine({ start: { x: compradorLineX, y }, end: { x: compradorLineX + 200, y }, thickness: 0.5, color: MUTED });
  text(datos.clienteRepresentante || "", compradorLineX, y - 10, { size: 8 });
  text(datos.clienteRazonSocial || "", compradorLineX, y - 20, { size: 7.5, color: MUTED });
  text("COMPRADOR", compradorLineX, y - 30, { size: 7, color: MUTED });

  page.drawLine({ start: { x: aeonLineX, y }, end: { x: aeonLineX + 180, y }, thickness: 0.5, color: MUTED });
  const nameW = font.widthOfTextAtSize(datos.aeonRepresentante || COMPANY.firmante, 8);
  text(datos.aeonRepresentante || COMPANY.firmante, aeonLineX + 90 - nameW / 2, y - 10, { size: 8 });
  const razW = font.widthOfTextAtSize(COMPANY.razonSocial, 7.5);
  text(COMPANY.razonSocial, aeonLineX + 90 - razW / 2, y - 20, { size: 7.5, color: MUTED });
  const provW = font.widthOfTextAtSize("PROVEEDOR", 7);
  text("PROVEEDOR", aeonLineX + 90 - provW / 2, y - 30, { size: 7, color: MUTED });

  return pdf.save();
}

export function nombreArchivoContrato(datos) {
  const partes = ["Contrato_Provision", datos.fecha || "", limpiarNombreArchivo(datos.clienteRazonSocial) || "cliente", limpiarNombreArchivo(datos.obraNombre)].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadContratoPdf(datos) {
  const bytes = await generateContratoPdf(datos);
  downloadBlob(bytes, nombreArchivoContrato(datos), "application/pdf");
}

// ---------- Contrato en Word (para que el cliente complete sus propios datos a mano) ----------
// El Word fuerza estos campos a blanco sin importar lo que ya tenga el formulario — el cliente a
// veces no los tiene cargados Gastón al armar el contrato, así que se le manda en blanco para que
// los complete él mismo y después los suba de vuelta a la app.
const CAMPOS_COMPRADOR_BLANCO = [
  "clienteRazonSocial", "clienteRuc", "clienteRepresentante", "clienteCi", "clienteDomicilio",
  "clienteTelefono", "clienteCiudad", "obraNombre", "obraDireccion", "obraCiudad",
];

export const ETIQUETAS_CAMPOS_CONTRATO = {
  clienteRazonSocial: "razón social",
  clienteRuc: "RUC",
  clienteRepresentante: "representante",
  clienteCi: "C.I.",
  clienteDomicilio: "domicilio",
  clienteTelefono: "teléfono",
  clienteCiudad: "ciudad del cliente",
  obraNombre: "nombre de la obra",
  obraDireccion: "dirección de la obra",
  obraCiudad: "ciudad de la obra",
};

export async function generateContratoWordBlob(datos) {
  const d = { ...datos };
  for (const campo of CAMPOS_COMPRADOR_BLANCO) d[campo] = "";

  const { dia, mes, anio } = fechaEnPalabras(d.fecha);
  const esGs = d.moneda === "GS";
  const fmtMonto = (n) => (esGs ? fmtGs(n) : fmtNum(n));
  const simbolo = esGs ? "Gs." : "USD";
  const montoTotal = Number(d.montoTotal) || 0;
  const pctAnticipo = Number(d.pctAnticipo) || 0;
  const pctSaldo = 100 - pctAnticipo;
  const montoAnticipo = (montoTotal * pctAnticipo) / 100;
  const montoSaldo = montoTotal - montoAnticipo;
  const montoLetras = esGs ? montoEnLetrasGuaranies(montoTotal) : montoEnLetras(montoTotal);
  const pctAnticipoLetras = numeroALetras(pctAnticipo);

  const clausula = (titulo) =>
    new Paragraph({ spacing: { before: 240, after: 120 }, children: [new TextRun({ text: titulo, bold: true })] });
  const parrafo = (textoParrafo, opts = {}) =>
    new Paragraph({
      spacing: { after: 160 },
      bullet: opts.bullet ? { level: 0 } : undefined,
      children: [new TextRun({ text: textoParrafo, italics: !!opts.italic, size: opts.size })],
    });

  const children = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [new TextRun({ text: "CONTRATO DE PROVISIÓN DE EQUIPOS", bold: true, size: 28 })],
    }),
    parrafo(
      `En la ciudad de Asunción, Capital de la República del Paraguay, a los ${dia} días del mes de ${mes} de ${anio}, ` +
        "conste por el presente contrato privado de PROVISIÓN DE EQUIPOS suscrito entre las partes intervinientes, que " +
        "con el debido reconocimiento de las firmas y rúbricas surtirá efecto de instrumento público conforme a las " +
        "cláusulas siguientes:"
    ),

    clausula("CLÁUSULA PRIMERA: PARTES INTERVINIENTES."),
    parrafo(
      `1.1. – La empresa ${d.clienteRazonSocial || "[RAZÓN SOCIAL DEL CLIENTE]"}, sociedad debidamente constituida ` +
        `bajo ley paraguaya, con RUC ${d.clienteRuc || "[RUC CLIENTE]"}, representada por ` +
        `${d.clienteRepresentante || "[NOMBRE REPRESENTANTE]"}, con C.I. N° ${d.clienteCi || "[N° C.I.]"}, con ` +
        `domicilio en ${d.clienteDomicilio || "[DOMICILIO DEL CLIENTE]"}, de esta capital, que en lo sucesivo y para ` +
        "efectos de este contrato se denominará EL COMPRADOR."
    ),
    parrafo(
      "1.2. – La empresa QUANTUM INVESTMENTS S.A., sociedad debidamente constituida bajo ley paraguaya, con RUC N° " +
        `80116329-3, representada por ${d.aeonRepresentante || "[NOMBRE REPRESENTANTE AEON]"} con C.I. N° ` +
        `${d.aeonCi || "[N° C.I.]"} y domicilio en la Calle San Juan XXIII esquina Juan Max Boettner, edificio Park ` +
        "Plaza, piso 11, oficina D, de esta capital, que en lo sucesivo y para efectos del presente contrato se " +
        "denominará EL PROVEEDOR."
    ),

    clausula("CLÁUSULA SEGUNDA: OBJETO."),
    parrafo(
      "En virtud del presente contrato, el PROVEEDOR se compromete y obliga a la provisión de electrodomésticos de la " +
        `marca AEON Home Tech, importados a nombre del PROVEEDOR, con destino a la obra ${d.obraNombre || "[NOMBRE DE LA OBRA/EDIFICIO]"}, ` +
        `ubicada en ${d.obraDireccion || "[DIRECCIÓN DE LA OBRA]"} de la ciudad de ${d.obraCiudad || "[CIUDAD]"} – Paraguay. ` +
        "Los datos de la obra se consignan a efectos de identificación del proyecto y referencia para garantía y service."
    ),
    parrafo(
      `La entrega de los equipos se realizará en el depósito de EL PROVEEDOR, sito en ${d.depositoDireccion || "[DIRECCIÓN DEL DEPÓSITO AEON]"}. ` +
        "EL PROVEEDOR no realiza la entrega de los equipos en la obra; el retiro y transporte de la mercadería desde el " +
        "depósito hasta la obra es responsabilidad exclusiva de EL COMPRADOR."
    ),

    clausula("CLÁUSULA TERCERA: CARACTERÍSTICAS."),
    parrafo("Las características de los equipos suministrados acordados se encuentran descritas en el siguiente anexo:"),
    parrafo("ANEXO I: Presupuesto detallado de equipos a suministrar por el PROVEEDOR y especificaciones técnicas.", { bullet: true }),
    parrafo("El Anexo forma parte integrante e inseparable del presente contrato."),

    clausula("CLÁUSULA CUARTA: PRECIO."),
    parrafo(
      "El precio total de los equipos, conforme a las características descritas en la Cláusula Tercera del presente " +
        `contrato y aceptado por ambas partes, es de ${simbolo} ${fmtMonto(montoTotal)} (${montoLetras}). IVA incluido.`
    ),
    parrafo(
      "Nota: si la operación corresponde a mercadería ya disponible en depósito físico de Aeon y se abona al contado, " +
        "el monto podrá establecerse en Guaraníes.",
      { italic: true, size: 18 }
    ),

    clausula("CLÁUSULA QUINTA: FORMA DE PAGO."),
    parrafo("La forma de pago establecida es la siguiente:"),
    parrafo(
      `Un primer pago del ${pctAnticipo}% (${pctAnticipoLetras} por ciento) en concepto de anticipo, a la firma de este ` +
        `contrato, que asciende a ${simbolo} ${fmtMonto(montoAnticipo)}. Este pago es condición necesaria para que el ` +
        "PROVEEDOR confirme el pedido y proceda a iniciar la fabricación de los equipos.",
      { bullet: true }
    ),
    parrafo(
      `Un segundo y último pago del ${pctSaldo}% restante, que asciende a ${simbolo} ${fmtMonto(montoSaldo)}, abonadero ` +
        `${d.condicionSaldo || "contra retiro de los equipos en depósito"}.`,
      { bullet: true }
    ),
  ];

  if (d.incluirMora) {
    children.push(
      parrafo(
        "En caso de que EL COMPRADOR se atrase en alguno de los pagos según lo pactado en este contrato, devengará un " +
          `recargo de ${Number(d.pctMora) || 0}% por cada día de atraso sobre el monto adeudado, calculado a partir ` +
          `de los ${Number(d.diasGraciaMora) || 0} días del vencimiento de la factura.`,
        { bullet: true }
      )
    );
  }

  children.push(
    clausula("CLÁUSULA SEXTA: PLAZO DE ENTREGA."),
    parrafo(
      "Salvo casos fortuitos o de fuerza mayor debidamente comprobados por el PROVEEDOR, el plazo para la provisión de " +
        `los electrodomésticos será de ${d.plazoEntrega || "[PLAZO ESTIMADO]"} a partir de la confirmación del pedido ` +
        "y acreditación del anticipo."
    ),
    parrafo(
      "En caso de que el PROVEEDOR incumpla el plazo total comprometido en la presente cláusula, dicho incumplimiento " +
        "estará sujeto a una multa del 0,5% por cada día de atraso, sobre el valor total del contrato."
    ),
    parrafo("Para el cumplimiento de este plazo, el COMPRADOR deberá efectuar los pagos establecidos en la cláusula anterior en tiempo y forma."),

    clausula("CLÁUSULA SÉPTIMA: CAUSAS DE FUERZA MAYOR O CASO FORTUITO."),
    parrafo(
      "Se entenderá por causas de fuerza mayor aquellos fenómenos de la naturaleza o actos del hombre que escapan al " +
        "control de las partes contratantes, que impidan la normal provisión e instalación de los equipos, tales como: " +
        "terremotos, incendios, inundaciones, epidemias, cuarentenas, actos de gobierno o autoridades públicas " +
        "nacionales o extranjeras — incluyendo el caso en que la aduana, a través de su Departamento de Fiscalización u " +
        "otro, requiera un control diferido inmediato del objeto de la venta una vez arribada al país. Incluye " +
        "tumultos, insurrecciones, conmociones civiles, condiciones climáticas adversas y severas, y otras causas que " +
        "puedan afectar la normal ejecución del contrato."
    ),

    clausula("CLÁUSULA OCTAVA: AJUSTES PARA CAMBIO DE NORMATIVA VIGENTE."),
    parrafo(
      "En caso de que la normativa legal vigente a la fecha de la firma del presente contrato cambie durante el " +
        "periodo de ejecución y afecte los costos tributarios y/o de importación, el COMPRADOR se compromete al pago de " +
        "acuerdo al ajuste correspondiente en la cuota que afecte el costo conforme al cambio normativo. El porcentaje " +
        "de ajuste será fijado de común acuerdo."
    ),

    clausula("CLÁUSULA NOVENA: GARANTÍA."),
    parrafo(
      "Los equipos objeto del presente contrato cuentan con garantía conforme al Certificado de Garantía Aeon Home " +
        "Tech entregado junto con el producto, cuyos términos principales se resumen a continuación:"
    ),
    parrafo(
      "Garantía base de un (1) año desde la fecha de entrega/instalación, por defectos de calidad y fabricación. No " +
        "cubre defectos causados por mala instalación o mantenimiento por terceros no autorizados, sobrecargas " +
        "eléctricas o mal uso de los equipos.",
      { bullet: true }
    ),
    parrafo(
      "Extensible hasta treinta y seis (36) meses desde la entrega, sujeto a la realización de los services oficiales de Aeon antes de los 12 y 24 meses posteriores a la entrega.",
      { bullet: true }
    ),
    parrafo(
      "Es responsabilidad del COMPRADOR coordinar dichos services dentro de los plazos establecidos para mantener " +
        "vigente la extensión de garantía. El PROVEEDOR podrá notificar proactivamente los vencimientos, sin que ello " +
        "constituya obligación de seguimiento indefinido.",
      { bullet: true }
    ),
    parrafo(
      "Para el detalle completo de alcances, exclusiones y procedimiento de reclamo, rige lo establecido en el Certificado de Garantía entregado junto con los equipos.",
      { bullet: true }
    ),

    clausula("CLÁUSULA DÉCIMA: DOMICILIO."),
    parrafo("Para efectos legales, EL PROVEEDOR señala como domicilio legal el siguiente:"),
    parrafo("QUANTUM INVESTMENTS S.A. — Calle San Juan XXIII esquina Juan Max Boettner, Edificio Park Plaza, piso 11, oficina D — Asunción, Paraguay."),
    parrafo("EL COMPRADOR señala como domicilio legal el siguiente:"),
    parrafo(
      `${d.clienteRazonSocial || "[RAZÓN SOCIAL CLIENTE]"} — ` +
        `${d.clienteDomicilio || "[DOMICILIO CLIENTE]"} — Teléfono: ${d.clienteTelefono || "___"} — ${d.clienteCiudad || "[CIUDAD]"}, Paraguay.`
    ),

    clausula("CLÁUSULA DÉCIMA PRIMERA: RETIRO DE MERCADERÍA."),
    parrafo(
      "EL PROVEEDOR entrega la mercadería exclusivamente en su depósito. No presta servicio de transporte, flete ni " +
        "entrega en obra, salvo que se acuerde expresamente y por escrito un servicio adicional de traslado, ajeno al " +
        "presente contrato."
    ),
    parrafo(
      "EL COMPRADOR deberá coordinar el retiro dentro de un plazo razonable desde la notificación de disponibilidad de " +
        "la mercadería. EL PROVEEDOR no se responsabiliza por daños, pérdidas o costos de almacenamiento derivados de " +
        "la demora en el retiro por parte de EL COMPRADOR más allá de dicho plazo."
    ),

    clausula("CLÁUSULA DÉCIMA SEGUNDA: DERECHOS DE PROPIEDAD."),
    parrafo(
      "El COMPRADOR adquirirá la propiedad de los equipos al pagar la última cuota. El PROVEEDOR, si no se cumple el " +
        "pago de alguna de las cuotas establecidas en este documento, podrá retirar el equipo y sus accesorios, " +
        "quedando la o las cuotas ya pagadas en propiedad de la empresa como resarcimiento convencional de los daños y " +
        "perjuicios ocasionados."
    ),

    clausula("CLÁUSULA DÉCIMA TERCERA: JURISDICCIÓN Y COMPETENCIA."),
    parrafo(
      "Las partes expresan que los términos del presente contrato y las obligaciones que de él emergen se encuentran " +
        "sujetas a la jurisdicción de las leyes y autoridades paraguayas. Las partes constituyen legal y realmente sus " +
        "domicilios en los lugares señalados en la Cláusula Décima de este documento, donde serán válidas las " +
        "notificaciones y citaciones judiciales o extrajudiciales practicadas."
    ),

    clausula("CLÁUSULA DÉCIMA CUARTA: CONCILIACIÓN Y ARBITRAJE."),
    parrafo(
      "Las partes intervinientes acuerdan que todo litigio, discrepancia, cuestión o reclamación resultante del " +
        "presente contrato (y anexos), o relacionado con él directa o indirectamente, se resolverá en primera " +
        "instancia por negociaciones directas entre las partes, las cuales tendrán una duración máxima de 15 (quince) " +
        "días. Si las partes concluyen en un acuerdo, celebrarán un Convenio Conciliatorio que será obligatorio para " +
        "las partes."
    ),
    parrafo(
      "Si las negociaciones directas resultan infructuosas, o una de las partes incumple el Convenio Conciliatorio " +
        "derivado de las negociaciones directas, las diferencias podrán someterse a un arbitraje ante el Centro de " +
        "Arbitraje y Mediación Paraguay de la Cámara Nacional de Comercio y Servicios de Paraguay, que se desarrollará " +
        "en la sede del Centro, de acuerdo con sus normas de procedimiento, ante un tribunal arbitral conformado por " +
        "tres árbitros designados de la lista del Cuerpo Arbitral del Centro, cuyo laudo será definitivo y vinculante " +
        "para las partes. Las partes declaran conocer y aceptar el reglamento vigente, incluso en orden a su régimen " +
        "de gastos y costas, considerándolo parte integrante del presente contrato."
    ),

    clausula("CLÁUSULA DÉCIMA QUINTA: EFICACIA DEL CONTRATO."),
    parrafo("El presente contrato tiene fuerza de ley entre las partes contratantes."),

    clausula("CLÁUSULA DÉCIMA SEXTA: CONFORMIDAD Y ACEPTACIÓN."),
    parrafo(
      "Las partes declaramos nuestra plena aceptación y absoluta conformidad con todas las cláusulas que anteceden, " +
        "declarando que las mismas corresponden a nuestra fiel y real voluntad, sin haber mediado vicio de " +
        "consentimiento, sometiéndonos a su fiel cumplimiento; las que surtirán su valor legal y eficacia jurídica, por " +
        "lo que firmamos al pie, en 2 (dos) ejemplares de igual tenor y valor, en la fecha estipulada en el " +
        "encabezado del presente contrato en la ciudad de Asunción, Paraguay."
    ),

    new Paragraph({ spacing: { before: 480, after: 120 }, children: [new TextRun("_________________________")] }),
    new Paragraph({ children: [new TextRun(d.clienteRepresentante || "")] }),
    new Paragraph({ children: [new TextRun(d.clienteRazonSocial || "")] }),
    new Paragraph({ spacing: { after: 360 }, children: [new TextRun({ text: "COMPRADOR", size: 16 })] }),

    new Paragraph({ spacing: { after: 120 }, children: [new TextRun("_________________________")] }),
    new Paragraph({ children: [new TextRun(d.aeonRepresentante || COMPANY.firmante)] }),
    new Paragraph({ children: [new TextRun(COMPANY.razonSocial)] }),
    new Paragraph({ children: [new TextRun({ text: "PROVEEDOR", size: 16 })] })
  );

  const doc = new Document({ sections: [{ properties: {}, children }] });
  return Packer.toBlob(doc);
}

export async function downloadContratoWord(datos) {
  const blob = await generateContratoWordBlob(datos);
  const nombre = nombreArchivoContrato(datos).replace(/\.pdf$/i, ".docx");
  downloadBlob(blob, nombre, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
}

// ---------- Importar el Word que devuelve el cliente completado ----------
function decodeEntidadesHtml(s) {
  const ta = document.createElement("textarea");
  ta.innerHTML = s;
  return ta.value;
}
function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
// Busca la PRIMERA ocurrencia de "antes...(valor)...después" — alcanza para desambiguar
// "representada por"/"con C.I. N°", que aparecen tanto para el comprador (cláusula 1.1, antes en
// el documento) como para AEON (cláusula 1.2, después), sin tener que acotar el texto a buscar.
function extraerAncla(texto, antes, despues) {
  const re = new RegExp(escapeRegExp(antes) + "([\\s\\S]*?)" + escapeRegExp(despues), "i");
  const m = texto.match(re);
  return m ? m[1].trim() : "";
}
const PLACEHOLDERS_CONTRATO_WORD = new Set([
  "[RAZÓN SOCIAL DEL CLIENTE]", "[RAZÓN SOCIAL CLIENTE]", "[RUC CLIENTE]", "[NOMBRE REPRESENTANTE]",
  "[N° C.I.]", "[DOMICILIO DEL CLIENTE]", "[DOMICILIO CLIENTE]", "[NOMBRE DE LA OBRA/EDIFICIO]",
  "[DIRECCIÓN DE LA OBRA]", "[CIUDAD]", "___", "",
]);

export async function parseContratoWordDocx(arrayBuffer) {
  const extraido = {};
  const noLeidos = [];
  const marcarOk = (campo, valor) => {
    if (!PLACEHOLDERS_CONTRATO_WORD.has((valor || "").trim())) extraido[campo] = valor.trim();
    else noLeidos.push(campo);
  };

  const zip = await JSZip.loadAsync(arrayBuffer);
  const entry = zip.file("word/document.xml");
  if (!entry) return { datos: {}, noLeidos: Object.keys(ETIQUETAS_CAMPOS_CONTRATO) };
  const xml = await entry.async("string");
  const plano = decodeEntidadesHtml(xml.replace(/<\/w:p>/g, "\n").replace(/<[^>]+>/g, "")).replace(/\s+/g, " ").trim();

  marcarOk("clienteRazonSocial", extraerAncla(plano, "La empresa ", ", sociedad debidamente constituida"));
  marcarOk("clienteRuc", extraerAncla(plano, "con RUC ", ", representada por"));
  marcarOk("clienteRepresentante", extraerAncla(plano, "representada por ", ", con C.I. N°"));
  marcarOk("clienteCi", extraerAncla(plano, "con C.I. N° ", ", con domicilio en"));
  marcarOk("clienteDomicilio", extraerAncla(plano, "con domicilio en ", ", de esta capital"));
  marcarOk("obraNombre", extraerAncla(plano, "con destino a la obra ", ", ubicada en"));
  marcarOk("obraDireccion", extraerAncla(plano, "ubicada en ", " de la ciudad de"));

  const mCiudadObra = plano.match(/de la ciudad de ([\s\S]*?)[-–—]\s*Paraguay\./i);
  marcarOk("obraCiudad", mCiudadObra ? mCiudadObra[1] : "");

  const mTelefono = plano.match(/Teléfono:\s*([\s\S]*?)[-–—]/i);
  marcarOk("clienteTelefono", mTelefono ? mTelefono[1] : "");

  const mCiudadCliente = plano.match(/Teléfono:[\s\S]*?[-–—]\s*([\s\S]*?),\s*Paraguay\./i);
  marcarOk("clienteCiudad", mCiudadCliente ? mCiudadCliente[1] : "");

  return { datos: extraido, noLeidos };
}

// ---------- Reporte de muestras (declaración mensual para el seguro) ----------
// `filas`: [{ modelo, codigo, cantidad, sinMarca, valorUnitario }]
export async function generateReporteMuestrasPdf(filas, fecha) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const colModelo = 190;
  const colCodigo = 75;
  const colMarca = 60;
  const colCant = 40;
  const colValorUnit = 80;
  const colValorTotal = CONTENT_W - colModelo - colCodigo - colMarca - colCant - colValorUnit;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 6.5, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }

  // Header (membrete)
  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  text("Fecha:", PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fmtFecha(fecha), PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });

  y -= 14;

  // Title bar
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const title = "REPORTE DE MUESTRAS — DECLARACIÓN PARA SEGURO";
  const titleW = bold.widthOfTextAtSize(title, 9.5);
  text(title, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 9.5, color: WHITE });
  y -= 18;
  y -= 6;

  function drawHeader() {
    rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    const headers = [
      ["Modelo", colModelo], ["Código", colCodigo], ["Marca", colMarca],
      ["Cant.", colCant], ["Valor unit. U$S", colValorUnit], ["Valor total U$S", colValorTotal],
    ];
    headers.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 6.5);
      text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
      cx += w;
    });
    y -= 20;
  }
  drawHeader();

  let totalCant = 0;
  let totalValor = 0;
  for (const f of filas) {
    const rowH = 18;
    ensureSpace(rowH + 20);
    if (y === PAGE_H - MARGIN) drawHeader();

    const cant = Number(f.cantidad) || 0;
    const valorUnit = Number(f.valorUnitario) || 0;
    const valorTotal = cant * valorUnit;
    totalCant += cant;
    totalValor += valorTotal;

    let cx = MARGIN;
    rect(cx, y - rowH, colModelo, rowH, { border: BORDER });
    text(f.modelo || "", cx + 3, y - rowH / 2 - 3, { size: 6.5 });
    cx += colModelo;

    rect(cx, y - rowH, colCodigo, rowH, { border: BORDER });
    centerText(f.codigo || "", cx, y, colCodigo, rowH);
    cx += colCodigo;

    rect(cx, y - rowH, colMarca, rowH, { border: BORDER });
    centerText(f.sinMarca ? "Sin marca" : "Con marca", cx, y, colMarca, rowH, { size: 6 });
    cx += colMarca;

    rect(cx, y - rowH, colCant, rowH, { border: BORDER });
    centerText(String(cant), cx, y, colCant, rowH);
    cx += colCant;

    rect(cx, y - rowH, colValorUnit, rowH, { border: BORDER });
    centerText(valorUnit ? `U$S ${fmtNum(valorUnit)}` : "—", cx, y, colValorUnit, rowH, { size: 6 });
    cx += colValorUnit;

    rect(cx, y - rowH, colValorTotal, rowH, { border: BORDER });
    centerText(valorTotal ? `U$S ${fmtNum(valorTotal)}` : "—", cx, y, colValorTotal, rowH, { size: 6 });

    y -= rowH;
  }

  ensureSpace(50);
  const colLabelTotal = CONTENT_W - colValorTotal;
  rect(MARGIN, y - 18, colLabelTotal, 18, { fill: ACCENT_LIGHT });
  text(`Total: ${totalCant} unidad(es)`, MARGIN + 4, y - 12, { bold: true, size: 8, color: ACCENT });
  rect(MARGIN + colLabelTotal, y - 18, colValorTotal, 18, { fill: ACCENT_LIGHT });
  const totalStr = `U$S ${fmtNum(totalValor)}`;
  text(totalStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalStr, 8), y - 12, { bold: true, size: 8, color: ACCENT });
  y -= 26;

  ensureSpace(30);
  text("Firma:", MARGIN, y, { bold: true, size: 8 });
  y -= 20;
  text(`${COMPANY.firmante} — ${COMPANY.ruc}`, MARGIN, y, { size: 7.5, color: MUTED });

  return pdf.save();
}

export function nombreArchivoReporteMuestras(fecha) {
  return `Reporte_Muestras_Seguro_${fecha || ""}.pdf`;
}

export async function downloadReporteMuestrasPdf(filas, fecha) {
  const bytes = await generateReporteMuestrasPdf(filas, fecha);
  downloadBlob(bytes, nombreArchivoReporteMuestras(fecha), "application/pdf");
}

// ---------- Reporte de mercadería física en Paraguay (para Seguro) ----------
// `filas`: [{ categoria, modelo, cantidad, valorUnitario }]
export async function generateReporteFisicoPdf(filas, fecha, titulo) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const colCategoria = 65;
  const colEquipo = 125;
  const colModelo = 155;
  const colCant = 30;
  const colValorUnit = 60;
  const colValorTotal = CONTENT_W - colCategoria - colEquipo - colModelo - colCant - colValorUnit;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 6.5, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }

  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  text("Fecha:", PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fmtFecha(fecha), PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });

  y -= 14;

  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const tituloTexto = titulo || "REPORTE DE MERCADERÍA FÍSICA EN PARAGUAY";
  const titleW = bold.widthOfTextAtSize(tituloTexto, 9.5);
  text(tituloTexto, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 9.5, color: WHITE });
  y -= 18;
  y -= 6;

  function drawHeader() {
    rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    const headers = [
      ["Categoría", colCategoria], ["Equipo", colEquipo], ["Modelo", colModelo], ["Cant.", colCant],
      ["Valor unit. U$S", colValorUnit], ["Valor total U$S", colValorTotal],
    ];
    headers.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 6.5);
      text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
      cx += w;
    });
    y -= 20;
  }
  drawHeader();

  let totalCant = 0;
  let totalValor = 0;
  for (const f of filas) {
    const rowH = 18;
    ensureSpace(rowH + 20);
    if (y === PAGE_H - MARGIN) drawHeader();

    const cant = Number(f.cantidad) || 0;
    const valorUnit = Number(f.valorUnitario) || 0;
    const valorTotal = cant * valorUnit;
    totalCant += cant;
    totalValor += valorTotal;

    let cx = MARGIN;
    rect(cx, y - rowH, colCategoria, rowH, { border: BORDER });
    centerText(f.categoriaReal || "—", cx, y, colCategoria, rowH, { size: 6 });
    cx += colCategoria;

    rect(cx, y - rowH, colEquipo, rowH, { border: BORDER });
    text(f.tipoEquipo || "—", cx + 3, y - rowH / 2 - 3, { size: 6 });
    cx += colEquipo;

    rect(cx, y - rowH, colModelo, rowH, { border: BORDER });
    text(f.modelo || "", cx + 3, y - rowH / 2 - 3, { size: 6.5 });
    cx += colModelo;

    rect(cx, y - rowH, colCant, rowH, { border: BORDER });
    centerText(String(cant), cx, y, colCant, rowH);
    cx += colCant;

    rect(cx, y - rowH, colValorUnit, rowH, { border: BORDER });
    centerText(valorUnit ? `U$S ${fmtNum(valorUnit)}` : "—", cx, y, colValorUnit, rowH, { size: 6 });
    cx += colValorUnit;

    rect(cx, y - rowH, colValorTotal, rowH, { border: BORDER });
    centerText(valorTotal ? `U$S ${fmtNum(valorTotal)}` : "—", cx, y, colValorTotal, rowH, { size: 6 });

    y -= rowH;
  }

  ensureSpace(30);
  const colLabelTotal = CONTENT_W - colValorTotal;
  rect(MARGIN, y - 18, colLabelTotal, 18, { fill: ACCENT_LIGHT });
  text(`Total: ${totalCant} unidad(es)`, MARGIN + 4, y - 12, { bold: true, size: 8, color: ACCENT });
  rect(MARGIN + colLabelTotal, y - 18, colValorTotal, 18, { fill: ACCENT_LIGHT });
  const totalStr = `U$S ${fmtNum(totalValor)}`;
  text(totalStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalStr, 8), y - 12, { bold: true, size: 8, color: ACCENT });

  return pdf.save();
}

export function nombreArchivoReporteFisico(fecha) {
  return `Reporte_Seguro_Paraguay_${fecha || ""}.pdf`;
}

export async function downloadReporteFisicoPdf(filas, fecha, titulo) {
  const bytes = await generateReporteFisicoPdf(filas, fecha, titulo);
  downloadBlob(bytes, nombreArchivoReporteFisico(fecha), "application/pdf");
}

// ---------- Armado de combinaciones ----------
// Apaisado (no vertical) porque son 9 columnas — una por cada línea del pedido del cliente, en
// su mismo orden, para poder imprimir y comparar celda por celda contra el Excel original.
const AC_PAGE_W = 841.89;
const AC_PAGE_H = 595.28;
const AC_MARGIN = 30;
const AC_CONTENT_W = AC_PAGE_W - AC_MARGIN * 2;

export async function generateArmadoCombinacionPdf(armado) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const cols = [
    { key: "nivel", label: "Nivel", w: 48 },
    { key: "ubicacion", label: "Ubicación", w: 75 },
    { key: "capacidad", label: "Capacidad", w: 45 },
    { key: "tipoOriginal", label: "Tipo (cliente)", w: 85 },
    { key: "cantidad", label: "Cant.", w: 26 },
    { key: "repeticiones", label: "Rep.", w: 26 },
    { key: "cantidadTotal", label: "Cant. total", w: 42 },
    { key: "equipo", label: "Equipo AEON", w: 105 },
    { key: "grupo", label: "Grupo / exterior compartido", w: 120 },
    { key: "notas", label: "Notas", w: 0 },
  ];
  const fixedW = cols.slice(0, -1).reduce((acc, c) => acc + c.w, 0);
  cols[cols.length - 1].w = AC_CONTENT_W - fixedW;

  let page = pdf.addPage([AC_PAGE_W, AC_PAGE_H]);
  let y = AC_PAGE_H - AC_MARGIN;

  function newPage() { page = pdf.addPage([AC_PAGE_W, AC_PAGE_H]); y = AC_PAGE_H - AC_MARGIN; }
  function ensureSpace(h) { if (y - h < AC_MARGIN) newPage(); }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 7, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }

  if (logoImg) {
    const w = 75;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: AC_MARGIN, y: y - h, width: w, height: h });
  }
  text(COMPANY.razonSocial, AC_MARGIN + 85, y - 10, { bold: true, size: 9 });
  text(`Cliente: ${armado.cliente || "—"}`, AC_MARGIN + 85, y - 22, { size: 8 });
  text(`Obra: ${armado.obra || "—"}`, AC_MARGIN + 85, y - 33, { size: 8 });
  const fechaStr = `Fecha: ${fmtFecha(armado.fecha)}`;
  text(fechaStr, AC_PAGE_W - AC_MARGIN - bold.widthOfTextAtSize(fechaStr, 8), y - 10, { size: 8 });
  y -= 48;

  rect(AC_MARGIN, y - 18, AC_CONTENT_W, 18, { fill: ACCENT });
  const titulo = `ARMADO DE COMBINACIONES${armado.categoria ? " — " + armado.categoria : ""}`;
  const titleW = bold.widthOfTextAtSize(titulo, 10);
  text(titulo, AC_MARGIN + AC_CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;
  y -= 8;

  function drawHeader() {
    rect(AC_MARGIN, y - 16, AC_CONTENT_W, 16, { fill: ACCENT_LIGHT });
    let cx = AC_MARGIN;
    cols.forEach((c) => {
      const lw = bold.widthOfTextAtSize(c.label, 6.5);
      text(c.label, cx + c.w / 2 - lw / 2, y - 11, { bold: true, size: 6.5, color: ACCENT });
      cx += c.w;
    });
    y -= 16;
  }
  drawHeader();

  const filas = armado.filas || [];
  for (const f of filas) {
    const values = {
      nivel: f.nivel || "",
      ubicacion: f.ubicacion || "",
      capacidad: f.capacidad || "",
      tipoOriginal: f.tipoOriginal || "",
      cantidad: String(f.cantidad ?? ""),
      repeticiones: `×${f.repeticiones ?? ""}`,
      cantidadTotal: String((Number(f.cantidad) || 0) * (Number(f.repeticiones) || 0)),
      equipo: `${f.cantidad ?? ""}× ${f.equipoCodigo || ""}`,
      grupo: !f.grupo ? "— sin combinar" : !f.exteriorCodigo ? f.grupo
        : `${f.grupo} — Ext: ${Number(f.exteriorCantidad) || 1}× ${f.exteriorCodigo} (×${f.repeticiones} rep = ${(Number(f.exteriorCantidad) || 1) * (Number(f.repeticiones) || 0)} u.)`,
      notas: `${f.validacionPendiente ? "(Sujeto a validación — ver nota al pie) " : ""}${f.notas || ""}`,
    };
    const wrapped = {};
    let maxLines = 1;
    for (const c of cols) {
      const lines = wrapText(font, values[c.key], 6.5, c.w - 6);
      wrapped[c.key] = lines;
      maxLines = Math.max(maxLines, lines.length);
    }
    const rowH = Math.max(maxLines * 8 + 4, 16);
    ensureSpace(rowH + 20);
    if (y === AC_PAGE_H - AC_MARGIN) drawHeader();

    if (f.validacionPendiente) rect(AC_MARGIN, y - rowH, AC_CONTENT_W, rowH, { fill: rgb(0xfe / 255, 0xf3 / 255, 0xc7 / 255) });
    else if (f.esAgregado) rect(AC_MARGIN, y - rowH, AC_CONTENT_W, rowH, { fill: rgb(0xe8 / 255, 0xf1 / 255, 0xfc / 255) });
    let cx = AC_MARGIN;
    for (const c of cols) {
      rect(cx, y - rowH, c.w, rowH, { border: BORDER });
      const lines = wrapped[c.key];
      const blockH = lines.length * 8;
      const top = y - (rowH - blockH) / 2 - 6;
      lines.forEach((line, i) => text(line, cx + 3, top - i * 8, { size: 6.5 }));
      cx += c.w;
    }
    y -= rowH;
  }

  // Total de equipos de la cotización — suma todas las filas por igual (los exteriores ya
  // tienen su propia fila "agregada", así que no hay que sumarlos aparte).
  const totalesPorCodigo = new Map();
  for (const f of filas) {
    const rep = Number(f.repeticiones) || 0;
    if (f.equipoCodigo) totalesPorCodigo.set(f.equipoCodigo, (totalesPorCodigo.get(f.equipoCodigo) || 0) + (Number(f.cantidad) || 0) * rep);
  }
  const items = Array.from(totalesPorCodigo.entries()).sort((a, b) => a[0].localeCompare(b[0]));
  const totalUnidades = items.reduce((acc, [, cant]) => acc + cant, 0);

  ensureSpace(50);
  y -= 6;
  text(`Total de equipos de la cotización: ${totalUnidades} unidades`, AC_MARGIN, y, { bold: true, size: 9 });
  y -= 14;
  let cx = AC_MARGIN;
  const chipW = 135;
  for (const [codigo, cant] of items) {
    if (cx + chipW > AC_MARGIN + AC_CONTENT_W) { cx = AC_MARGIN; y -= 11; ensureSpace(20); }
    text(`${codigo} × ${cant}`, cx, y, { size: 7 });
    cx += chipW;
  }

  // Referencias — texto corrido al pie de la hoja, en el mismo lenguaje que se le puede pasar
  // al cliente: qué significa cada color, sin tecnicismos internos.
  const referencias = [
    {
      titulo: "Equipos resaltados en celeste",
      texto: "Corresponden a la unidad exterior tipo Multi Split que agrupa dos o más líneas del presente listado en un mismo condensador, incorporada a la presente cotización.",
    },
    {
      titulo: "Combinaciones resaltadas en amarillo",
      texto: 'Cuentan con la aprobación de la fábrica de origen dentro de su tabla oficial de equipos, si bien esta recomienda su validación previa para la región de Sudamérica antes de confirmarlas comercialmente. Cuando sea posible, se sugiere aumentar la capacidad de la unidad exterior asociada a dicha combinación; de no resultar viable dicho incremento, se recomienda disolver la combinación y conformar una distribución alternativa de equipos.',
    },
  ];
  ensureSpace(30);
  y -= 16;
  rect(AC_MARGIN, y, AC_CONTENT_W, 0.5, { fill: BORDER });
  y -= 12;
  text("Referencias", AC_MARGIN, y, { bold: true, size: 8 });
  y -= 12;
  for (const ref of referencias) {
    const lines = wrapText(bold, `${ref.titulo}:`, 7, AC_CONTENT_W).concat(wrapText(font, ref.texto, 7, AC_CONTENT_W));
    const tituloLineCount = wrapText(bold, `${ref.titulo}:`, 7, AC_CONTENT_W).length;
    ensureSpace(lines.length * 9 + 6);
    lines.forEach((line, i) => {
      text(line, AC_MARGIN, y - i * 9, { size: 7, bold: i < tituloLineCount, color: i < tituloLineCount ? INK : MUTED });
    });
    y -= lines.length * 9 + 8;
  }

  return pdf.save();
}

export function nombreArchivoArmadoCombinacion(armado) {
  return `Armado_combinaciones_${limpiarNombreArchivo(armado.cliente) || "cliente"}_${limpiarNombreArchivo(armado.obra) || "obra"}_${limpiarNombreArchivo(armado.categoria) || armado.fecha || ""}.pdf`;
}

export async function downloadArmadoCombinacionPdf(armado) {
  const bytes = await generateArmadoCombinacionPdf(armado);
  downloadBlob(bytes, nombreArchivoArmadoCombinacion(armado), "application/pdf");
}

// ---------- Orden de Compra (pedido a fábrica — compra de la empresa a origen, no una venta) ----------
function fmtDecPdf(n, dec = 2) {
  return (Number(n) || 0).toLocaleString("es-PY", { minimumFractionDigits: dec, maximumFractionDigits: dec });
}
const ESTADO_ORDEN_COMPRA_BADGE_PDF = {
  Borrador: { label: "BORRADOR", color: ACCENT },
  Enviada: { label: "ENVIADA", color: rgb(0xb4 / 255, 0x53 / 255, 0x09 / 255) },
  Recibida: { label: "RECIBIDA", color: rgb(0x15 / 255, 0x80 / 255, 0x3d / 255) },
};

export async function generateOrdenCompraPdf(orden, matrizCostos) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const cols = [
    { key: "codigo", label: "Código", w: 105 },
    { key: "producto", label: "Producto", w: 0 },
    { key: "cantidad", label: "Cant.", w: 45 },
    { key: "m3Unit", label: "m3 / u.", w: 60 },
    { key: "m3Total", label: "m3 total", w: 60 },
    { key: "montoCompra", label: "Monto de compra", w: 85 },
  ];
  const fixedW = cols.filter((c) => c.w).reduce((acc, c) => acc + c.w, 0);
  cols.find((c) => c.key === "producto").w = AC_CONTENT_W - fixedW;

  let page = pdf.addPage([AC_PAGE_W, AC_PAGE_H]);
  let y = AC_PAGE_H - AC_MARGIN;

  function newPage() { page = pdf.addPage([AC_PAGE_W, AC_PAGE_H]); y = AC_PAGE_H - AC_MARGIN; }
  function ensureSpace(h) { if (y - h < AC_MARGIN) newPage(); }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 7, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function textRight(t, xRight, yy, opts = {}) {
    const f = opts.bold ? bold : font;
    const w = f.widthOfTextAtSize(String(t ?? ""), opts.size || 7);
    text(t, xRight - w, yy, opts);
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }

  if (logoImg) {
    const w = 75;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: AC_MARGIN, y: y - h, width: w, height: h });
  }
  text(COMPANY.razonSocial, AC_MARGIN + 85, y - 10, { bold: true, size: 9 });
  text(`Pedido: ${orden.nombre || "Pedido sin nombre"}`, AC_MARGIN + 85, y - 22, { size: 8 });
  const badge = ESTADO_ORDEN_COMPRA_BADGE_PDF[orden.estado] || ESTADO_ORDEN_COMPRA_BADGE_PDF.Borrador;
  text(`Estado: ${badge.label}`, AC_MARGIN + 85, y - 33, { size: 8, bold: true, color: badge.color });
  const fechaStr = `Fecha: ${fmtFecha(orden.fecha)}`;
  textRight(fechaStr, AC_PAGE_W - AC_MARGIN, y - 10, { size: 8 });
  y -= 48;

  rect(AC_MARGIN, y - 18, AC_CONTENT_W, 18, { fill: ACCENT });
  const titulo = "ORDEN DE COMPRA A FÁBRICA — PEDIDO DE LA EMPRESA A ORIGEN";
  const titleW = bold.widthOfTextAtSize(titulo, 10);
  text(titulo, AC_MARGIN + AC_CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;
  y -= 8;

  function drawHeader() {
    rect(AC_MARGIN, y - 16, AC_CONTENT_W, 16, { fill: ACCENT_LIGHT });
    let cx = AC_MARGIN;
    cols.forEach((c) => {
      const lw = bold.widthOfTextAtSize(c.label, 7);
      text(c.label, cx + c.w / 2 - lw / 2, y - 11, { bold: true, size: 7, color: ACCENT });
      cx += c.w;
    });
    y -= 16;
  }
  drawHeader();

  const lineas = orden.lineas || [];
  for (const l of lineas) {
    const values = {
      codigo: l.codigo || "",
      producto: `${l.descripcion || ""}${l.m3Origen === "embalaje" ? " (m3 por embalaje, dato de respaldo)" : ""}`,
      cantidad: String(l.cantidad ?? ""),
      m3Unit: fmtDecPdf(l.m3Unit, 3),
      m3Total: fmtDecPdf(l.m3Total, 2),
      montoCompra: `U$S ${fmtNum(l.montoCompra)}`,
    };
    const wrapped = {};
    let maxLines = 1;
    for (const c of cols) {
      const lines = wrapText(font, values[c.key], 7, c.w - 6);
      wrapped[c.key] = lines;
      maxLines = Math.max(maxLines, lines.length);
    }
    const rowH = Math.max(maxLines * 9 + 4, 18);
    ensureSpace(rowH + 20);
    if (y === AC_PAGE_H - AC_MARGIN) drawHeader();

    let cx = AC_MARGIN;
    for (const c of cols) {
      rect(cx, y - rowH, c.w, rowH, { border: BORDER });
      const lines = wrapped[c.key];
      const blockH = lines.length * 9;
      const top = y - (rowH - blockH) / 2 - 7;
      const alignRight = c.key === "m3Unit" || c.key === "m3Total" || c.key === "montoCompra" || c.key === "cantidad";
      lines.forEach((line, i) => {
        if (alignRight) textRight(line, cx + c.w - 4, top - i * 9, { size: 7 });
        else text(line, cx + 4, top - i * 9, { size: 7 });
      });
      cx += c.w;
    }
    y -= rowH;
  }

  // Totales — siempre medidos en un único tipo de contenedor (40HQ), nunca una mezcla de tipos.
  const m3TotalPedido = Number(orden.m3TotalPedido) || lineas.reduce((acc, l) => acc + (Number(l.m3Total) || 0), 0);
  const montoCompraTotal = Number(orden.montoCompraTotal) || lineas.reduce((acc, l) => acc + (Number(l.montoCompra) || 0), 0);
  const cap40HQ = Number(matrizCostos?.contenedores?.["40HQ"]?.m3) || 76.40;
  const contenedoresLlenos = cap40HQ > 0 && m3TotalPedido > 0 ? Math.floor(m3TotalPedido / cap40HQ + 1e-9) : 0;
  let contenedorOcupado = cap40HQ > 0 ? m3TotalPedido - contenedoresLlenos * cap40HQ : 0;
  if (contenedorOcupado < 1e-9) contenedorOcupado = 0;
  const contenedorLibre = contenedorOcupado > 0 ? cap40HQ - contenedorOcupado : 0;
  const hayDesgloseContenedores = cap40HQ > 0 && m3TotalPedido > 0;
  const partesContenedores = [];
  if (contenedoresLlenos > 0) partesContenedores.push(`${contenedoresLlenos} ${contenedoresLlenos === 1 ? "contenedor completo" : "contenedores completos"}`);
  if (contenedorOcupado > 0) partesContenedores.push(`Contenedor ${contenedoresLlenos + 1}: ${fmtDecPdf(contenedorOcupado, 2)} m3 ocupados, ${fmtDecPdf(contenedorLibre, 2)} m3 libres`);
  const adelantoPct = Number(orden.adelantoPct) || 0;
  const adelantoMonto = Number(orden.adelantoMonto) || (montoCompraTotal * adelantoPct / 100);
  const saldoMonto = montoCompraTotal - adelantoMonto;

  ensureSpace(150);
  y -= 10;
  const totalesX = AC_MARGIN + AC_CONTENT_W - 260;
  const filaTotal = (label, valor, opts = {}) => {
    text(label, totalesX, y, { size: 8.5, color: opts.muted ? ACCENT : INK, bold: opts.bold });
    textRight(valor, AC_MARGIN + AC_CONTENT_W, y, { size: 8.5, bold: true, color: opts.color || INK });
    y -= 13;
  };
  rect(totalesX - 10, y + 3, AC_CONTENT_W - (totalesX - AC_MARGIN - 10), 1, { fill: BORDER });
  filaTotal("Total volumen", `${fmtDecPdf(m3TotalPedido, 2)} m3`);
  if (hayDesgloseContenedores) {
    text(`Contenedores de 40HQ (${fmtDecPdf(cap40HQ, 2)} m3 c/u)`, totalesX, y, { size: 8.5, color: ACCENT });
    y -= 11;
    partesContenedores.forEach((p) => { textRight(p, AC_MARGIN + AC_CONTENT_W, y, { size: 8, bold: true }); y -= 11; });
    y -= 2;
  }
  filaTotal("Total monto de compra", `U$S ${fmtNum(montoCompraTotal)}`, { bold: true });
  if (adelantoPct > 0) {
    filaTotal(`Adelanto a fábrica (${adelantoPct}%)`, `U$S ${fmtNum(adelantoMonto)}`);
    filaTotal("Saldo contra entrega", `U$S ${fmtNum(saldoMonto)}`, { muted: true });
  }

  if (orden.notas) {
    ensureSpace(30);
    y -= 6;
    text("Notas:", AC_MARGIN, y, { bold: true, size: 8 });
    const lineasNota = wrapText(font, orden.notas, 7.5, AC_CONTENT_W);
    lineasNota.forEach((l, i) => text(l, AC_MARGIN, y - 11 - i * 10, { size: 7.5, color: ACCENT }));
    y -= 11 + lineasNota.length * 10;
  }

  ensureSpace(24);
  y -= 14;
  text(
    "Documento interno de planificación de compra a fábrica (origen) — no constituye una venta ni una factura.",
    AC_MARGIN, y, { size: 7, color: ACCENT }
  );

  return pdf.save();
}

export function nombreArchivoOrdenCompra(orden) {
  const partes = ["Orden_compra", orden.fecha || "", limpiarNombreArchivo(orden.nombre) || "pedido"].filter(Boolean);
  return `${partes.join("_")}.pdf`;
}

export async function downloadOrdenCompraPdf(orden, matrizCostos) {
  const bytes = await generateOrdenCompraPdf(orden, matrizCostos);
  downloadBlob(bytes, nombreArchivoOrdenCompra(orden), "application/pdf");
}

export async function imprimirOrdenCompraPdf(orden, matrizCostos) {
  const bytes = await generateOrdenCompraPdf(orden, matrizCostos);
  imprimirBlob(bytes, "application/pdf");
}

// ---------- Ficha técnica de Aire Acondicionado (generada, no subida a mano) ----------
// Mismo esqueleto fijo para cualquier fábrica (Midea, TCL, Chigo...) — lo único que cambia por
// producto son los valores y las dos fotos (unidad interior / unidad exterior). `datos` trae los
// 20 campos ya como texto listo para mostrar (sin formatear acá, para no esconder a qué fábrica
// le falta un dato real: si no hay info de la planilla de origen, el campo debe venir en "—").
const FICHA_AIRE_CAMPOS = [
  ["modelo", "Modelo"],
  ["tipoProducto", "Tipo de producto"],
  ["tecnologia", "Tecnología"],
  ["capacidadNominal", "Capacidad nominal"],
  ["consumoFrioEer", "Consumo en frío / EER (W/W)"],
  ["capacidadCalor", "Capacidad de calor"],
  ["consumoCalorCop", "Consumo en calor / COP (W/W)"],
  ["alimentacion", "Alimentación"],
  ["gasRefrigerante", "Gas refrigerante"],
  ["conexionesCaneria", "Conexiones de cañería"],
  ["longitudMaxCaneria", "Longitud máx. de cañería / desnivel máx."],
  ["caudalAireInterior", "Caudal de aire interior (por velocidad)"],
  ["ruidoInterior", "Ruido unidad interior"],
  ["ruidoExterior", "Ruido unidad exterior"],
  ["dimInterior", "Unidad interior (Ancho x Prof. x Alto) (mm)"],
  ["pesoInterior", "Peso unidad interior neto / bruto"],
  ["dimExterior", "Unidad exterior (Ancho x Prof. x Alto) (mm)"],
  ["pesoExterior", "Peso unidad exterior neto / bruto"],
  ["tempExterior", "Temperatura exterior de funcionamiento"],
  ["incluye", "Incluye"],
];

export async function generateFichaTecnicaAirePdf(datos) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;
  const fotoInteriorImg = datos.fotoInterior ? await embedImagenDataUrl(pdf, datos.fotoInterior) : null;
  const fotoExteriorImg = datos.fotoExterior ? await embedImagenDataUrl(pdf, datos.fotoExterior) : null;

  const page = pdf.addPage([AC_PAGE_W, AC_PAGE_H]);
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.7 : 0 });
  }

  let y = AC_PAGE_H - AC_MARGIN;
  const headerH = 60;
  const headerW = AC_CONTENT_W * 0.62;
  rect(AC_MARGIN, y - headerH, headerW, headerH, { fill: ACCENT });
  text("Ficha Técnica", AC_MARGIN + 20, y - headerH / 2 - 8, { bold: true, size: 22, color: WHITE });
  if (logoImg) {
    const w = 100;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: AC_MARGIN + headerW + 30, y: y - headerH / 2 - h / 2, width: w, height: h });
  }
  y -= headerH + 14;

  const tablaW = AC_CONTENT_W * 0.43;
  const fotosX = AC_MARGIN + tablaW;
  const fotosW = AC_CONTENT_W - tablaW;
  const fotoColW = fotosW / 2;
  const labelW = tablaW * 0.5;
  const valorW = tablaW - labelW;
  const footerH = 20;
  const tablaTop = y;

  // Aviso en rojo y negrita cuando la ficha dice explícitamente que NO incluye cañería de cobre
  // ni cable — es la excepción al "incluye" estándar, así que tiene que resaltar antes de que el
  // cliente arme el pedido pensando que sí viene. La negrita es más ancha que la fuente regular a
  // igual tamaño: hay que medir el wrap con la MISMA fuente con la que se va a dibujar (acá y en
  // el cálculo de alto de fila de abajo), si no el texto se desborda de la celda.
  const esAvisoSinCobreCable = (key, valorTexto) =>
    key === "incluye" && /no incluye/i.test(valorTexto) && /(cobre|cable)/i.test(valorTexto);

  const filaHs = FICHA_AIRE_CAMPOS.map(([key, label]) => {
    const valorTexto = datos[key] || "—";
    const lineasLabel = wrapText(bold, label, 7.5, labelW - 10);
    const lineasValor = wrapText(esAvisoSinCobreCable(key, valorTexto) ? bold : font, valorTexto, 7.5, valorW - 10);
    return Math.max(lineasLabel.length, lineasValor.length) * 10 + 8;
  });

  let fy = tablaTop;
  FICHA_AIRE_CAMPOS.forEach(([key, label], i) => {
    const h = filaHs[i];
    const valorTexto = datos[key] || "—";
    const esAviso = esAvisoSinCobreCable(key, valorTexto);
    rect(AC_MARGIN, fy - h, labelW, h, { border: BORDER, fill: i === 0 ? ACCENT_LIGHT : undefined });
    rect(AC_MARGIN + labelW, fy - h, valorW, h, { border: BORDER });
    const lineasLabel = wrapText(bold, label, 7.5, labelW - 10);
    const lineasValor = wrapText(esAviso ? bold : font, valorTexto, 7.5, valorW - 10);
    lineasLabel.forEach((l, j) => text(l, AC_MARGIN + 5, fy - 12 - j * 10, { bold: true, size: 7.5 }));
    lineasValor.forEach((l, j) => text(l, AC_MARGIN + labelW + 5, fy - 12 - j * 10, esAviso ? { size: 7.5, bold: true, color: ROJO } : { size: 7.5 }));
    fy -= h;
  });
  const tablaBottom = fy;

  const fotoHeaderH = 16;
  rect(fotosX, tablaTop - fotoHeaderH, fotoColW, fotoHeaderH, { border: BORDER });
  rect(fotosX + fotoColW, tablaTop - fotoHeaderH, fotoColW, fotoHeaderH, { border: BORDER });
  const lblInt = "Unidad interior";
  const lblExt = "Unidad exterior";
  text(lblInt, fotosX + fotoColW / 2 - bold.widthOfTextAtSize(lblInt, 8) / 2, tablaTop - 11, { bold: true, size: 8 });
  text(lblExt, fotosX + fotoColW + fotoColW / 2 - bold.widthOfTextAtSize(lblExt, 8) / 2, tablaTop - 11, { bold: true, size: 8 });

  const fotoAreaBottom = AC_MARGIN + footerH + 10;
  const fotoAreaH = tablaTop - fotoHeaderH - fotoAreaBottom;
  function dibujarFoto(img, colX) {
    if (!img) return;
    const maxW = fotoColW - 20;
    const maxH = fotoAreaH - 20;
    const esc = Math.min(maxW / img.width, maxH / img.height);
    const w = img.width * esc;
    const h = img.height * esc;
    page.drawImage(img, { x: colX + fotoColW / 2 - w / 2, y: fotoAreaBottom + (fotoAreaH - h) / 2, width: w, height: h });
  }
  dibujarFoto(fotoInteriorImg, fotosX);
  dibujarFoto(fotoExteriorImg, fotosX + fotoColW);

  rect(fotosX, tablaBottom, fotoColW * 2, tablaTop - fotoHeaderH - tablaBottom, { border: BORDER });
  rect(fotosX, tablaBottom, fotoColW, tablaTop - fotoHeaderH - tablaBottom, { border: BORDER });

  const pie1 = "AEON Home Tech · Park Plaza, piso 11, Asunción · info@aeon.com.py · +595 976 144599";
  const pie2 = "Datos sujetos a cambios sin previo aviso.";
  text(pie1, AC_MARGIN, AC_MARGIN, { size: 7, color: MUTED });
  text(pie2, AC_PAGE_W - AC_MARGIN - font.widthOfTextAtSize(pie2, 7), AC_MARGIN, { size: 7, color: MUTED });

  return pdf.save();
}

export function nombreArchivoFichaTecnicaAire(datos) {
  return `Ficha_tecnica_${limpiarNombreArchivo(datos.modelo) || "producto"}.pdf`;
}

export async function downloadFichaTecnicaAirePdf(datos) {
  const bytes = await generateFichaTecnicaAirePdf(datos);
  downloadBlob(bytes, nombreArchivoFichaTecnicaAire(datos), "application/pdf");
}

// ---------- Rentabilidad de una cotización ----------
// `r` es el objeto que ya devuelve calcularRentabilidadCotizacion (App.jsx) — este módulo solo
// lo dibuja, no recalcula nada, para que el PDF nunca pueda desviarse de lo que se ve en pantalla.
export async function generateRentabilidadPdf(cotizacion, r) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() { page = pdf.addPage([PAGE_W, PAGE_H]); y = PAGE_H - MARGIN; }
  function ensureSpace(h) { if (y - h < MARGIN) newPage(); }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 6.5, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }
  const money = (n) => `U$S ${fmtNum(n)}`;

  if (logoImg) {
    const w = 85;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
  }
  text(COMPANY.razonSocial, MARGIN + 95, y - 10, { bold: true, size: 9 });
  text(`Cliente: ${cotizacion.cliente || "—"}`, MARGIN + 95, y - 22, { size: 8 });
  text(`Obra: ${cotizacion.obra || "—"}`, MARGIN + 95, y - 33, { size: 8 });
  const fechaStr = `Fecha: ${fmtFecha(cotizacion.fecha)}`;
  text(fechaStr, PAGE_W - MARGIN - bold.widthOfTextAtSize(fechaStr, 8), y - 10, { size: 8 });
  y -= 48;

  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const titulo = `RENTABILIDAD${cotizacion.categoria ? " — " + cotizacion.categoria : ""}`;
  const titleW = bold.widthOfTextAtSize(titulo, 10);
  text(titulo, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 18;
  y -= 10;

  // Resumen: igual a los 2 bloques de la pantalla (bruto, y neto con comisión/financiero).
  const resumen1 = [
    ["Venta", money(r.ventaTotal)], ["Costo", money(r.costoTotal)],
    ["Margen bruto", money(r.margenTotal)], ["Markup bruto (sobre Costo PY)", `${fmtNum(r.margenTotalPct)}%`],
  ];
  const resumen2 = [
    ["Comisión venta", money(r.comisionVentaTotal)], ["Costo financiero", money(r.costoFinancieroTotal)],
    ["Margen empresa (neto)", money(r.margenEmpresa)], ["Markup empresa (sobre Costo PY)", `${fmtNum(r.margenEmpresaPct)}%`],
  ];
  const colResumen = CONTENT_W / 4;
  function drawResumen(fila, fillBg) {
    ensureSpace(34);
    if (fillBg) rect(MARGIN, y - 30, CONTENT_W, 30, { fill: ACCENT_LIGHT });
    fila.forEach(([label, valor], i) => {
      const cx = MARGIN + i * colResumen;
      text(label, cx + 4, y - 11, { size: 6.5, color: MUTED });
      text(valor, cx + 4, y - 23, { bold: true, size: 9 });
    });
    y -= 34;
  }
  drawResumen(resumen1, false);
  drawResumen(resumen2, true);
  y -= 4;

  if (r.descuentoPct > 0) {
    text(`Incluye el descuento del ${r.descuentoPct}% prorrateado en todos los productos.`, MARGIN, y, { size: 7, color: MUTED });
    y -= 12;
  }
  if (r.instalacionMonto > 0) {
    text(`Instalación/servicios ${money(r.instalacionMonto)} (costo del técnico ${money(r.costoInstalacion)}) — se cobra aparte y no entra en los indicadores de arriba.`, MARGIN, y, { size: 7, color: MUTED });
    y -= 12;
  }
  y -= 4;

  const cols = [
    { key: "codigo", label: "Código", w: 95 },
    { key: "cantidad", label: "Cant.", w: 30 },
    { key: "precioUnit", label: "Precio Unit. U$S", w: 62 },
    { key: "venta", label: "Venta U$S", w: 62 },
    { key: "costo", label: "Costo U$S", w: 62 },
    { key: "margen", label: "Margen U$S", w: 62 },
    { key: "markup", label: "Markup %", w: 42 },
    { key: "banda", label: "Vs. Costo Real", w: 0 },
  ];
  const fixedW = cols.slice(0, -1).reduce((acc, c) => acc + c.w, 0);
  cols[cols.length - 1].w = CONTENT_W - fixedW;

  function drawHeader() {
    ensureSpace(20);
    rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    cols.forEach((c) => {
      const lw = bold.widthOfTextAtSize(c.label, 6.5);
      text(c.label, cx + c.w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
      cx += c.w;
    });
    y -= 18;
  }
  drawHeader();

  for (const f of r.filas) {
    const bandaLabel = f.sinCosto ? "Sin costo cargado" : (f.bandaCostoReal?.label || "");
    const bandaLines = wrapText(font, bandaLabel, 6.5, cols[cols.length - 1].w - 6);
    const rowH = Math.max(bandaLines.length * 8 + 6, 16);
    ensureSpace(rowH + 20);
    if (y === PAGE_H - MARGIN) drawHeader();

    let cx = MARGIN;
    rect(cx, y - rowH, cols[0].w, rowH, { border: BORDER });
    text(f.codigo || "", cx + 3, y - rowH / 2 - 3, { size: 6.5 });
    cx += cols[0].w;

    rect(cx, y - rowH, cols[1].w, rowH, { border: BORDER });
    centerText(String(f.cantidad), cx, y, cols[1].w, rowH);
    cx += cols[1].w;

    rect(cx, y - rowH, cols[2].w, rowH, { border: BORDER });
    centerText(fmtNum(f.precioUnit), cx, y, cols[2].w, rowH, { size: 6 });
    cx += cols[2].w;

    rect(cx, y - rowH, cols[3].w, rowH, { border: BORDER });
    centerText(fmtNum(f.ventaNeta), cx, y, cols[3].w, rowH, { size: 6 });
    cx += cols[3].w;

    rect(cx, y - rowH, cols[4].w, rowH, { border: BORDER });
    centerText(f.sinCosto ? "—" : fmtNum(f.costoTotal), cx, y, cols[4].w, rowH, { size: 6 });
    cx += cols[4].w;

    rect(cx, y - rowH, cols[5].w, rowH, { border: BORDER });
    centerText(f.sinCosto ? "—" : fmtNum(f.margen), cx, y, cols[5].w, rowH, { size: 6, color: f.margen < 0 ? rgb(0.73, 0.1, 0.1) : INK });
    cx += cols[5].w;

    rect(cx, y - rowH, cols[6].w, rowH, { border: BORDER });
    centerText(f.sinCosto ? "—" : `${fmtNum(f.margenPct)}%`, cx, y, cols[6].w, rowH, { size: 6 });
    cx += cols[6].w;

    const bandaBg = f.bandaCostoReal ? hexToRgb(f.bandaCostoReal.bg) : null;
    const bandaColor = f.bandaCostoReal ? hexToRgb(f.bandaCostoReal.color) : MUTED;
    rect(cx, y - rowH, cols[7].w, rowH, { border: BORDER, fill: bandaBg });
    const blockH = bandaLines.length * 8;
    const top = y - (rowH - blockH) / 2 - 6;
    bandaLines.forEach((line, i) => {
      const lw = font.widthOfTextAtSize(line, 6);
      text(line, cx + cols[7].w / 2 - lw / 2, top - i * 8, { size: 6, color: bandaColor });
    });

    y -= rowH;
  }

  return pdf.save();
}

function hexToRgb(hex) {
  if (!hex) return null;
  const h = hex.replace("#", "");
  const r = parseInt(h.substring(0, 2), 16) / 255;
  const g = parseInt(h.substring(2, 4), 16) / 255;
  const b = parseInt(h.substring(4, 6), 16) / 255;
  return rgb(r, g, b);
}

export function nombreArchivoRentabilidad(cotizacion) {
  return `Rentabilidad_${limpiarNombreArchivo(cotizacion.cliente) || "cliente"}_${limpiarNombreArchivo(cotizacion.obra) || "obra"}_${limpiarNombreArchivo(cotizacion.categoria) || cotizacion.fecha || ""}.pdf`;
}

export async function downloadRentabilidadPdf(cotizacion, r) {
  const bytes = await generateRentabilidadPdf(cotizacion, r);
  downloadBlob(bytes, nombreArchivoRentabilidad(cotizacion), "application/pdf");
}

// ---------- Rentabilidad individual (por producto) ----------
// Mismo origen de datos que generateRentabilidadPdf (el total/resumen, con la tabla simple por
// línea), pero en un PDF aparte: una tarjeta por línea con el desglose de costo completo (Origen,
// Comisión agente, Flete, Despacho, Costo PY, Comisión venta, Costo financiero, Costo Real — igual
// que el catálogo), más el total ya multiplicado por la cantidad cotizada. Se mandan por separado
// para que el PDF total quede liviano y éste tenga lugar para el detalle modelo por modelo.
export async function generateRentabilidadPorProductoPdf(cotizacion, r) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() { page = pdf.addPage([PAGE_W, PAGE_H]); y = PAGE_H - MARGIN; }
  function ensureSpace(h) { if (y - h < MARGIN) newPage(); }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  const money = (n) => `U$S ${fmtNum(n)}`;

  if (logoImg) {
    const w = 85;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
  }
  text(COMPANY.razonSocial, MARGIN + 95, y - 10, { bold: true, size: 9 });
  text(`Cliente: ${cotizacion.cliente || "—"}`, MARGIN + 95, y - 22, { size: 8 });
  text(`Obra: ${cotizacion.obra || "—"}`, MARGIN + 95, y - 33, { size: 8 });
  const fechaStr = `Fecha: ${fmtFecha(cotizacion.fecha)}`;
  text(fechaStr, PAGE_W - MARGIN - bold.widthOfTextAtSize(fechaStr, 8), y - 10, { size: 8 });
  y -= 48;

  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const titulo = `RENTABILIDAD POR PRODUCTO${cotizacion.categoria ? " — " + cotizacion.categoria : ""}`;
  const titleW = bold.widthOfTextAtSize(titulo, 10);
  text(titulo, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 10, color: WHITE });
  y -= 28;

  const colW = CONTENT_W / 2;
  function filaCosto(label, valor, destacado) {
    const h = destacado ? 15 : 11;
    ensureSpace(h + 4);
    if (destacado) rect(MARGIN, y - 1, CONTENT_W, 0.6, { fill: ACCENT });
    text(label, MARGIN, y - h + 3, { size: destacado ? 7.5 : 7, bold: destacado, color: destacado ? ACCENT : INK });
    const valStr = money(valor);
    const vw = bold.widthOfTextAtSize(valStr, destacado ? 8 : 7);
    text(valStr, MARGIN + CONTENT_W - vw, y - h + 3, { size: destacado ? 8 : 7, bold: true, color: destacado ? ACCENT : INK });
    y -= h;
  }

  for (const f of r.filas) {
    ensureSpace(30);
    rect(MARGIN, y - 16, CONTENT_W, 16, { fill: ACCENT_LIGHT });
    text(f.codigo || "", MARGIN + 4, y - 11, { bold: true, size: 7.5, color: ACCENT });
    const descW = colW - 10;
    const descLines = wrapText(font, f.descripcion || "", 7, descW);
    text(descLines[0] || "", MARGIN + 95, y - 11, { size: 7, color: MUTED });
    const resumenLinea = `${f.cantidad} × ${money(f.precioUnit)} = ${money(f.ventaNeta)}`;
    const rw = bold.widthOfTextAtSize(resumenLinea, 7);
    text(resumenLinea, MARGIN + CONTENT_W - rw - 4, y - 11, { size: 7, bold: true });
    y -= 16;
    y -= 4;

    if (!f.costosVivos) {
      ensureSpace(14);
      text("Sin costo de origen / unidades por contenedor cargadas en el catálogo — no se puede armar el desglose.", MARGIN, y - 9, { size: 7, color: AMBAR });
      y -= 18;
      continue;
    }

    const k = f.costosVivos;
    filaCosto("Origen", k.origen);
    filaCosto("Comisión agente", k.comisionAgente);
    filaCosto("Flete", k.flete);
    filaCosto("Despacho", k.despacho);
    filaCosto("Costo puesto en PY", k.costoPy, true);
    filaCosto("Comisión venta", k.comisionVenta);
    filaCosto("Costo financiero", k.costoFinanciero);
    filaCosto("Costo Real (precio mínimo / punto de equilibrio)", k.costoReal, true);
    y -= 2;
    ensureSpace(12);
    text(
      `Margen bruto U$S ${fmtNum(f.margen)} (${fmtNum(f.margenPct)}% sobre Costo PY, por unidad)`,
      MARGIN, y - 9, { size: 7, color: f.margen < 0 ? ROJO : VERDE }
    );
    y -= 13;
    if (f.cantidad > 1) {
      ensureSpace(12);
      text(
        `Para las ${f.cantidad} unidades cotizadas: Costo PY total U$S ${fmtNum(k.costoPy * f.cantidad)} · Costo Real total U$S ${fmtNum(k.costoReal * f.cantidad)}`,
        MARGIN, y - 9, { size: 7, color: MUTED }
      );
      y -= 13;
    }
    y -= 10;
  }

  return pdf.save();
}

export function nombreArchivoRentabilidadPorProducto(cotizacion) {
  return `Rentabilidad_por_producto_${limpiarNombreArchivo(cotizacion.cliente) || "cliente"}_${limpiarNombreArchivo(cotizacion.obra) || "obra"}_${limpiarNombreArchivo(cotizacion.categoria) || cotizacion.fecha || ""}.pdf`;
}

export async function downloadRentabilidadPorProductoPdf(cotizacion, r) {
  const bytes = await generateRentabilidadPorProductoPdf(cotizacion, r);
  downloadBlob(bytes, nombreArchivoRentabilidadPorProducto(cotizacion), "application/pdf");
}

// ---------- Reporte para Joel: solo plata, sin modelos ni cantidades ----------
// `filasFisicoPorCategoria`: [{ categoria, valorTotal }] — físico en Paraguay agrupado por categoría.
// `costosTransito`: { filas: [{ concepto, monto }], total } — costos compartidos de los envíos.
// `valuacionTransito`: { costoOrigen, costoPuestoPy, ventaPrecioLista } — productos + repuestos juntos.
// `resumenCot`: { total, Pendiente: {n,total}, Ganada: {n,total}, "En curso": {n,total}, Cobrada: {n,total}, Perdida: {n,total} }
// `detalleCotizaciones`: [{ cliente, obra, monto, estado, categorias: [{label, monto}] }]
// `cuentaObras`: [{ cliente, razonSocial, obra, contrato, adelantoPct, adelantoPactado, adelantoCobrado, entregado, cobrado, sinPagar, faltaEntregar, faltaCobrar }] — cuenta por obra.
export async function generateReporteJoelPdf(filasFisicoPorCategoria, costosTransito, valuacionTransito, resumenCot, detalleCotizaciones, fecha, cuentaObras = []) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function centerText(str, cellX, cellTopY, cellW, cellH, opts = {}) {
    const { size = 6.5, bold: isBold = false, color } = opts;
    const f = isBold ? bold : font;
    const w = f.widthOfTextAtSize(str, size);
    text(str, cellX + cellW / 2 - w / 2, cellTopY - cellH / 2 - 3, { size, bold: isBold, color });
  }

  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  text("Fecha:", PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fmtFecha(fecha), PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });

  y -= 14;

  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const titulo = "REPORTE DE STOCK — FÍSICO EN PARAGUAY + TRÁNSITO";
  const titleW = bold.widthOfTextAtSize(titulo, 9.5);
  text(titulo, MARGIN + CONTENT_W / 2 - titleW / 2, y - 13, { bold: true, size: 9.5, color: WHITE });
  y -= 18;
  y -= 10;

  // Sección 1: físico en Paraguay — solo plata, agrupado por categoría (sin modelos ni cantidades)
  const colCategoria = CONTENT_W - 150;
  const colValorTotalF = 150;

  ensureSpace(30);
  text("Físico en Paraguay", MARGIN, y, { bold: true, size: 9 });
  y -= 14;

  function drawHeaderFisico() {
    rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    const headers = [["Categoría", colCategoria], ["Valor total U$S", colValorTotalF]];
    headers.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 6.5);
      text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
      cx += w;
    });
    y -= 20;
  }
  drawHeaderFisico();

  let totalValorFisico = 0;
  for (const f of filasFisicoPorCategoria) {
    const rowH = 18;
    ensureSpace(rowH + 20);
    if (y === PAGE_H - MARGIN) drawHeaderFisico();

    const valorTotal = Number(f.valorTotal) || 0;
    totalValorFisico += valorTotal;

    let cx = MARGIN;
    rect(cx, y - rowH, colCategoria, rowH, { border: BORDER });
    text(f.categoria || "", cx + 4, y - rowH / 2 - 3, { size: 7 });
    cx += colCategoria;

    rect(cx, y - rowH, colValorTotalF, rowH, { border: BORDER });
    centerText(valorTotal ? `U$S ${fmtNum(valorTotal)}` : "—", cx, y, colValorTotalF, rowH, { size: 6.5 });

    y -= rowH;
  }

  ensureSpace(24);
  rect(MARGIN, y - 16, colCategoria, 16, { fill: ACCENT_LIGHT });
  text("Sub-total físico", MARGIN + 4, y - 11, { bold: true, size: 7.5, color: ACCENT });
  rect(MARGIN + colCategoria, y - 16, colValorTotalF, 16, { fill: ACCENT_LIGHT });
  const totalFisicoStr = `U$S ${fmtNum(totalValorFisico)}`;
  text(totalFisicoStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalFisicoStr, 7.5), y - 11, { bold: true, size: 7.5, color: ACCENT });
  y -= 30;

  // Sección 2: en tránsito — costos (compartidos entre todos los modelos del envío, no se reparten)
  const colConcepto = 300;
  const colMonto = CONTENT_W - colConcepto;

  ensureSpace(30);
  text("En tránsito — costos", MARGIN, y, { bold: true, size: 9 });
  y -= 14;

  ensureSpace(20 + costosTransito.filas.length * 16);
  rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
  let cxCosto = MARGIN;
  [["Concepto", colConcepto], ["Monto U$S", colMonto]].forEach(([label, w]) => {
    const lw = bold.widthOfTextAtSize(label, 6.5);
    text(label, cxCosto + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
    cxCosto += w;
  });
  y -= 20;

  for (const f of costosTransito.filas) {
    const rowH = 16;
    ensureSpace(rowH);
    let cx = MARGIN;
    rect(cx, y - rowH, colConcepto, rowH, { border: BORDER });
    text(f.concepto, cx + 3, y - rowH / 2 - 3, { size: 6.5 });
    cx += colConcepto;
    rect(cx, y - rowH, colMonto, rowH, { border: BORDER });
    centerText(f.monto ? `U$S ${fmtNum(f.monto)}` : "—", cx, y, colMonto, rowH, { size: 6.5 });
    y -= rowH;
  }

  ensureSpace(20);
  rect(MARGIN, y - 16, colConcepto, 16, { fill: ACCENT_LIGHT });
  text("Total tránsito", MARGIN + 4, y - 11, { bold: true, size: 7.5, color: ACCENT });
  rect(MARGIN + colConcepto, y - 16, colMonto, 16, { fill: ACCENT_LIGHT });
  const totalTransitoStr = `U$S ${fmtNum(costosTransito.total)}`;
  text(totalTransitoStr, MARGIN + CONTENT_W - 4 - bold.widthOfTextAtSize(totalTransitoStr, 7.5), y - 11, { bold: true, size: 7.5, color: ACCENT });
  y -= 26;

  // Valuación de lo que viene en camino (productos + repuestos juntos) — montos totales, no
  // se desglosan por modelo.
  const valuacionFilas = [
    ["Costo en origen", valuacionTransito.costoOrigen],
    ["Costo puesto en PY (origen + costos del envío)", valuacionTransito.costoPuestoPy],
    ["Venta a precio de lista", valuacionTransito.ventaPrecioLista],
  ];
  for (const [label, monto] of valuacionFilas) {
    const rowH = 16;
    ensureSpace(rowH);
    let cx = MARGIN;
    rect(cx, y - rowH, colConcepto, rowH, { border: BORDER });
    text(label, cx + 4, y - rowH / 2 - 3, { size: 6.5 });
    cx += colConcepto;
    rect(cx, y - rowH, colMonto, rowH, { border: BORDER });
    centerText(`U$S ${fmtNum(monto)}`, cx, y, colMonto, rowH, { size: 6.5 });
    y -= rowH;
  }
  y -= 14;

  // Total general
  const granTotal = totalValorFisico + costosTransito.total;
  ensureSpace(24);
  rect(MARGIN, y - 18, CONTENT_W, 18, { fill: ACCENT });
  const granTotalStr = `Total general (físico + tránsito): U$S ${fmtNum(granTotal)}`;
  const gtW = bold.widthOfTextAtSize(granTotalStr, 8.5);
  text(granTotalStr, MARGIN + CONTENT_W / 2 - gtW / 2, y - 12, { bold: true, size: 8.5, color: WHITE });
  y -= 30;

  // Sección 3: cotizaciones
  const colCliente = 150;
  const colObra = 150;
  const colMontoCot = 100;
  const colEstadoCot = CONTENT_W - colCliente - colObra - colMontoCot;

  ensureSpace(30);
  const tituloCot = `Cotizaciones — Total U$S ${fmtNum(resumenCot.total)}`;
  text(tituloCot, MARGIN, y, { bold: true, size: 9 });
  y -= 12;
  const resumenColor = { Pendiente: AMBAR, Ganada: VERDE, "En curso": MORADO, Cobrada: AZUL, Perdida: ROJO };
  const ESTADOS_RESUMEN_COT_PDF = ["Pendiente", "Ganada", "En curso", "Cobrada", "Perdida"];
  const resumenLine = ESTADOS_RESUMEN_COT_PDF
    .map((k) => `${k}: ${resumenCot[k].n} · U$S ${fmtNum(resumenCot[k].total)}`);
  let cxResumen = MARGIN;
  ESTADOS_RESUMEN_COT_PDF.forEach((k, i) => {
    text(resumenLine[i], cxResumen, y, { size: 6.5, color: resumenColor[k] });
    cxResumen += bold.widthOfTextAtSize(resumenLine[i], 6.5) + 14;
  });
  y -= 14;

  function drawHeaderCot() {
    rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    const headers = [
      ["Cliente", colCliente], ["Obra", colObra], ["Monto U$S", colMontoCot], ["Estado", colEstadoCot],
    ];
    headers.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 6.5);
      text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 6.5, color: ACCENT });
      cx += w;
    });
    y -= 20;
  }

  if (detalleCotizaciones.length === 0) {
    ensureSpace(20);
    text("No hay cotizaciones cargadas.", MARGIN, y, { size: 7.5, color: MUTED });
    y -= 20;
  } else {
    drawHeaderCot();
    for (const d of detalleCotizaciones) {
      const categoriasStr = (d.categorias || []).map((c) => `${c.label}: U$S ${fmtNum(c.monto)}`).join(" · ");
      const rowH = categoriasStr ? 27 : 18;
      const textY = categoriasStr ? y - 11 : y - rowH / 2 - 3;
      ensureSpace(rowH + 20);
      if (y === PAGE_H - MARGIN) drawHeaderCot();

      let cx = MARGIN;
      rect(cx, y - rowH, colCliente, rowH, { border: BORDER });
      text(d.cliente || "", cx + 4, textY, { size: 6.5 });
      cx += colCliente;

      rect(cx, y - rowH, colObra, rowH, { border: BORDER });
      text(d.obra || "", cx + 4, textY, { size: 6.5 });
      if (categoriasStr) text(categoriasStr, cx + 4, y - rowH + 8, { size: 5.5, color: MUTED });
      cx += colObra;

      rect(cx, y - rowH, colMontoCot, rowH, { border: BORDER });
      centerText(`U$S ${fmtNum(d.monto)}`, cx, y, colMontoCot, rowH, { size: 6.5 });
      cx += colMontoCot;

      rect(cx, y - rowH, colEstadoCot, rowH, { border: BORDER });
      centerText(d.estado || "", cx, y, colEstadoCot, rowH, { size: 6.5, color: resumenColor[d.estado] || INK });

      y -= rowH;
    }
    ensureSpace(20);
    rect(MARGIN, y - 16, CONTENT_W - colMontoCot - colEstadoCot, 16, { fill: ACCENT_LIGHT });
    text("TOTAL", MARGIN + 4, y - 11, { bold: true, size: 7.5, color: ACCENT });
    rect(MARGIN + CONTENT_W - colMontoCot - colEstadoCot, y - 16, colMontoCot, 16, { fill: ACCENT_LIGHT });
    const totalCotStr = `U$S ${fmtNum(resumenCot.total)}`;
    centerText(totalCotStr, MARGIN + CONTENT_W - colMontoCot - colEstadoCot, y, colMontoCot, 16, { bold: true, size: 7.5, color: ACCENT });
    rect(MARGIN + CONTENT_W - colEstadoCot, y - 16, colEstadoCot, 16, { fill: ACCENT_LIGHT });
    y -= 30;
  }

  // Sección 4: cuenta por obra — lo cerrado por contrato, el adelanto pactado, lo entregado, lo cobrado y
  // lo que falta entregar y cobrar (sale de las fichas de Clientes)
  if (cuentaObras.length > 0) {
    const colNombre = 78;
    const colNum = (CONTENT_W - colNombre * 2) / 7;
    const recortar = (str, w, size, f) => {
      let t = String(str ?? "");
      while (t.length > 1 && f.widthOfTextAtSize(t, size) > w - 5) t = t.slice(0, -1);
      return t;
    };
    const cabeceras = ["Contratado", "Adelanto pactado", "Entregado", "Cobrado", "Entreg. sin pagar", "Falta entregar", "Falta cobrar"];
    const sumas = { contrato: 0, adelantoPactado: 0, entregado: 0, cobrado: 0, sinPagar: 0, faltaEntregar: 0, faltaCobrar: 0 };
    const drawHeaderObras = () => {
      rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
      let cx = MARGIN;
      [["Cliente", colNombre], ["Obra", colNombre], ...cabeceras.map((h) => [h, colNum])].forEach(([label, w]) => {
        const lw = bold.widthOfTextAtSize(label, 5.8);
        text(label, cx + w / 2 - lw / 2, y - 13, { bold: true, size: 5.8, color: ACCENT });
        cx += w;
      });
      y -= 20;
    };
    ensureSpace(60);
    text("Cuenta por obra — contratado, entregado y cobrado", MARGIN, y, { bold: true, size: 9 });
    y -= 14;
    drawHeaderObras();
    for (const d of cuentaObras) {
      const rowH = 24;
      ensureSpace(rowH + 4);
      if (y === PAGE_H - MARGIN) drawHeaderObras();
      for (const k of Object.keys(sumas)) sumas[k] += Number(d[k]) || 0;
      let cx = MARGIN;
      rect(cx, y - rowH, colNombre, rowH, { border: BORDER });
      text(recortar(d.cliente, colNombre, 6, bold), cx + 3, y - 9, { size: 6, bold: true });
      if (d.razonSocial) text(recortar(d.razonSocial, colNombre, 5.2, font), cx + 3, y - 17, { size: 5.2, color: MUTED });
      cx += colNombre;
      rect(cx, y - rowH, colNombre, rowH, { border: BORDER });
      text(recortar(d.obra, colNombre, 6, font), cx + 3, y - rowH / 2 - 2, { size: 6 });
      cx += colNombre;
      const valores = [d.contrato, d.adelantoPactado, d.entregado, d.cobrado, d.sinPagar, d.faltaEntregar, d.faltaCobrar];
      valores.forEach((v, i) => {
        rect(cx, y - rowH, colNum, rowH, { border: BORDER });
        const str = Number(v) > 0 ? `U$S ${fmtNum(v)}` : "—";
        const tw = font.widthOfTextAtSize(str, 6);
        const color = i === 4 && Number(v) > 0 ? ROJO : INK;
        if (i === 1 && Number(d.adelantoPct) > 0) {
          // adelanto: monto arriba y, abajo, el % pactado y lo ya cobrado como adelanto
          text(str, cx + colNum / 2 - tw / 2, y - 10, { size: 6, color });
          const sub = `${d.adelantoPct}% · cobr. ${fmtNum(d.adelantoCobrado)}`;
          const sw = font.widthOfTextAtSize(sub, 4.8);
          text(sub, cx + colNum / 2 - sw / 2, y - 19, { size: 4.8, color: MUTED });
        } else {
          text(str, cx + colNum / 2 - tw / 2, y - rowH / 2 - 2, { size: 6, color });
        }
        cx += colNum;
      });
      y -= rowH;
    }
    ensureSpace(20);
    rect(MARGIN, y - 16, colNombre * 2, 16, { fill: ACCENT_LIGHT });
    text("TOTAL", MARGIN + 4, y - 11, { bold: true, size: 7.5, color: ACCENT });
    let cxT = MARGIN + colNombre * 2;
    [sumas.contrato, sumas.adelantoPactado, sumas.entregado, sumas.cobrado, sumas.sinPagar, sumas.faltaEntregar, sumas.faltaCobrar].forEach((v) => {
      rect(cxT, y - 16, colNum, 16, { fill: ACCENT_LIGHT });
      const str = `U$S ${fmtNum(v)}`;
      text(str, cxT + colNum / 2 - bold.widthOfTextAtSize(str, 6) / 2, y - 11, { bold: true, size: 6, color: ACCENT });
      cxT += colNum;
    });
    y -= 26;
  }

  return pdf.save();
}

export function nombreArchivoReporteJoel(fecha) {
  return `Reporte_Financiero_${fecha || ""}.pdf`;
}

export async function downloadReporteJoelPdf(filasFisicoPorCategoria, costosTransito, valuacionTransito, resumenCot, detalleCotizaciones, fecha, cuentaObras = []) {
  const bytes = await generateReporteJoelPdf(filasFisicoPorCategoria, costosTransito, valuacionTransito, resumenCot, detalleCotizaciones, fecha, cuentaObras);
  downloadBlob(bytes, nombreArchivoReporteJoel(fecha), "application/pdf");
}

// ---------- Lista de precios para clientes ----------
// `secciones`: [{ categoria, grupos: [{ titulo, filas: [{ codigo, capacidad, precio }] }] }] — solo
// código, capacidad y precio de lista; cada categoría arranca en página nueva.
export async function generateListaPreciosPdf(secciones, fecha, conFoto = false) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;
  let categoriaActual = "";

  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function drawImageContained(img, cellX, cellTopY, cellW, cellH, pad = 3) {
    const maxW = cellW - pad * 2;
    const maxH = cellH - pad * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const iw = img.width * scale;
    const ih = img.height * scale;
    page.drawImage(img, { x: cellX + cellW / 2 - iw / 2, y: cellTopY - cellH / 2 - ih / 2, width: iw, height: ih });
  }
  function barraCategoria(nombre, continuacion) {
    rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT });
    text(continuacion ? `${nombre} (continuación)` : nombre, MARGIN + 8, y - 14, { bold: true, size: 10.5, color: WHITE });
    y -= 30;
  }
  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN + 14) {
      newPage();
      if (categoriaActual) barraCategoria(categoriaActual, true);
    }
  }

  const rowH = conFoto ? 38 : 16;
  const colFoto = conFoto ? 42 : 0;
  const colRestante = CONTENT_W - colFoto;
  const colCodigo = colRestante * 0.5;
  const colCapacidad = colRestante * 0.28;
  const colPrecio = colRestante - colCodigo - colCapacidad;
  const recortar = (str, w, size, f) => {
    let t = String(str ?? "");
    while (t.length > 1 && f.widthOfTextAtSize(t, size) > w - 8) t = t.slice(0, -1);
    return t;
  };
  function encabezadoTabla() {
    rect(MARGIN, y - 16, CONTENT_W, 16, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    const cols = conFoto
      ? [["", colFoto], ["Código", colCodigo], ["Capacidad", colCapacidad], ["Precio de lista U$S", colPrecio]]
      : [["Código", colCodigo], ["Capacidad", colCapacidad], ["Precio de lista U$S", colPrecio]];
    cols.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 7);
      text(label, cx + w / 2 - lw / 2, y - 11, { bold: true, size: 7, color: ACCENT });
      cx += w;
    });
    y -= 16;
  }

  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });
  text("Fecha:", PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fmtFecha(fecha), PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });
  y -= 16;

  rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
  const titulo = "LISTA DE PRECIOS";
  const tw = bold.widthOfTextAtSize(titulo, 12);
  text(titulo, MARGIN + CONTENT_W / 2 - tw / 2, y - 14, { bold: true, size: 12, color: ACCENT });
  y -= 36;

  let primera = true;
  for (const sec of secciones) {
    if (!primera) newPage();
    primera = false;
    categoriaActual = sec.categoria;
    barraCategoria(sec.categoria, false);
    for (const g of sec.grupos) {
      // El título del grupo no se queda solo al final de una página: se exige lugar para él + encabezado + 2 filas.
      ensureSpace(20 + 16 + rowH * 2);
      text(g.titulo, MARGIN, y - 9, { bold: true, size: 9, color: INK });
      y -= 16;
      encabezadoTabla();
      for (const f of g.filas) {
        ensureSpace(rowH);
        let cx = MARGIN;
        if (conFoto) {
          rect(cx, y - rowH, colFoto, rowH, { border: BORDER });
          if (f.foto) {
            try {
              const img = await embedImagenDataUrl(pdf, f.foto);
              drawImageContained(img, cx, y, colFoto, rowH);
            } catch (e) { /* skip broken image */ }
          }
          cx += colFoto;
        }
        rect(cx, y - rowH, colCodigo, rowH, { border: BORDER });
        text(recortar(f.codigo, colCodigo, 7.5, font), cx + 5, y - rowH / 2 - 2.5, { size: 7.5 });
        cx += colCodigo;
        rect(cx, y - rowH, colCapacidad, rowH, { border: BORDER });
        const cap = f.capacidad || "—";
        text(cap, cx + colCapacidad / 2 - font.widthOfTextAtSize(cap, 7.5) / 2, y - rowH / 2 - 2.5, { size: 7.5 });
        cx += colCapacidad;
        rect(cx, y - rowH, colPrecio, rowH, { border: BORDER });
        const precio = `U$S ${fmtNum(f.precio)}`;
        text(precio, cx + colPrecio - 8 - bold.widthOfTextAtSize(precio, 7.5), y - rowH / 2 - 2.5, { bold: true, size: 7.5 });
        y -= rowH;
      }
      y -= 12;
    }
  }

  // Pie en todas las páginas: aclaración de precios y numeración.
  const paginas = pdf.getPages();
  paginas.forEach((pg, i) => {
    pg.drawText("Precios de lista en dólares americanos (U$S), por unidad. Sujetos a modificación sin previo aviso.", { x: MARGIN, y: 22, size: 6.5, font, color: MUTED });
    const num = `Página ${i + 1} de ${paginas.length}`;
    pg.drawText(num, { x: PAGE_W - MARGIN - font.widthOfTextAtSize(num, 6.5), y: 22, size: 6.5, font, color: MUTED });
  });

  return pdf.save();
}

export function nombreArchivoListaPrecios(fecha) {
  return `Lista_de_precios_AEON_${fecha || ""}.pdf`;
}

export async function downloadListaPreciosPdf(secciones, fecha, conFoto = false) {
  const bytes = await generateListaPreciosPdf(secciones, fecha, conFoto);
  downloadBlob(bytes, nombreArchivoListaPrecios(fecha), "application/pdf");
}

// ---------- Listado de productos para clientes (igual que Lista de precios, pero sin precio) ----------
// Mismo armado que generateListaPreciosPdf, con nombre y título distintos a propósito — para que
// nunca se confunda con "Catálogo" (el PDF institucional ya cargado, con fotos y descripciones).
export async function generateListadoProductosPdf(secciones, fecha, conFoto = false) {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  let page = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;
  let categoriaActual = "";

  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }
  function drawImageContained(img, cellX, cellTopY, cellW, cellH, pad = 3) {
    const maxW = cellW - pad * 2;
    const maxH = cellH - pad * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const iw = img.width * scale;
    const ih = img.height * scale;
    page.drawImage(img, { x: cellX + cellW / 2 - iw / 2, y: cellTopY - cellH / 2 - ih / 2, width: iw, height: ih });
  }
  function barraCategoria(nombre, continuacion) {
    rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT });
    text(continuacion ? `${nombre} (continuación)` : nombre, MARGIN + 8, y - 14, { bold: true, size: 10.5, color: WHITE });
    y -= 30;
  }
  function newPage() {
    page = pdf.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN + 14) {
      newPage();
      if (categoriaActual) barraCategoria(categoriaActual, true);
    }
  }

  const rowH = conFoto ? 38 : 16;
  const colFoto = conFoto ? 42 : 0;
  const colRestante = CONTENT_W - colFoto;
  const colCodigo = colRestante * 0.68;
  const colCapacidad = colRestante - colCodigo;
  const recortar = (str, w, size, f) => {
    let t = String(str ?? "");
    while (t.length > 1 && f.widthOfTextAtSize(t, size) > w - 8) t = t.slice(0, -1);
    return t;
  };
  function encabezadoTabla() {
    rect(MARGIN, y - 16, CONTENT_W, 16, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    const cols = conFoto ? [["", colFoto], ["Código", colCodigo], ["Capacidad", colCapacidad]] : [["Código", colCodigo], ["Capacidad", colCapacidad]];
    cols.forEach(([label, w]) => {
      const lw = bold.widthOfTextAtSize(label, 7);
      text(label, cx + w / 2 - lw / 2, y - 11, { bold: true, size: 7, color: ACCENT });
      cx += w;
    });
    y -= 16;
  }

  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });
  text("Fecha:", PAGE_W - MARGIN - 110, PAGE_H - MARGIN, { bold: true, size: 8 });
  text(fmtFecha(fecha), PAGE_W - MARGIN - 60, PAGE_H - MARGIN, { size: 8 });
  y -= 16;

  rect(MARGIN, y - 20, CONTENT_W, 20, { fill: ACCENT_LIGHT });
  const titulo = "LISTADO DE PRODUCTOS";
  const tw = bold.widthOfTextAtSize(titulo, 12);
  text(titulo, MARGIN + CONTENT_W / 2 - tw / 2, y - 14, { bold: true, size: 12, color: ACCENT });
  y -= 36;

  let primera = true;
  for (const sec of secciones) {
    if (!primera) newPage();
    primera = false;
    categoriaActual = sec.categoria;
    barraCategoria(sec.categoria, false);
    for (const g of sec.grupos) {
      ensureSpace(20 + 16 + rowH * 2);
      text(g.titulo, MARGIN, y - 9, { bold: true, size: 9, color: INK });
      y -= 16;
      encabezadoTabla();
      for (const f of g.filas) {
        ensureSpace(rowH);
        let cx = MARGIN;
        if (conFoto) {
          rect(cx, y - rowH, colFoto, rowH, { border: BORDER });
          if (f.foto) {
            try {
              const img = await embedImagenDataUrl(pdf, f.foto);
              drawImageContained(img, cx, y, colFoto, rowH);
            } catch (e) { /* skip broken image */ }
          }
          cx += colFoto;
        }
        rect(cx, y - rowH, colCodigo, rowH, { border: BORDER });
        text(recortar(f.codigo, colCodigo, 7.5, font), cx + 5, y - rowH / 2 - 2.5, { size: 7.5 });
        cx += colCodigo;
        rect(cx, y - rowH, colCapacidad, rowH, { border: BORDER });
        const cap = f.capacidad || "—";
        text(cap, cx + colCapacidad / 2 - font.widthOfTextAtSize(cap, 7.5) / 2, y - rowH / 2 - 2.5, { size: 7.5 });
        y -= rowH;
      }
      y -= 12;
    }
  }

  // Pie en todas las páginas: sin precios, solo numeración — a diferencia de Lista de precios.
  const paginas = pdf.getPages();
  paginas.forEach((pg, i) => {
    pg.drawText("Listado de modelos disponibles, sin precios. Sujeto a modificación sin previo aviso.", { x: MARGIN, y: 22, size: 6.5, font, color: MUTED });
    const num = `Página ${i + 1} de ${paginas.length}`;
    pg.drawText(num, { x: PAGE_W - MARGIN - font.widthOfTextAtSize(num, 6.5), y: 22, size: 6.5, font, color: MUTED });
  });

  return pdf.save();
}

export function nombreArchivoListadoProductos(fecha) {
  return `Listado_de_productos_AEON_${fecha || ""}.pdf`;
}

export async function downloadListadoProductosPdf(secciones, fecha, conFoto = false) {
  const bytes = await generateListadoProductosPdf(secciones, fecha, conFoto);
  downloadBlob(bytes, nombreArchivoListadoProductos(fecha), "application/pdf");
}

// ---------- Lista genérica (exportación contextual por pestaña) ----------
// `columnas`: [{ key, label, width? }] — sin width, se reparte el ancho disponible por partes iguales.
// `filas`: array de objetos planos, cada uno con esas keys.
export async function generateListaPdf(titulo, columnas, filas, fecha, opts = {}) {
  // landscape: para tablas con muchas columnas (ej. el comparativo de fábricas, con compra y
  // venta por cada una) — en vertical, con 8+ columnas, el texto se superpone entre celdas.
  const pageW = opts.landscape ? PAGE_H : PAGE_W;
  const pageH = opts.landscape ? PAGE_W : PAGE_H;
  const contentW = pageW - MARGIN * 2;

  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const anchoFijo = columnas.reduce((acc, c) => acc + (c.width || 0), 0);
  const sinAncho = columnas.filter((c) => !c.width).length;
  const anchoAuto = sinAncho > 0 ? (contentW - anchoFijo) / sinAncho : 0;
  const cols = columnas.map((c) => ({ ...c, width: c.width || anchoAuto }));

  let page = pdf.addPage([pageW, pageH]);
  let y = pageH - MARGIN;

  function newPage() {
    page = pdf.addPage([pageW, pageH]);
    y = pageH - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || 8, font: opts.bold ? bold : font, color: opts.color || INK });
  }
  // Recorta con "…" lo que no entra en el ancho de su celda — sin esto, un valor largo (ej. "U$S
  // 165,00 (-18,2%)") se dibuja igual y se superpone con la celda de al lado en vez de cortarse.
  function textoAjustado(t, maxWidth, size) {
    const str = String(t ?? "");
    if (font.widthOfTextAtSize(str, size) <= maxWidth) return str;
    let s = str;
    while (s.length > 1 && font.widthOfTextAtSize(`${s}…`, size) > maxWidth) s = s.slice(0, -1);
    return `${s}…`;
  }
  function rect(x, yy, w, h, opts = {}) {
    page.drawRectangle({ x, y: yy, width: w, height: h, color: opts.fill, borderColor: opts.border, borderWidth: opts.border ? 0.5 : 0 });
  }

  if (logoImg) {
    const w = 90;
    const h = (logoImg.height / logoImg.width) * w;
    page.drawImage(logoImg, { x: MARGIN, y: y - h, width: w, height: h });
    y -= h + 4;
  }
  text(COMPANY.razonSocial, MARGIN, y, { bold: true, size: 9 });
  y -= 11;
  text(COMPANY.direccion, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.direccion2, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.telefonos, MARGIN, y, { size: 7.5, color: MUTED });
  y -= 9;
  text(COMPANY.emails, MARGIN, y, { size: 7.5, color: MUTED });

  text("Fecha:", pageW - MARGIN - 110, pageH - MARGIN, { bold: true, size: 8 });
  text(fmtFecha(fecha), pageW - MARGIN - 60, pageH - MARGIN, { size: 8 });

  y -= 14;
  rect(MARGIN, y - 18, contentW, 18, { fill: ACCENT });
  const titleW = bold.widthOfTextAtSize(titulo, 9.5);
  text(titulo, MARGIN + contentW / 2 - titleW / 2, y - 13, { bold: true, size: 9.5, color: WHITE });
  y -= 18;
  y -= 6;

  function drawHeader() {
    rect(MARGIN, y - 18, contentW, 18, { fill: ACCENT_LIGHT });
    let cx = MARGIN;
    cols.forEach((c) => {
      const label = textoAjustado(c.label, c.width - 4, 6.5);
      const lw = bold.widthOfTextAtSize(label, 6.5);
      text(label, cx + c.width / 2 - lw / 2, y - 12, { bold: true, size: 6.5, color: ACCENT });
      cx += c.width;
    });
    y -= 18;
  }
  drawHeader();

  for (const fila of filas) {
    const rowH = 16;
    ensureSpace(rowH + 18);
    if (y === pageH - MARGIN) drawHeader();
    let cx = MARGIN;
    cols.forEach((c) => {
      rect(cx, y - rowH, c.width, rowH, { border: BORDER });
      const val = fila[c.key];
      const str = val === undefined || val === null || val === "" ? "—" : String(val);
      text(textoAjustado(str, c.width - 6, 6), cx + 3, y - rowH / 2 - 3, { size: 6 });
      cx += c.width;
    });
    y -= rowH;
  }

  ensureSpace(20);
  text(`Total: ${filas.length} registro(s)`, MARGIN, y - 4, { size: 7.5, color: MUTED });

  return pdf.save();
}

export function nombreArchivoLista(prefijo, fecha) {
  return `${prefijo}_${fecha || ""}.pdf`;
}

export async function downloadListaPdf(titulo, columnas, filas, fecha, prefijoArchivo, opts = {}) {
  const bytes = await generateListaPdf(titulo, columnas, filas, fecha, opts);
  downloadBlob(bytes, nombreArchivoLista(prefijoArchivo, fecha), "application/pdf");
}

// ---------- Hoja de conteo de stock (papel y lápiz) ----------
// Pensada para imprimir y llevar al depósito: código + nombre legible del producto, y una celda
// bien grande en blanco para anotar la cantidad a mano — sin mostrar lo que dice el sistema, mismo
// criterio "a ciegas" que el conteo digital de Auditoría de stock. Apaisada (más ancho) para que
// el nombre del producto y las celdas de Cantidad/Obs. tengan lugar de sobra.
// A diferencia del resto de los PDF de la app (grises sutiles, pensados para pantalla), acá todo
// es negro puro y líneas sólidas sin relleno de color — un relleno o un gris clarito se lava o se
// ve "borroso" al fotocopiarlo o imprimirlo en una impresora de oficina común. El nombre del
// producto nunca se corta con "…": si no entra en una línea, pasa a la siguiente (partirEnLineas)
// y la fila crece lo que haga falta.
export async function generateHojaConteoPdf(filas, subtitulo, fecha) {
  const MARGIN_H = 26; // más chico que el MARGIN del resto de los PDF: acá importa aprovechar la hoja
  // Vertical (no apaisada): el tamaño de la página es lo que el diálogo de impresión del navegador
  // lee para proponer la orientación por default — en horizontal salía preseleccionado "Horizontal".
  const pageW = PAGE_W, pageH = PAGE_H;
  const contentW = pageW - MARGIN_H * 2;

  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const base = import.meta.env.BASE_URL;
  const logoBytes = await fetchBytes(`${base}aeon-logo.jpg`);
  const logoImg = logoBytes ? await pdf.embedJpg(logoBytes) : null;

  const NEGRO = rgb(0, 0, 0);
  const GRIS_OSCURO = rgb(0.25, 0.25, 0.25);
  const SIZE_CODIGO = 10, SIZE_PRODUCTO = 11.5, SIZE_HEADER = 9;
  const LINE_H = 13.5;

  // Cantidad/Obs. van con ancho fijo (espacio para escribir); Código se mide contra el código más
  // largo de esta hoja en particular (nunca se corta); Producto se lleva todo lo que sobra del
  // ancho real de la página — cuanto más angosto el código, más lugar para el nombre.
  const COL_CANTIDAD = 125, COL_OBS = 100;
  const codigoMaxTexto = filas.reduce((m, f) => Math.max(m, font.widthOfTextAtSize(f.codigo || "", SIZE_CODIGO)), 0);
  const COL_CODIGO = Math.max(75, Math.min(210, codigoMaxTexto + 14));
  const COL_PRODUCTO = contentW - COL_CODIGO - COL_CANTIDAD - COL_OBS;
  const COLS = [["Código", COL_CODIGO], ["Producto", COL_PRODUCTO], ["Cantidad contada", COL_CANTIDAD], ["Obs.", COL_OBS]];

  // Parte en líneas que entran en maxWidth por palabras enteras — si una sola palabra no entra
  // (caso raro), la deja igual para no trabarse en un loop infinito.
  function partirEnLineas(texto, maxWidth, size) {
    const palabras = String(texto ?? "").split(" ").filter(Boolean);
    if (palabras.length === 0) return [""];
    const lineas = [];
    let actual = "";
    for (const palabra of palabras) {
      const candidata = actual ? `${actual} ${palabra}` : palabra;
      if (!actual || font.widthOfTextAtSize(candidata, size) <= maxWidth) actual = candidata;
      else { lineas.push(actual); actual = palabra; }
    }
    if (actual) lineas.push(actual);
    return lineas;
  }

  let page, y;
  function text(t, x, yy, opts = {}) {
    page.drawText(String(t ?? ""), { x, y: yy, size: opts.size || SIZE_CODIGO, font: opts.bold ? bold : font, color: opts.color || NEGRO });
  }
  function linea(x0, yy, x1) {
    page.drawLine({ start: { x: x0, y: yy }, end: { x: x1, y: yy }, thickness: 1, color: NEGRO });
  }
  function rect(x, yy, w, h) {
    page.drawRectangle({ x, y: yy, width: w, height: h, borderColor: NEGRO, borderWidth: 1 });
  }
  function drawColHeader() {
    let cx = MARGIN_H;
    COLS.forEach(([label, w]) => {
      text(label, cx + 5, y - 13, { bold: true, size: SIZE_HEADER });
      cx += w;
    });
    linea(MARGIN_H, y - 18, MARGIN_H + contentW);
    y -= 21;
  }
  function newPage(conEncabezado) {
    page = pdf.addPage([pageW, pageH]);
    y = pageH - MARGIN_H;
    if (conEncabezado) {
      if (logoImg) {
        const w = 55;
        const h = (logoImg.height / logoImg.width) * w;
        page.drawImage(logoImg, { x: MARGIN_H, y: y - h, width: w, height: h });
      }
      text(COMPANY.razonSocial, MARGIN_H + 62, y - 9, { bold: true, size: 10.5 });
      text(subtitulo ? `Hoja de conteo de stock — ${subtitulo}` : "Hoja de conteo de stock", MARGIN_H + 62, y - 22, { size: 9, color: GRIS_OSCURO });
      text("Fecha:", pageW - MARGIN_H - 230, y - 9, { bold: true, size: 9 });
      text(fmtFecha(fecha), pageW - MARGIN_H - 195, y - 9, { size: 9 });
      text("Contado por:", pageW - MARGIN_H - 230, y - 26, { bold: true, size: 9 });
      rect(pageW - MARGIN_H - 150, y - 33, 150, 16);
      y -= 40;
    }
    drawColHeader();
  }
  function ensureSpace(h, grupoActual) {
    if (y - h < MARGIN_H) {
      newPage(false);
      if (grupoActual) drawGrupoHeader(`${grupoActual} (continúa)`);
    }
  }
  function drawGrupoHeader(nombre) {
    ensureSpace(22);
    text(nombre.toUpperCase(), MARGIN_H, y - 10, { bold: true, size: 9.5 });
    linea(MARGIN_H, y - 14, MARGIN_H + contentW);
    y -= 19;
  }

  newPage(true);

  const grupos = new Map();
  for (const f of filas) {
    const key = f.categoria || "Otros";
    if (!grupos.has(key)) grupos.set(key, []);
    grupos.get(key).push(f);
  }

  for (const [categoria, lista] of grupos) {
    drawGrupoHeader(categoria);
    for (const it of lista) {
      const lineasProducto = partirEnLineas(it.producto, COL_PRODUCTO - 10, SIZE_PRODUCTO);
      const rowH = Math.max(24, lineasProducto.length * LINE_H + 9);
      ensureSpace(rowH, categoria);
      let cx = MARGIN_H;
      rect(cx, y - rowH, COL_CODIGO, rowH);
      text(it.codigo, cx + 5, y - 14, { size: SIZE_CODIGO });
      cx += COL_CODIGO;
      rect(cx, y - rowH, COL_PRODUCTO, rowH);
      lineasProducto.forEach((l, idx) => text(l, cx + 5, y - 14 - idx * LINE_H, { size: SIZE_PRODUCTO }));
      cx += COL_PRODUCTO;
      rect(cx, y - rowH, COL_CANTIDAD, rowH);
      cx += COL_CANTIDAD;
      rect(cx, y - rowH, COL_OBS, rowH);
      y -= rowH;
    }
  }

  ensureSpace(16);
  text(`Total: ${filas.length} código(s)`, MARGIN_H, y - 10, { size: 8, color: GRIS_OSCURO });

  return pdf.save();
}

export function nombreArchivoHojaConteo(periodo) {
  return `Hoja_conteo_stock_${periodo || ""}.pdf`;
}
export async function downloadHojaConteoPdf(filas, subtitulo, fecha, periodo) {
  const bytes = await generateHojaConteoPdf(filas, subtitulo, fecha);
  downloadBlob(bytes, nombreArchivoHojaConteo(periodo), "application/pdf");
}
export async function imprimirHojaConteoPdf(filas, subtitulo, fecha) {
  const bytes = await generateHojaConteoPdf(filas, subtitulo, fecha);
  imprimirBlob(bytes, "application/pdf");
}
