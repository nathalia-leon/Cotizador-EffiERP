// Motor de la propuesta Effi ERP (PowerPoint). Basado en el skill propuesta-effi-erp.
// Exporta buildPptx(datos, { assetsDir, cfg, outDir }) -> ruta del .pptx generado.
const path = require("path"), fs = require("fs");
const { applyTheme } = require("./applyTheme.js");
const P = require("pptxgenjs"), R = require("react"), D = require("react-dom/server"), sharp = require("sharp"), F = require("react-icons/fa");

async function buildPptx(d, { assetsDir, cfg, outDir }) {
  const AS = f => path.join(assetsDir, f);
  const err = [], need = (v, n) => { if (v === undefined || v === null || String(v).trim() === "") err.push(`Falta: ${n}`); };
  const max = (v, n, m) => { if (v && String(v).length > m) err.push(`${n} es muy largo (${String(v).length} caracteres, máximo ${m}). Acórtelo.`); };
  need(d.empresa, "empresa"); need(d.contacto && d.contacto.nombre, "contacto.nombre"); need(d.contacto && d.contacto.cargo, "contacto.cargo");
  need(d.fecha, "fecha"); need(d.vigencia, "vigencia"); need(d.solicitud, "solicitud");
  need(d.plan && d.plan.nombre, "plan.nombre"); need(d.plan && d.plan.descripcion, "plan.descripcion");
  if (!(d.plan && d.plan.mensual > 0)) err.push("Falta: plan.mensual (número, sin puntos ni $)");
  if (d.plan && d.plan.periodo != null && !["mensual", "trimestral", "semestral", "anual"].includes(d.plan.periodo)) err.push("plan.periodo debe ser mensual, trimestral, semestral o anual");
  max(d.empresa, "empresa", 45); max((d.contacto || {}).nombre + ", " + (d.contacto || {}).cargo, "contacto (nombre + cargo)", 58);
  max(d.solicitud, "solicitud", 150); max(d.ventajas_titulo, "ventajas_titulo", 40); max(d.condicion_extra, "condicion_extra", 110);
  max(d.plan && d.plan.descripcion, "plan.descripcion", 22); max(d.plan && d.plan.nombre, "plan.nombre", 16);
  const rq = d.requerimientos || [];
  if (rq.length < 2 || rq.length > 5) err.push(`requerimientos: deben ser entre 2 y 5 (hay ${rq.length})`);
  rq.forEach((r, i) => {
    need(r.titulo, `requerimientos[${i + 1}].titulo`); need(r.detalle, `requerimientos[${i + 1}].detalle`);
    max(r.titulo, `requerimientos[${i + 1}].titulo`, 22); max(r.detalle, `requerimientos[${i + 1}].detalle`, 140);
    if (!F[r.icono]) err.push(`requerimientos[${i + 1}].icono "${r.icono}" no existe.`);
  });
  const sv = d.servicios || [];
  if (sv.length > 4) err.push(`servicios: máximo 4 líneas (hay ${sv.length}).`);
  sv.forEach((s, i) => { need(s.concepto, `servicios[${i + 1}].concepto`); max(s.concepto, `servicios[${i + 1}].concepto`, 48); if (!(s.valor > 0)) err.push(`servicios[${i + 1}].valor debe ser un número mayor que 0`); });
  if (err.length) { const e = new Error("VALIDACION"); e.detalles = err; throw e; }

  const mon = d.moneda || { codigo: "COP", simbolo: "$", decimales: 0, locale: "es-CO" };
  const cop = n => mon.simbolo + new Intl.NumberFormat(mon.locale || "es-CO", { maximumFractionDigits: mon.decimales || 0, minimumFractionDigits: 0 }).format(n || 0);
  const monedaNombre = { COP: "pesos colombianos (COP)", CRC: "colones costarricenses (CRC)", USD: "dólares (USD)", GTQ: "quetzales (GTQ)", DOP: "pesos dominicanos (DOP)" }[mon.codigo] || mon.codigo;
  const condMoneda = `Valores en ${monedaNombre}; los precios de plan ya incluyen impuestos.`;
  const FISCO = { COP: { ente: "DIAN", ley: "colombiana" }, CRC: { ente: "Hacienda", ley: "costarricense" }, GTQ: { ente: "SAT", ley: "guatemalteca" }, DOP: { ente: "DGII", ley: "dominicana" }, USD: { ente: "SRI", ley: "ecuatoriana" } };
  const fisco = d.fisco || FISCO[mon.codigo] || { ente: "la entidad tributaria", ley: "vigente" };
  const ENTE = fisco.ente, LEY = fisco.ley;
  const marca = d.marca || (mon.codigo === "GTQ" ? "efficaex" : "grupoeffi");
  const BRAND = marca === "efficaex"
    ? { nombre: "Efficaex", main: "efficaex-logo-color.png", circle: "logo-effi-erp.png",
        theme: { dk1: "1B2433", lt1: "FFFFFF", dk2: "00263E", lt2: "EAF3F9", accent1: "007BBE", accent2: "D10A11", accent3: "00568C", accent4: "5E6672", accent5: "AFD3EC", accent6: "6F6F6E", hlink: "00568C", folHlink: "5E6672" } }
    : { nombre: "Grupo Effi", main: "logo-grupo-effi.png", circle: "effisystems-vertical-color.png",
        theme: { dk1: "1B2433", lt1: "FFFFFF", dk2: "00164E", lt2: "EEF5FA", accent1: "00A4DC", accent2: "FFD147", accent3: "00388A", accent4: "5E6672", accent5: "B9D6E8", accent6: "6F6F6E", hlink: "00388A", folHlink: "5E6672" } };
  const tr = Array.isArray(d.transportadoras) ? d.transportadoras : [];
  const trLista = tr.length === 0 ? "" : tr.length === 1 ? tr[0] : tr.slice(0, -1).join(", ") + " y " + tr.slice(-1);
  const trFrase = tr.length ? `Con ${trLista} (próximamente más transportadoras).` : "Con las principales transportadoras del país, con y sin recaudo contraentrega.";
  const trCorta = tr.length ? `${tr.length} transportadora${tr.length > 1 ? "s" : ""}: ${trLista}` : "Con las principales transportadoras del país";
  const E = d.empresa.trim(), corto = (d.nombre_corto || E).trim(), nombre1 = d.contacto.nombre.trim().split(/\s+/)[0];
  const firma = Object.assign({}, cfg.firma, Object.fromEntries(Object.entries(d.firma || {}).filter(([, v]) => v != null && String(v).trim() !== ""))), MT = cfg.modulos_total;
  const T = { name: BRAND.nombre, headFontFace: "Montserrat", bodyFontFace: "Calibri", colors: BRAND.theme };
  const p = new P(); p.defineLayout({ name: "CARTA", width: 8.5, height: 11 }); p.layout = "CARTA";
  p.theme = { headFontFace: "Montserrat", bodyFontFace: "Calibri" }; p.title = "Propuesta Effi ERP para " + E; p.author = BRAND.nombre;
  const C = p.SchemeColor, S = p.ShapeType, W = C.background1, N = C.text2, L = C.background2, B = C.accent1, Y = C.accent2, G = C.accent4, K = C.accent3;
  const ic = async (n, c = "FFFFFF") => "image/png;base64," + (await sharp(Buffer.from(D.renderToStaticMarkup(R.createElement(F[n], { color: "#" + c, size: 256 })))).png().toBuffer()).toString("base64");
  const A = [["Comercial", "FaShoppingCart", ["Ventas y facturación: cotizaciones, pedidos y facturas", "Cartera: cuentas por cobrar y recaudo", "CRM: clientes y oportunidades"]],
  ["Operación", "FaBoxes", ["Compras: órdenes y cuentas por pagar", "Inventario: artículos, bodegas y existencias", "WMS: movimiento y almacenamiento", "Producción: órdenes para crear ensambles y kits, todo con trazabilidad de materiales"]],
  ["Finanzas", "FaWallet", ["Tesorería: bancos, caja y trazabilidad", "Contabilidad: integrada con Contaeffi", "Nómina: liquidación y empleados", `Facturación electrónica: documentos ${ENTE}`]],
  ["Logística", "FaTruck", ["Logística y envíos: guías y rastreo", "Alquiler: equipos y activos"]],
  ["Canales", "FaStore", ["Integraciones: Shopify, WordPress, Mercado Libre, API, MCP y webhooks", "EffiChat y SMS: WhatsApp, Messenger, Instagram", "Dropshipping: venta con proveedores"]],
  ["Control", "FaShieldAlt", ["Effi AI: consultas en lenguaje natural", "Administración: usuarios, perfiles y roles", "Terceros: clientes, proveedores y empleados"]]];
  const LG = [["FaWhatsapp", "25D366", "WhatsApp"], ["FaInstagram", "E4405F", "Instagram"], ["FaFacebook", "1877F2", "Facebook"], ["FaTiktok", "000000", "TikTok"]];

  for (const a of A) { a.i = await ic(a[1]); a.d = await ic(a[1], BRAND.theme.dk2); }
  const em = await sharp(AS(BRAND.circle)).metadata();
  const erp = (s, cx, cy, w) => { const h = w * em.height / em.width; s.addImage({ path: AS(BRAND.circle), x: cx - w / 2, y: cy - h / 2, w, h, altText: BRAND.circle.includes("effi-erp") ? "Logo de Effi ERP" : "Logo de Effisystems" }); };
  const m = await sharp(AS(BRAND.main)).metadata(), LR = m.height / m.width;
  const lg = (x, y, w) => ({ image: { path: AS(BRAND.main), x, y, w, h: w * LR, altText: BRAND.nombre } });
  p.defineSlideMaster({ title: "Portada", background: { color: W }, objects: [lg(.7, .6, 2.5), { rect: { x: 0, y: 8.55, w: 8.5, h: 2.45, fill: { color: N } } },
  { placeholder: { options: { name: "title", type: "title", x: .7, y: 6.1, w: 7, h: 1.4, fontSize: 36, bold: true, color: N, align: "left", valign: "top", margin: 0 }, text: "Título" } }] });
  p.defineSlideMaster({ title: "Contenido", background: { color: W }, objects: [lg(.7, .4, 1.35),
  { text: { text: "Propuesta Effi ERP para " + E, options: { x: .7, y: 10.45, w: 5, h: .25, fontSize: 10, color: G, margin: 0, isTextBox: true } } },
  { placeholder: { options: { name: "title", type: "title", x: .7, y: .95, w: 7.1, h: .6, fontSize: 26, bold: true, color: N, align: "left", valign: "top", margin: 0 }, text: "Título" } }],
  slideNumber: { x: 7.3, y: 10.45, w: .5, h: .25, fontSize: 10, color: G, align: "right", margin: 0 } });
  p.addSection({ title: "Propuesta" });
  const tx = (s, t, x, y, w, h, o = {}) => s.addText(t, { x, y, w, h, fontSize: 13, color: C.text1, margin: 0, valign: "top", isTextBox: true, ...o });
  const box = (s, x, y, w, h, c, o = {}) => s.addShape(S.roundRect, { x, y, w, h, fill: { color: c }, rectRadius: .1, ...o });
  const dot = async (s, n, x, y, dd, c = K, k) => { s.addShape(S.ellipse, { x, y, w: dd, h: dd, fill: { color: c } }); s.addImage({ data: await ic(n, k), x: x + dd * .27, y: y + dd * .27, w: dd * .46, h: dd * .46, altText: "" }); };
  const page = t => { const s = p.addSlide({ masterName: "Contenido", sectionTitle: "Propuesta" }); s.addText(t, { placeholder: "title" }); return s; };
  const ring = (s, cx, cy, dd, th, lab) => A.forEach((a, i) => {
    const g = (i * 60 + 270) % 360, c = [N, B, K][i % 3];
    s.addShape(S.blockArc, { x: cx - dd / 2, y: cy - dd / 2, w: dd, h: dd, angleRange: [(g + .7) % 360, (g + 59.3) % 360], arcThicknessRatio: th / (dd / 2), fill: { color: c }, objectName: "Anillo " + a[0] });
    const r = dd / 2 - th / 2, q = (g + 30) * Math.PI / 180, x = cx + r * Math.cos(q), y = cy + r * Math.sin(q), z = lab ? .3 : .6;
    s.addImage({ data: c == B ? a.d : a.i, x: x - z / 2, y: y - (lab ? .3 : z / 2), w: z, h: z, altText: a[0] });
    if (lab) tx(s, a[0], x - .55, y + .04, 1.1, .25, { fontSize: 12, bold: true, color: c == B ? N : W, align: "center" });
  });

  let s = p.addSlide({ masterName: "Portada", sectionTitle: "Propuesta" });
  ring(s, 5.35, 3.6, 4.7, 1.15, false); erp(s, 5.35, 3.6, 1.85);
  s.addText("Toda su operación, en un solo lugar", { placeholder: "title" });
  tx(s, "Administración, logística y tecnología en una sola plataforma.", .7, 7.65, 7, .4, { fontSize: 18, color: G });
  tx(s, "Propuesta comercial Effi ERP", .7, 8.85, 7, .3, { fontSize: 14, bold: true, color: Y });
  tx(s, [{ text: "Empresa: ", options: { color: C.accent5 } }, { text: E, options: { bold: true, color: W } }], .7, 9.2, 7.1, .45, { fontSize: E.length <= 24 ? 24 : E.length <= 34 ? 20 : 17, valign: "middle" });
  tx(s, [{ text: "Contacto: ", options: { color: C.accent5 } }, { text: d.contacto.nombre.trim() + ", " + d.contacto.cargo.trim(), options: { color: W } }], .7, 9.72, 7.1, .3, { fontSize: 15 });
  tx(s, (d.ciudad || cfg.ciudad_por_defecto) + ", " + d.fecha, .7, 10.06, 7.1, .3, { fontSize: 15, color: C.accent5 });

  s = page("Quiénes somos");
  tx(s, `${BRAND.nombre} es un ecosistema de integración logística, administrativa y tecnológica que automatiza y centraliza todas las áreas de su empresa, optimizando recursos y mejorando la eficiencia operativa. Crecemos con usted: soporte permanente, actualizaciones constantes sin costo y sin cláusulas de permanencia.`, .7, 1.65, 7.1, .95);
  tx(s, "Nuestro ecosistema", .7, 2.75, 7, .32, { fontSize: 18, bold: true, color: N });
  const ec = [["FaLaptop", "Effi ERP", "Software administrativo que centraliza toda la operación"], ["FaCode", "API, MCP y webhooks", `API abierta, MCP para IA y ${cfg.webhooks} webhooks para integrar todo`], ["FaWhatsapp"], ["FaComments", "Effi Chat", "CRM y ventas por WhatsApp, Facebook, Instagram y Telegram"], ["FaPlug", "Integración e-commerce", "Sincronización con Shopify, WordPress, Mercado Libre y más"], ["FaWarehouse", "Bodegas a nivel nacional", "Almacenamiento, alistamiento y despacho (fulfillment)"], ["FaTruck", "Dropshipping y logística", trCorta]];
  let ey = 3.12;
  for (let i = 0; i < 7; i++) {
    const y = ey;
    if (i == 2) {
      box(s, .6, y - .04, 7.3, .8, L); await dot(s, ec[i][0], .7, y + .2, .34);
      tx(s, "Vende por todas las plataformas", 1.2, y, 3.1, .36, { fontSize: 14, bold: true, color: N, valign: "middle" });
      for (let k = 0; k < 4; k++) s.addImage({ data: await ic(LG[k][0], LG[k][1]), x: 4.02 + k * .38, y: y + .05, w: .26, h: .26, altText: LG[k][2] });
      tx(s, "Integración con plataformas de automatización con IA: LucidBot, Pancake, Ecomfly y otras.", 1.2, y + .37, 6.6, .32, { fontSize: 12, valign: "middle" }); ey += .82;
    } else {
      await dot(s, ec[i][0], .7, y, .34); tx(s, ec[i][1], 1.2, y, 2.25, .34, { fontSize: 14, bold: true, color: N, valign: "middle" });
      tx(s, ec[i][2], 3.4, y, 4.4, .34, { valign: "middle", fontSize: 12 }); ey += .38;
    }
  }
  box(s, .7, 6.3, 7.1, .95, N);
  cfg.cifras.forEach((c, i) => { const x = [.95, 2.85, 5.2][i]; tx(s, c[0], x, 6.39, 2.25, .42, { fontSize: 24, bold: true, color: W }); tx(s, c[1], x, 6.82, 2.55, .28, { color: C.accent5 }); });
  tx(s, "Oferta de valor", .7, 7.42, 7, .32, { fontSize: 18, bold: true, color: N });
  const ov = [["FaLayerGroup", "Ecosistema integral", "Administración, logística y tecnología en una sola plataforma"], ["FaExpandArrowsAlt", "Escalabilidad", "La solución se adapta y crece con su empresa, sin cambiar de sistema"], ["FaSyncAlt", "Actualización sin costo", `Mejoras continuas y cambios normativos (${ENTE}) al día`], ["FaHeadset", "Soporte permanente", "Asesoría ilimitada, sin cláusulas de permanencia"], ["FaFileInvoiceDollar", "Factura electrónica", `Documentos electrónicos con consultoría ${ENTE} incluida`], ["FaRobot", "Inteligencia artificial", "Consultas en lenguaje natural sobre toda su operación"]];
  for (let i = 0; i < 6; i++) { const x = .7 + (i % 3) * 2.43, y = 7.82 + Math.floor(i / 3) * 1.24; box(s, x, y, 2.24, 1.13, L); await dot(s, ov[i][0], x + .12, y + .15, .3); tx(s, ov[i][1], x + .5, y + .15, 1.72, .3, { bold: true, color: N, valign: "middle", fontSize: 12.5 }); tx(s, ov[i][2], x + .12, y + .5, 2.02, .6, { fontSize: 12 }); }

  s = page("Su negocio, conectado con IA");
  tx(s, "Muchos ERP registran lo que pasa en su empresa. Effi también lo conecta: con la inteligencia artificial, con sus aplicaciones y con los desarrollos que su negocio necesite.", .7, 1.65, 7.1, .55, { fontSize: 14 });
  const jo = [["FaCode", "API abierta", "Conecte Effi con sus sistemas y cree desarrollos a su medida, con las características que quiera."], ["FaRobot", "MCP para IA", "Consulte y opere Effi desde Claude, ChatGPT o Gemini, según los permisos de cada usuario."], ["FaBolt", cfg.webhooks + " webhooks", "Sus sistemas se enteran y actúan de forma automática cuando algo ocurre en la operación."]];
  for (let i = 0; i < 3; i++) { const x = .7 + i * 2.43; box(s, x, 2.45, 2.24, 2.15, N); await dot(s, jo[i][0], x + .18, 2.63, .5, Y, "00164E"); tx(s, jo[i][1], x + .18, 3.23, 1.95, .32, { fontSize: 17, bold: true, color: W }); tx(s, jo[i][2], x + .18, 3.58, 1.93, .95, { fontSize: 12, color: W }); }
  tx(s, "Lo que gana su empresa", .7, 4.82, 7, .32, { fontSize: 18, bold: true, color: N });
  const ga = [["FaUsers", "Más productividad", "Crezca sin sumar personal para digitar o armar informes."], ["FaCheckCircle", "Menos errores", "El dato se registra una vez y pasa solo de un sistema a otro."], ["FaClock", "Información en línea", "Los dueños ven la operación en tiempo real y deciden a tiempo."]];
  for (let i = 0; i < 3; i++) { const y = 5.25 + i * .46; await dot(s, ga[i][0], .7, y, .36); tx(s, ga[i][1], 1.2, y, 1.95, .36, { fontSize: 14, bold: true, color: N, valign: "middle" }); tx(s, ga[i][2], 3.1, y, 4.7, .36, { valign: "middle", fontSize: 12.5 }); }
  tx(s, "Ventas automatizadas con IA", .7, 6.82, 7.1, .32, { fontSize: 18, bold: true, color: N });
  tx(s, "Todo el proceso puede ser automático, sin intervención humana: su equipo solo supervisa.", .7, 7.17, 7.1, .28);
  const st = [["1", "El cliente escribe por cualquier red social"], ["2", "La IA responde, asesora y toma el pedido"], ["3", "El pedido entra a Effi sin digitarlo"], ["4", "Effi descuenta inventario y genera la guía"]];
  for (let i = 0; i < 4; i++) {
    const x = .7 + i * 1.82; box(s, x, 7.55, 1.64, 1.02, L); tx(s, st[i][0], x + .14, 7.62, .4, .3, { fontSize: 17, bold: true, color: K }); tx(s, st[i][1], x + .14, 7.94, 1.42, .58, { fontSize: 12 });
    if (i == 0) for (let k = 0; k < 4; k++) s.addImage({ data: await ic(LG[k][0], LG[k][1]), x: x + .45 + k * .27, y: 7.66, w: .2, h: .2, altText: LG[k][2] });
  }
  tx(s, [{ text: "Se integra con: ", options: { bold: true, color: N } }, { text: "LucidBot, Ecomfly, Pancake y cualquier herramienta con API." }], .7, 8.66, 7.1, .26);
  box(s, .7, 9.02, 7.1, .98, N); await dot(s, "FaChartLine", .92, 9.24, .54, Y, "00164E");
  tx(s, "Su torre de control, siempre a la mano", 1.68, 9.13, 5.9, .3, { fontSize: 16, bold: true, color: W });
  tx(s, "Arme paneles con sus ventas, cartera, inventario y despachos. Consúltelos cuando quiera, sin esperar un informe ni una reunión.", 1.68, 9.46, 5.95, .48, { fontSize: 12, color: W });
  tx(s, "Las suscripciones a plataformas de terceros no están incluidas en esta cotización.", .7, 10.1, 7.1, .22, { fontSize: 11, color: G });

  const t4 = `Lo que ${corto} necesita, resuelto`;
  s = page(t4.length <= 34 ? t4 : "Su requerimiento, resuelto");
  tx(s, `${nombre1}, gracias por considerar a ${BRAND.nombre}. Esta propuesta reúne lo que nos solicitó: ${d.solicitud.trim().replace(/\.$/, "")}.`, .7, 1.8, 7.1, .8, { fontSize: 14 });
  const n = rq.length, pitch = n == 5 ? .95 : 1.1, hh = n == 5 ? .84 : .95;
  for (let i = 0; i < n; i++) { const y = 2.8 + i * pitch; box(s, .7, y, 7.1, hh, L); await dot(s, rq[i].icono, .88, y + (hh - .54) / 2, .54); tx(s, rq[i].titulo, 1.65, y, 1.85, hh, { fontSize: 15, bold: true, color: N, valign: "middle" }); tx(s, rq[i].detalle, 3.55, y, 4.1, hh, { valign: "middle" }); }
  const vy = 2.8 + n * pitch + .35;
  tx(s, d.ventajas_titulo || "Ventajas para su equipo", .7, vy, 7, .35, { fontSize: 19, bold: true, color: N });
  const v = [["FaPlug", "Se conecta", `API abierta, MCP, ${cfg.webhooks} webhooks y tiendas en línea.`], ["FaUserShield", "Se controla", "Usuarios, perfiles y roles para definir los accesos."], ["FaSyncAlt", "Se actualiza", `Mejoras y cambios normativos (${ENTE}) sin costo.`]];
  for (let i = 0; i < 3; i++) { const x = .7 + i * 2.43; await dot(s, v[i][0], x, vy + .6, .46, N); tx(s, v[i][1], x + .58, vy + .6, 1.6, .46, { fontSize: 15, bold: true, color: N, valign: "middle" }); tx(s, v[i][2], x, vy + 1.2, 2.2, .7); }

  s = page(`Plan ${d.plan.nombre}: ${MT} módulos`);
  ring(s, 4.25, 3.65, 3.8, 1.02, true); erp(s, 4.25, 3.65, 1.38);
  A.forEach((a, i) => {
    const x = .7 + (i % 2) * 3.65, y = [5.85, 7.2, 8.3][Math.floor(i / 2)];
    s.addShape(S.ellipse, { x, y, w: .42, h: .42, fill: { color: [N, B, K][i % 3] } }); s.addImage({ data: i % 3 == 1 ? a.d : a.i, x: x + .11, y: y + .11, w: .2, h: .2, altText: "" });
    tx(s, a[0], x + .55, y - .03, 2.8, .25, { fontSize: 15, bold: true, color: N });
    tx(s, a[2].flatMap((t, j) => { const k = t.indexOf(":"); return [{ text: t.slice(0, k), options: { bold: true } }, { text: t.slice(k), options: { breakLine: j < a[2].length - 1 } }]; }), x + .55, y + .24, 2.95, 1.1, { fontSize: 11 });
  });
  box(s, .7, 9.62, 7.1, .7, L);
  tx(s, `Los ${MT} módulos están habilitados en el plan. Effi AI incluye actualmente ${cfg.tokens_ia}. Además de esta cotización, solo tienen costo el servicio de fulfillment y bodegas, los paquetes adicionales de SMS y los fletes, que se cotizan en logística.`, .85, 9.62, 6.8, .7, { fontSize: 11, valign: "middle" });

  s = page("Effi ERP en acción");
  const im = async (f, x, y, w, alt) => { const dm = await sharp(AS(f)).metadata(), h = w * dm.height / dm.width; s.addImage({ path: AS(f), x, y, w, h, altText: alt }); s.addShape(S.rect, { x, y, w, h, fill: { color: W, transparency: 100 }, line: { color: C.accent5, width: 1 } }); return y + h; };
  tx(s, "Dashboard", .7, 1.75, 7, .3, { fontSize: 17, bold: true, color: N }); tx(s, "Indicadores de ventas, cartera, inventario y alertas al día.", .7, 2.06, 7, .28);
  let yd = await im("dash.png", .7, 2.45, 7.1, "Dashboard de ventas de Effi ERP"); yd += .3;
  tx(s, "Effi AI", .7, yd, 2.6, .3, { fontSize: 17, bold: true, color: N }); tx(s, "Pregunte en lenguaje natural, como “¿Cuánto me deben los clientes?”, y reciba la respuesta con los datos de su operación.", .7, yd + .33, 2.65, 1.4);
  let y2 = await im("ai.png", 3.6, yd + .05, 4.2, "Respuesta de Effi AI sobre cartera"); y2 += .3;
  tx(s, "Cotizador de envíos", .7, y2, 2.8, .3, { fontSize: 17, bold: true, color: N }); tx(s, "Compare transportadoras por precio, efectividad y tiempo de entrega, con descuento por volumen. " + trCorta + ".", .7, y2 + .33, 2.65, 1.5);
  await im("cot.png", 3.6, y2 + .05, 4.2, "Cotizador de envíos con varias transportadoras");
  tx(s, "Pantallas con datos de demostración. Las tarifas de envío son ilustrativas.", .7, 10.08, 7.1, .22, { fontSize: 11, color: G });

  const PERIODOS = {
    mensual:    { factor: 1,  desc: 0,  unidad: "al mes",        corto: "mes",       etiqueta: "mensual" },
    trimestral: { factor: 3,  desc: 0,  unidad: "por trimestre", corto: "trimestre", etiqueta: "trimestral" },
    semestral:  { factor: 6,  desc: 10, unidad: "por semestre",  corto: "semestre",  etiqueta: "semestral" },
    anual:      { factor: 12, desc: 20, unidad: "al año",        corto: "año",        etiqueta: "anual" }
  };
  const M = d.plan.mensual, sT = sv.reduce((a, b) => a + b.valor, 0), hasS = sv.length > 0;
  const PS = (Array.isArray(d.plan.periodos) && d.plan.periodos.length) ? d.plan.periodos : [{ periodo: d.plan.periodo || "mensual", valor_periodo: d.plan.valor_periodo, recurrentes: d.plan.recurrentes }];
  const cols = PS.slice(0, 2).map(e => {
    const pr = PERIODOS[e.periodo] || PERIODOS.mensual;
    const VP = e.valor_periodo != null ? e.valor_periodo : Math.round(M * pr.factor * (1 - pr.desc / 100));
    const rc = Array.isArray(e.recurrentes) ? e.recurrentes : [], rcT = rc.reduce((a, b) => a + (b.valor || 0), 0);
    return { per: pr, VP, rec: rc, recT: rcT, periodicTotal: VP + rcT, primer: VP + rcT + sT };
  });
  const dual = cols.length === 2, per = cols[0].per, ucase = t => t.charAt(0).toUpperCase() + t.slice(1);
  s = page("Oferta económica");
  const cw = dual ? 3.45 : 7.1;
  cols.forEach((c, i) => {
    const x = .7 + i * 3.65, osc = dual ? i === 1 : c.per.desc > 0;
    const cFill = osc ? N : L, cTxt = osc ? W : C.text1, cSub = osc ? C.accent5 : C.text1, tCol = osc ? Y : K;
    box(s, x, 1.85, cw, 2.75, cFill);
    tx(s, `Opción ${c.per.etiqueta}`, x + .25, 2.1, cw - 1.5, .3, { fontSize: dual ? 15 : 18, bold: true, color: tCol });
    if (c.per.desc > 0) { const bw = dual ? 1.25 : 1.95, bx = x + cw - bw - .2; box(s, bx, 2.08, bw, .38, Y); tx(s, `Ahorro ${c.per.desc} %`, bx, 2.08, bw, .38, { bold: true, color: N, align: "center", valign: "middle", fontSize: dual ? 11 : 13 }); }
    tx(s, [{ text: cop(c.periodicTotal), options: { fontSize: dual ? 26 : 38, bold: true } }, { text: "  " + c.per.unidad, options: { fontSize: dual ? 12 : 16 } }], x + .25, 2.55, cw - .4, .7, { color: cTxt, valign: "middle" });
    tx(s, `Primer pago: ${cop(c.primer)}`, x + .25, 3.35, cw - .4, .35, { fontSize: dual ? 14 : 18, bold: true, color: cTxt });
    tx(s, hasS ? `${ucase(c.per.etiqueta)} + servicios (pago único).` : `Pago ${c.per.unidad}.`, x + .25, 3.75, cw - .45, .5, { fontSize: dual ? 11 : 13, color: cSub });
  });
  const hd = (t, a) => ({ text: t, options: { bold: true, color: W, fill: { color: N }, align: a || "left" } }), cl = (t, a, b) => ({ text: t, options: { align: a || "left", bold: !!b, color: C.text1, valign: "middle", ...(b ? { fill: { color: L } } : {}) } });
  const head = [hd("Concepto")]; cols.forEach(c => head.push(hd(ucase(c.per.etiqueta), "right")));
  const rows = [head, [cl(`Plan ${d.plan.nombre} (${d.plan.descripcion})`, 0), ...cols.map(c => cl(`${cop(c.VP)} / ${c.per.corto}`, "right"))]];
  const recN = Math.max(...cols.map(c => c.rec.length));
  for (let r = 0; r < recN; r++) rows.push([cl(((cols[0].rec[r] || (cols[1] && cols[1].rec[r]) || {}).concepto) || "", 0), ...cols.map(c => cl(c.rec[r] ? `${cop(c.rec[r].valor)} / ${c.per.corto}` : "", "right"))]);
  sv.forEach(x => rows.push([cl(x.concepto, 0), ...cols.map(() => cl(cop(x.valor), "right"))]));
  if (hasS) rows.push([cl("Servicios adicionales (pago único)", 0, 1), ...cols.map(() => cl(cop(sT), "right", 1))]);
  rows.push([cl("Total primer pago", 0, 1), ...cols.map(c => cl(cop(c.primer), "right", 1))]);
  const rh = (sv.length + recN) > 3 ? .31 : .37;
  s.addTable(rows, { x: .7, y: 4.85, w: 7.1, colW: dual ? [3.8, 1.6, 1.7] : [5.3, 1.8], rowH: rh, fontSize: 13, margin: [.04, .1, .04, .1], border: { type: "solid", pt: .75, color: C.accent5 }, objectName: "Tabla de inversión" });
  let yy = 4.85 + rows.length * rh + .2;
  const dc = cols.filter(c => c.per.desc > 0 && c.per.factor * M - c.VP > 0).sort((a, b) => (b.per.factor * M - b.VP) - (a.per.factor * M - a.VP))[0];
  if (dc) { tx(s, `Con la opción ${dc.per.etiqueta} ahorra ${cop(dc.per.factor * M - dc.VP)} frente a ${cop(dc.per.factor * M)} de ${dc.per.factor} mensualidades.`, .7, yy, 7.1, .5, { fontSize: 14, bold: true, color: K }); yy += .6; }
  else yy += .1;
  tx(s, "Condiciones", .7, yy, 7, .3, { fontSize: 17, bold: true, color: N });
  const ivaBase = cfg.iva_servicios.replace(" en ambas opciones", "");
  const cd = [condMoneda, hasS ? (mon.codigo === "COP" ? ivaBase : ivaBase.replace("Sus valores son sin IVA.", "Sus valores ya incluyen impuestos.")) : null, "Sin cláusulas de permanencia.", (d.nota_capacitacion || "").trim() || null, (d.condicion_extra || "").trim() || null, `Propuesta válida hasta el ${d.vigencia}.`].filter(Boolean);
  tx(s, cd.map((t, i) => ({ text: t, options: { bullet: { indent: 12 }, breakLine: i < cd.length - 1, paraSpaceAfter: 4 } })), .7, yy + .37, 7.1, 10.3 - (yy + .37));

  s = page("Dónde estamos");
  tx(s, "Presencia en 5 países de Latinoamérica y Centroamérica.", .7, 1.6, 7.1, .3, { fontSize: 14 });
  s.addImage({ path: AS("map.png"), x: .7, y: 2.05, w: 7.1, h: 4.5, altText: "Mapa de presencia" });
  const pt = JSON.parse(fs.readFileSync(AS("pts.json"), "utf8")), lb = (t, k, dx, dy, w) => { const x = .7 + pt[k][0] + dx, y = 2.05 + pt[k][1] + dy; box(s, x, y, w, .32, W); tx(s, t, x, y, w, .32, { bold: true, color: N, align: "center", valign: "middle" }); };
  lb("Guatemala", "GT", -.55, .5, 1.1); lb("Costa Rica", "CR", -1.45, .05, 1.1); lb("República Dominicana", "DO", -.05, .4, 1.85); lb("Ecuador", "EC", -1.6, -.1, 1);
  for (const k of ["Med", "Cali", "Bog"]) s.addShape(S.ellipse, { x: .7 + pt[k][0] - .06, y: 2.05 + pt[k][1] - .06, w: .12, h: .12, fill: { color: Y } });
  const cx = 6.12, cy = 4.55; box(s, cx, cy, 1.5, 1.15, W); tx(s, "Colombia", cx + .15, cy + .1, 1.4, .25, { bold: true, color: N, fontSize: 14 });
  ["Medellín", "Cali", "Bogotá"].forEach((c, i) => { s.addShape(S.ellipse, { x: cx + .16, y: cy + .45 + i * .21, w: .1, h: .1, fill: { color: Y } }); tx(s, c, cx + .34, cy + .39 + i * .21, 1.2, .22, { fontSize: 12, valign: "middle" }); });
  tx(s, "Otros servicios que puede adquirir con nosotros", .7, 6.85, 7.1, .35, { fontSize: 18, bold: true, color: N });
  const os = [["FaWarehouse", "Fulfillment y bodegas", "Bogotá, Medellín y Cali: recepción, etiquetado, alistamiento y despacho."], ["FaTruck", "Logística nacional", trFrase], ["FaStore", "Dropshipping e integración\ne-commerce", "Venda con proveedores y conecte su tienda en línea."], ["FaComments", "Effi Chat (CRM) y mensajería SMS", "Atienda y venda por sus canales de mensajería."]];
  for (let i = 0; i < 4; i++) { const x = .7 + (i % 2) * 3.65, y = 7.35 + Math.floor(i / 2) * 1.3; box(s, x, y, 3.45, 1.15, L); await dot(s, os[i][0], x + .18, y + .2, .5); tx(s, os[i][1], x + .85, y + .12, 2.5, .45, { bold: true, color: N, valign: "middle", fontSize: 14 }); tx(s, os[i][2], x + .85, y + .6, 2.5, .48, { fontSize: 12 }); }
  tx(s, "Fulfillment y bodegas y los paquetes adicionales de SMS se cotizan aparte. Los fletes se cotizan en logística.", .7, 9.98, 7.1, .25, { fontSize: 12, color: G });

  s = page("Tres pasos para empezar");
  [["Confirme", dual ? `Nos indica cuál opción elige (${cols[0].per.etiqueta} o ${cols[1].per.etiqueta}) y que acepta la propuesta.` : `Nos confirma la opción ${per.etiqueta} y que acepta la propuesta.`], ["Activamos", `Habilitamos la cuenta de ${E}.`], ["Arrancamos", "Configuración inicial y capacitación."]].forEach((o, i) => { const x = .7 + i * 2.43; box(s, x, 1.85, 2.24, 1.75, L); s.addShape(S.ellipse, { x: x + .2, y: 2.03, w: .5, h: .5, fill: { color: K } }); tx(s, String(i + 1), x + .2, 2.03, .5, .5, { fontSize: 18, bold: true, color: W, align: "center", valign: "middle" }); tx(s, o[0], x + .82, 2.03, 1.35, .5, { fontSize: 16, bold: true, color: N, valign: "middle" }); tx(s, o[1], x + .2, 2.7, 1.9, .75); });
  tx(s, "La implementación, la capacitación y el acompañamiento son virtuales. Si el proyecto requiere acompañamiento presencial, se haría con viáticos a cargo del cliente, según propuesta enviada aparte.", .7, 3.8, 7.1, .72);
  tx(s, "Soporte sin costo adicional durante la permanencia del servicio", .7, 4.72, 7.1, .35, { fontSize: 17, bold: true, color: N });
  const u = [["FaWhatsapp", "Chat", "Atención por WhatsApp para resolver dudas y requerimientos."], ["FaDesktop", "Acceso remoto", "Conexión de nuestro equipo especializado para resolver fallas."], ["FaGraduationCap", "Formación continua", "Seminarios y master class virtuales periódicos sobre los módulos."], ["FaBalanceScale", "Cambios de ley", `Ajustes derivados de la legislación ${LEY}.`], ["FaSyncAlt", "Nuevas versiones", "Mejoras y versiones durante el año en vigencia, siempre que no impliquen una nueva implementación."]];
  for (let i = 0; i < 5; i++) { const y = 5.22 + i * .5; await dot(s, u[i][0], .7, y, .38, N); tx(s, u[i][1], 1.25, y, 1.7, .38, { fontSize: 14, bold: true, color: N, valign: "middle" }); tx(s, u[i][2], 3, i == 4 ? y + .07 : y, 4.8, i == 4 ? .68 : .38, { valign: i == 4 ? "top" : "middle", fontSize: 12.5 }); }
  box(s, .7, 8.12, 7.1, .85, N); tx(s, `Vigencia de la cotización: hasta el ${d.vigencia}`, 1, 8.12, 6.5, .85, { fontSize: 17, bold: true, color: W, valign: "middle" });
  tx(s, firma.nombre, .7, 9.22, 4, .3, { fontSize: 17, bold: true, color: N });
  tx(s, [firma.cargo, "Cel: " + firma.celular, firma.correo].filter(Boolean).join("\n"), .7, 9.54, 4, .7);

  const safe = E.replace(/[^\p{L}\p{N} ._-]/gu, "").replace(/\s+/g, " ").trim();
  const f = path.join(outDir, `Propuesta Effi ERP - ${safe}.pptx`);
  await p.writeFile({ fileName: f }); await applyTheme(f, T);
  return { file: f, nombreArchivo: `Propuesta Effi ERP - ${safe}.pptx` };
}

module.exports = { buildPptx };
