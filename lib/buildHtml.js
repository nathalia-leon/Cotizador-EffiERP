// Genera el HTML imprimible de la propuesta (para convertir a PDF con Chrome headless).
// No es idéntico al .pptx, pero mantiene marca, datos y las pantallas reales.
const path = require("path"), fs = require("fs");

function buildHtml(d, { assetsDir, cfg }) {
  const AS = f => path.join(assetsDir, f);
  const b64 = f => "data:image/png;base64," + fs.readFileSync(AS(f)).toString("base64");
  const mon = d.moneda || { codigo: "COP", simbolo: "$", decimales: 0, locale: "es-CO" };
  const cop = n => mon.simbolo + new Intl.NumberFormat(mon.locale || "es-CO", { maximumFractionDigits: mon.decimales || 0, minimumFractionDigits: 0 }).format(n || 0);
  const monedaNombre = { COP: "pesos colombianos (COP)", CRC: "colones costarricenses (CRC)", USD: "dólares (USD)", GTQ: "quetzales (GTQ)", DOP: "pesos dominicanos (DOP)" }[mon.codigo] || mon.codigo;
  const condMoneda = `Valores en ${monedaNombre}; los precios de plan ya incluyen impuestos.`;
  const FISCO = { COP: { ente: "DIAN", ley: "colombiana" }, CRC: { ente: "Hacienda", ley: "costarricense" }, GTQ: { ente: "SAT", ley: "guatemalteca" }, DOP: { ente: "DGII", ley: "dominicana" }, USD: { ente: "SRI", ley: "ecuatoriana" } };
  const fisco = d.fisco || FISCO[mon.codigo] || { ente: "la entidad tributaria", ley: "vigente" };
  const ENTE = fisco.ente, LEY = fisco.ley;
  const marca = d.marca || (mon.codigo === "GTQ" ? "efficaex" : "grupoeffi");
  const BR = marca === "efficaex"
    ? { nombre: "Efficaex", main: "efficaex-logo-color.png", circle: "logo-effi-erp.png", map: { "#00164E": "#00263E", "#00388A": "#00568C", "#00A4DC": "#007BBE", "#FFD147": "#D10A11", "#EEF5FA": "#EAF3F9" } }
    : { nombre: "Grupo Effi", main: "logo-grupo-effi.png", circle: "effisystems-vertical-color.png", map: null };
  const tr = Array.isArray(d.transportadoras) ? d.transportadoras : [];
  const trLista = tr.length === 0 ? "" : tr.length === 1 ? tr[0] : tr.slice(0, -1).join(", ") + " y " + tr.slice(-1);
  const trFrase = tr.length ? `Con ${trLista} (próximamente más transportadoras).` : "Con las principales transportadoras del país, con y sin recaudo contraentrega.";
  const trCorta = tr.length ? `${tr.length} transportadora${tr.length > 1 ? "s" : ""}: ${trLista}` : "Con las principales transportadoras del país";
  const esc = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const E = d.empresa.trim(), corto = (d.nombre_corto || E).trim(), nombre1 = d.contacto.nombre.trim().split(/\s+/)[0];
  const firma = Object.assign({}, cfg.firma, Object.fromEntries(Object.entries(d.firma || {}).filter(([, v]) => v != null && String(v).trim() !== ""))), MT = cfg.modulos_total;
  const PERIODOS = { mensual: { factor: 1, desc: 0, unidad: "al mes", corto: "mes", etiqueta: "mensual" }, trimestral: { factor: 3, desc: 0, unidad: "por trimestre", corto: "trimestre", etiqueta: "trimestral" }, semestral: { factor: 6, desc: 10, unidad: "por semestre", corto: "semestre", etiqueta: "semestral" }, anual: { factor: 12, desc: 20, unidad: "al año", corto: "año", etiqueta: "anual" } };
  const M = d.plan.mensual, sv = d.servicios || [], sT = sv.reduce((a, b) => a + b.valor, 0), hasS = sv.length > 0;
  const PS = (Array.isArray(d.plan.periodos) && d.plan.periodos.length) ? d.plan.periodos : [{ periodo: d.plan.periodo || "mensual", valor_periodo: d.plan.valor_periodo, recurrentes: d.plan.recurrentes }];
  const cols = PS.slice(0, 2).map(e => { const pr = PERIODOS[e.periodo] || PERIODOS.mensual; const VP = e.valor_periodo != null ? e.valor_periodo : Math.round(M * pr.factor * (1 - pr.desc / 100)); const rc = Array.isArray(e.recurrentes) ? e.recurrentes : [], rcT = rc.reduce((a, b) => a + (b.valor || 0), 0); return { per: pr, VP, rec: rc, recT: rcT, periodicTotal: VP + rcT, primer: VP + rcT + sT }; });
  const dual = cols.length === 2, per = cols[0].per, ucase = t => t.charAt(0).toUpperCase() + t.slice(1);
  const dc = cols.filter(c => c.per.desc > 0 && c.per.factor * M - c.VP > 0).sort((a, b) => (b.per.factor * M - b.VP) - (a.per.factor * M - a.VP))[0];
  const logo = b64(BR.main), erp = b64(BR.circle);
  const dash = b64("dash.png"), ai = b64("ai.png"), cot = b64("cot.png"), map = b64("map.png");

  const mods = [["Comercial", ["Ventas y facturación", "Cartera", "CRM"]], ["Operación", ["Compras", "Inventario", "WMS", "Producción"]],
  ["Finanzas", ["Tesorería", "Contabilidad", "Nómina", "Facturación electrónica"]], ["Logística", ["Logística y envíos", "Alquiler"]],
  ["Canales", ["Integraciones (Shopify, API, MCP, webhooks)", "EffiChat y SMS", "Dropshipping"]], ["Control", ["Effi AI", "Administración", "Terceros"]]];
  const ov = [["Ecosistema integral", "Administración, logística y tecnología en una sola plataforma"], ["Escalabilidad", "La solución se adapta y crece con su empresa"], ["Actualización sin costo", `Mejoras continuas y cambios normativos (${ENTE}) al día`], ["Soporte permanente", "Asesoría ilimitada, sin cláusulas de permanencia"], ["Factura electrónica", `Documentos electrónicos con consultoría ${ENTE} incluida`], ["Inteligencia artificial", "Consultas en lenguaje natural sobre toda su operación"]];
  const sop = [["Chat", "Atención por WhatsApp para resolver dudas y requerimientos."], ["Acceso remoto", "Conexión de nuestro equipo especializado para resolver fallas."], ["Formación continua", "Seminarios y master class virtuales periódicos sobre los módulos."], ["Cambios de ley", `Ajustes derivados de la legislación ${LEY}.`], ["Nuevas versiones", "Mejoras y versiones durante el año en vigencia, siempre que no impliquen una nueva implementación."]];

  const rows = [];
  rows.push(`<tr><td>Plan ${esc(d.plan.nombre)} (${esc(d.plan.descripcion)})</td>${cols.map(c => `<td class="r">${cop(c.VP)} / ${c.per.corto}</td>`).join("")}</tr>`);
  const recN = Math.max(...cols.map(c => c.rec.length));
  for (let r = 0; r < recN; r++) rows.push(`<tr><td>${esc(((cols[0].rec[r] || (cols[1] && cols[1].rec[r]) || {}).concepto) || "")}</td>${cols.map(c => `<td class="r">${c.rec[r] ? cop(c.rec[r].valor) + " / " + c.per.corto : ""}</td>`).join("")}</tr>`);
  sv.forEach(x => rows.push(`<tr><td>${esc(x.concepto)}</td>${cols.map(() => `<td class="r">${cop(x.valor)}</td>`).join("")}</tr>`));
  if (hasS) rows.push(`<tr class="sub"><td>Servicios adicionales (pago único)</td>${cols.map(() => `<td class="r">${cop(sT)}</td>`).join("")}</tr>`);
  rows.push(`<tr class="tot"><td>Total primer pago</td>${cols.map(c => `<td class="r">${cop(c.primer)}</td>`).join("")}</tr>`);

  const ivaBase = cfg.iva_servicios.replace(" en ambas opciones", "");
  const cond = [condMoneda, hasS ? (mon.codigo === "COP" ? ivaBase : ivaBase.replace("Sus valores son sin IVA.", "Sus valores ya incluyen impuestos.")) : null, "Sin cláusulas de permanencia.", (d.nota_capacitacion || "").trim() || null, (d.condicion_extra || "").trim() || null, `Propuesta válida hasta el ${d.vigencia}.`].filter(Boolean);

  const req = (d.requerimientos || []).map(r => `<div class="rcard"><div class="rt">${esc(r.titulo)}</div><div class="rd">${esc(r.detalle)}</div></div>`).join("");

  let __html = `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><style>
  @page{size:Letter;margin:0;}
  *{box-sizing:border-box;-webkit-print-color-adjust:exact;print-color-adjust:exact;}
  body{margin:0;font-family:Helvetica,Arial,sans-serif;color:#1B2433;}
  .page{width:8.5in;height:11in;padding:.7in;position:relative;page-break-after:always;overflow:hidden;}
  .page:last-child{page-break-after:auto;}
  .hdr{height:.5in;margin-bottom:.15in;} .hdr img{height:.42in;}
  h1.cover{font-size:34pt;color:#00164E;margin:.1in 0 .1in;line-height:1.05;}
  h2{font-size:21pt;color:#00164E;margin:0 0 .12in;}
  h3{font-size:13pt;color:#00164E;margin:.12in 0 .05in;}
  p{font-size:11pt;line-height:1.4;margin:0 0 .08in;}
  .muted{color:#5E6672;font-size:9pt;}
  .foot{position:absolute;left:.7in;bottom:.4in;font-size:8pt;color:#5E6672;}
  .pg{position:absolute;right:.7in;bottom:.4in;font-size:8pt;color:#5E6672;}
  .cover-wrap{position:absolute;left:.7in;right:.7in;top:1.1in;text-align:center;}
  .cover-wrap img.erp{width:2in;margin:.2in 0;}
  .coverbar{position:absolute;left:0;right:0;bottom:0;background:#00164E;color:#fff;padding:.35in .7in .5in;}
  .coverbar .k{color:#B9D6E8;} .coverbar .big{font-size:20pt;font-weight:bold;}
  .grid2{display:grid;grid-template-columns:1fr 1fr;gap:.14in;}
  .grid3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:.14in;}
  .card{background:#EEF5FA;border-radius:9px;padding:.14in;}
  .card b{color:#00164E;}
  .stats{background:#00164E;color:#fff;border-radius:9px;padding:.16in;display:grid;grid-template-columns:1fr 1fr 1fr;gap:.1in;margin:.14in 0;}
  .stats .n{font-size:17pt;font-weight:bold;} .stats .l{color:#B9D6E8;font-size:9.5pt;}
  table{width:100%;border-collapse:collapse;margin:.1in 0;font-size:10.5pt;}
  th{background:#00164E;color:#fff;text-align:left;padding:6px 8px;} th.r,td.r{text-align:right;}
  td{padding:6px 8px;border-bottom:1px solid #B9D6E8;}
  tr.sub td,tr.tot td{background:#EEF5FA;font-weight:bold;}
  .pricecards{display:grid;grid-template-columns:${dual ? "1fr 1fr" : "1fr"};gap:.18in;margin-bottom:.12in;}
  .pc{border-radius:10px;padding:.2in;} .pc.m{background:#EEF5FA;} .pc.a{background:#00164E;color:#fff;}
  .pc .lab{font-weight:bold;font-size:13pt;} .pc.m .lab{color:#00388A;} .pc.a .lab{color:#FFD147;}
  .pc .amt{font-size:26pt;font-weight:bold;margin:.06in 0;} .pc.a .amt{color:#fff;}
  .badge{display:inline-block;background:#FFD147;color:#00164E;font-weight:bold;border-radius:20px;padding:2px 12px;font-size:10pt;margin-left:8px;}
  .rcard{background:#EEF5FA;border-radius:9px;padding:.12in;margin-bottom:.1in;}
  .rcard .rt{font-weight:bold;color:#00164E;} .rcard .rd{font-size:10.5pt;}
  .shot{width:100%;border:1px solid #B9D6E8;border-radius:4px;}
  .two{display:grid;grid-template-columns:1.1fr 1.6fr;gap:.14in;align-items:start;margin:.1in 0;}
  .bars{border-top:2px solid #FFD147;}
  .banner{background:#00164E;color:#fff;border-radius:9px;padding:.14in;margin:.14in 0;font-weight:bold;}
  ul{margin:.05in 0 0 .2in;padding:0;} li{font-size:10.5pt;margin-bottom:3px;}
  .steps{display:grid;grid-template-columns:1fr 1fr 1fr;gap:.14in;}
  .step .num{display:inline-block;width:.34in;height:.34in;line-height:.34in;text-align:center;background:#00388A;color:#fff;border-radius:50%;font-weight:bold;}
  .sign{margin-top:.2in;} .sign .nm{font-weight:bold;color:#00164E;font-size:13pt;}
  </style></head><body>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div>
    <div class="cover-wrap"><img class="erp" src="${erp}"></div>
    <h1 class="cover" style="position:absolute;left:.7in;bottom:3.1in;">Toda su operación,<br>en un solo lugar</h1>
    <p class="muted" style="position:absolute;left:.7in;bottom:2.75in;font-size:13pt;">Administración, logística y tecnología en una sola plataforma.</p>
    <div class="coverbar">
      <div class="k" style="color:#FFD147;font-weight:bold;">Propuesta comercial Effi ERP</div>
      <div class="big" style="margin-top:.08in;">Empresa: ${esc(E)}</div>
      <div><span class="k">Contacto:</span> ${esc(d.contacto.nombre)}, ${esc(d.contacto.cargo)}</div>
      <div class="k">${esc(d.ciudad || cfg.ciudad_por_defecto)}, ${esc(d.fecha)}</div>
    </div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Quiénes somos</h2>
    <p>${BR.nombre} es un ecosistema de integración logística, administrativa y tecnológica que automatiza y centraliza todas las áreas de su empresa, optimizando recursos y mejorando la eficiencia operativa. Crecemos con usted: soporte permanente, actualizaciones constantes sin costo y sin cláusulas de permanencia.</p>
    <div class="stats">${cfg.cifras.map(c => `<div><div class="n">${esc(c[0])}</div><div class="l">${esc(c[1])}</div></div>`).join("")}</div>
    <h3>Oferta de valor</h3>
    <div class="grid3">${ov.map(o => `<div class="card"><b>${esc(o[0])}</b><div style="font-size:10.5pt;">${esc(o[1])}</div></div>`).join("")}</div>
    <div class="foot">Propuesta Effi ERP para ${esc(E)}</div><div class="pg">2</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Su negocio, conectado con IA</h2>
    <p>Muchos ERP registran lo que pasa en su empresa. Effi también lo conecta: con la inteligencia artificial, con sus aplicaciones y con los desarrollos que su negocio necesite.</p>
    <div class="grid3">
      <div class="card" style="background:#00164E;color:#fff;"><b style="color:#FFD147;">API abierta</b><div style="font-size:10.5pt;">Conecte Effi con sus sistemas y cree desarrollos a su medida.</div></div>
      <div class="card" style="background:#00164E;color:#fff;"><b style="color:#FFD147;">MCP para IA</b><div style="font-size:10.5pt;">Opere Effi desde Claude, ChatGPT o Gemini, según permisos.</div></div>
      <div class="card" style="background:#00164E;color:#fff;"><b style="color:#FFD147;">${esc(cfg.webhooks)} webhooks</b><div style="font-size:10.5pt;">Sus sistemas actúan automáticamente cuando algo ocurre.</div></div>
    </div>
    <h3>Ventas automatizadas con IA</h3>
    <p>Todo el proceso puede ser automático, sin intervención humana: su equipo solo supervisa. El cliente escribe por redes → la IA responde y toma el pedido → entra a Effi sin digitarlo → Effi descuenta inventario y genera la guía.</p>
    <div class="banner">Su torre de control, siempre a la mano: arme paneles con sus ventas, cartera, inventario y despachos, y consúltelos cuando quiera.</div>
    <p class="muted">Las suscripciones a plataformas de terceros no están incluidas en esta cotización.</p>
    <div class="foot">Propuesta Effi ERP para ${esc(E)}</div><div class="pg">3</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Lo que ${esc(corto)} necesita, resuelto</h2>
    <p>${esc(nombre1)}, gracias por considerar a ${BR.nombre}. Esta propuesta reúne lo que nos solicitó: ${esc(d.solicitud.trim().replace(/\.$/, ""))}.</p>
    ${req}
    <h3>${esc(d.ventajas_titulo || "Ventajas para su equipo")}</h3>
    <div class="grid3">
      <div class="card"><b>Se conecta</b><div style="font-size:10.5pt;">API abierta, MCP, ${esc(cfg.webhooks)} webhooks y tiendas en línea.</div></div>
      <div class="card"><b>Se controla</b><div style="font-size:10.5pt;">Usuarios, perfiles y roles para definir los accesos.</div></div>
      <div class="card"><b>Se actualiza</b><div style="font-size:10.5pt;">Mejoras y cambios normativos (${ENTE}) sin costo.</div></div>
    </div>
    <div class="foot">Propuesta Effi ERP para ${esc(E)}</div><div class="pg">4</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Plan ${esc(d.plan.nombre)}: ${MT} módulos</h2>
    <div class="grid2">${mods.map(m => `<div class="card"><b>${esc(m[0])}</b><ul>${m[1].map(x => `<li>${esc(x)}</li>`).join("")}</ul></div>`).join("")}</div>
    <p class="muted" style="margin-top:.12in;">Los ${MT} módulos están habilitados en el plan. Effi AI incluye actualmente ${esc(cfg.tokens_ia)}. Además de esta cotización, solo tienen costo el fulfillment y bodegas, los paquetes adicionales de SMS y los fletes, que se cotizan en logística.</p>
    <div class="foot">Propuesta Effi ERP para ${esc(E)}</div><div class="pg">5</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Effi ERP en acción</h2>
    <h3>Dashboard</h3><p class="muted">Indicadores de ventas, cartera, inventario y alertas al día.</p>
    <img class="shot" src="${dash}">
    <div class="two">
      <div><h3>Effi AI</h3><p style="font-size:10.5pt;">Pregunte en lenguaje natural, como “¿Cuánto me deben los clientes?”, y reciba la respuesta con los datos de su operación.</p>
      <h3>Cotizador de envíos</h3><p style="font-size:10.5pt;">Compare transportadoras por precio, efectividad y tiempo de entrega. ${esc(trCorta)}.</p></div>
      <div><img class="shot" src="${ai}" style="margin-bottom:.1in;"><img class="shot" src="${cot}"></div>
    </div>
    <div class="foot">Pantallas con datos de demostración.</div><div class="pg">6</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Oferta económica</h2>
    <div class="pricecards">
      ${cols.map((c, i) => { const osc = dual ? i === 1 : c.per.desc > 0; return `<div class="pc ${osc ? "a" : "m"}"><div class="lab">Opción ${c.per.etiqueta} ${c.per.desc > 0 ? `<span class="badge">Ahorro ${c.per.desc} %</span>` : ""}</div><div class="amt">${cop(c.periodicTotal)} <span style="font-size:12pt;">${c.per.unidad}</span></div><div><b>Primer pago: ${cop(c.primer)}</b></div><div style="font-size:10pt;">${hasS ? `${ucase(c.per.etiqueta)} + servicios (pago único).` : `Pago ${c.per.unidad}.`}</div></div>`; }).join("")}
    </div>
    <table><tr><th>Concepto</th>${cols.map(c => `<th class="r">${ucase(c.per.etiqueta)}</th>`).join("")}</tr>${rows.join("")}</table>
    ${dc ? `<p style="color:#00388A;font-weight:bold;">Con la opción ${dc.per.etiqueta} ahorra ${cop(dc.per.factor * M - dc.VP)} frente a ${cop(dc.per.factor * M)} de ${dc.per.factor} mensualidades.</p>` : ""}
    <h3>Condiciones</h3><ul>${cond.map(c => `<li>${esc(c)}</li>`).join("")}</ul>
    <div class="foot">Propuesta Effi ERP para ${esc(E)}</div><div class="pg">7</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Dónde estamos</h2>
    <p>Presencia en 5 países de Latinoamérica y Centroamérica: Colombia (Medellín, Cali y Bogotá), Ecuador, República Dominicana, Costa Rica y Guatemala.</p>
    <img class="shot" src="${map}" style="border:none;">
    <h3>Otros servicios que puede adquirir con nosotros</h3>
    <div class="grid2">
      <div class="card"><b>Fulfillment y bodegas</b><div style="font-size:10.5pt;">Bogotá, Medellín y Cali: recepción, etiquetado, alistamiento y despacho.</div></div>
      <div class="card"><b>Logística nacional</b><div style="font-size:10.5pt;">${esc(trFrase)}</div></div>
      <div class="card"><b>Dropshipping e integración e-commerce</b><div style="font-size:10.5pt;">Venda con proveedores y conecte su tienda en línea.</div></div>
      <div class="card"><b>Effi Chat (CRM) y mensajería SMS</b><div style="font-size:10.5pt;">Atienda y venda por sus canales de mensajería.</div></div>
    </div>
    <div class="foot">Propuesta Effi ERP para ${esc(E)}</div><div class="pg">8</div>
  </div>

  <div class="page">
    <div class="hdr"><img src="${logo}"></div><h2>Tres pasos para empezar</h2>
    <div class="steps">
      <div class="card step"><span class="num">1</span> <b>Confirme</b><p style="font-size:10.5pt;">${dual ? `Nos indica cuál opción elige (${cols[0].per.etiqueta} o ${cols[1].per.etiqueta}) y que acepta la propuesta.` : `Nos confirma la opción ${per.etiqueta} y que acepta la propuesta.`}</p></div>
      <div class="card step"><span class="num">2</span> <b>Activamos</b><p style="font-size:10.5pt;">Habilitamos la cuenta de ${esc(E)}.</p></div>
      <div class="card step"><span class="num">3</span> <b>Arrancamos</b><p style="font-size:10.5pt;">Configuración inicial y capacitación.</p></div>
    </div>
    <p style="margin-top:.14in;">La implementación, la capacitación y el acompañamiento son virtuales. Si el proyecto requiere acompañamiento presencial, se haría con viáticos a cargo del cliente, según propuesta enviada aparte.</p>
    <h3>Soporte sin costo adicional durante la permanencia del servicio</h3>
    <ul>${sop.map(x => `<li><b>${esc(x[0])}:</b> ${esc(x[1])}</li>`).join("")}</ul>
    <div class="banner" style="text-align:center;">Vigencia de la cotización: hasta el ${esc(d.vigencia)}</div>
    <div class="sign"><div class="nm">${esc(firma.nombre)}</div><div style="font-size:10.5pt;">${esc(firma.cargo)}<br>Cel: ${esc(firma.celular)}<br>${esc(firma.correo)}</div></div>
    <div class="pg">9</div>
  </div>

  </body></html>`;
  if (BR.map) for (const [k, v] of Object.entries(BR.map)) __html = __html.split(k).join(v);
  return __html;
}

module.exports = { buildHtml };
