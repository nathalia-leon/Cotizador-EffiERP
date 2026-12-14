// Función serverless: genera la propuesta en PPTX o PDF.
// POST /api/generate?format=pptx|pdf   body: { datos }
const path = require("path");
const fs = require("fs");
const os = require("os");
const { buildPptx } = require("../lib/buildPptx.js");
const { buildHtml } = require("../lib/buildHtml.js");

const ASSETS = path.join(process.cwd(), "assets");
const CFG = () => JSON.parse(fs.readFileSync(path.join(ASSETS, "config-effi.json"), "utf8"));

async function readBody(req) {
  if (req.body && typeof req.body === "object") return req.body;
  return await new Promise((resolve, reject) => {
    let data = "";
    req.on("data", c => (data += c));
    req.on("end", () => { try { resolve(data ? JSON.parse(data) : {}); } catch (e) { reject(e); } });
    req.on("error", reject);
  });
}

async function htmlToPdf(html) {
  // Vercel/Lambda: puppeteer-core + @sparticuz/chromium.
  try {
    const chromium = require("@sparticuz/chromium");
    const puppeteer = require("puppeteer-core");
    const execPath = await chromium.executablePath();
    const browser = await puppeteer.launch({
      args: chromium.args,
      defaultViewport: chromium.defaultViewport,
      executablePath: execPath,
      headless: chromium.headless,
    });
    try {
      const page = await browser.newPage();
      await page.setContent(html, { waitUntil: "networkidle0" });
      return await page.pdf({ printBackground: true, width: "8.5in", height: "11in" });
    } finally { await browser.close(); }
  } catch (e) {
    // Respaldo (desarrollo local): Chrome/Chromium instalado en el sistema.
    return await localChromePdf(html);
  }
}

function localChromePdf(html) {
  const { execFileSync } = require("child_process");
  const htmlPath = path.join(os.tmpdir(), `prop-${Date.now()}.html`);
  const pdfPath = path.join(os.tmpdir(), `prop-${Date.now()}.pdf`);
  fs.writeFileSync(htmlPath, html);
  const bin = process.env.CHROME_PATH || "/usr/bin/google-chrome";
  execFileSync(bin, ["--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer", `--print-to-pdf=${pdfPath}`, htmlPath], { stdio: "ignore" });
  return fs.readFileSync(pdfPath);
}

module.exports = async (req, res) => {
  if (req.method !== "POST") { res.status(405).json({ error: "Use POST" }); return; }
  const format = (req.query && req.query.format) || (req.url.includes("format=pdf") ? "pdf" : "pptx");
  try {
    const body = await readBody(req);
    const datos = body.datos || body;
    const cfg = CFG();
    const safe = String(datos.empresa || "Empresa").replace(/[^\p{L}\p{N} ._-]/gu, "").replace(/\s+/g, " ").trim();

    if (format === "pdf") {
      const html = buildHtml(datos, { assetsDir: ASSETS, cfg });
      const pdf = await htmlToPdf(html);
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", `attachment; filename="Propuesta Effi ERP - ${safe}.pdf"`);
      res.status(200).send(pdf);
      return;
    }

    const outDir = fs.mkdtempSync(path.join(os.tmpdir(), "prop-"));
    const r = await buildPptx(datos, { assetsDir: ASSETS, cfg, outDir });
    const buf = fs.readFileSync(r.file);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
    res.setHeader("Content-Disposition", `attachment; filename="${r.nombreArchivo}"`);
    res.status(200).send(buf);
  } catch (e) {
    if (e && e.detalles) { res.status(400).json({ error: "Datos incompletos o inválidos", detalles: e.detalles }); return; }
    console.error(e);
    res.status(500).json({ error: "No se pudo generar la propuesta", mensaje: String(e && e.message || e) });
  }
};
