import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");

const DEFAULT_PROD_URL = "https://excelia-ten.vercel.app";
const rawUrl = process.argv[2] || process.env.PUBLIC_URL || DEFAULT_PROD_URL;

let parsedUrl;
try {
  parsedUrl = new URL(rawUrl);
} catch {
  console.error(`Erro: A URL informada é inválida (${rawUrl}).`);
  console.error(`Como corrigir: Informe uma URL completa iniciando com https:// (exemplo: npm run manifest:prod -- https://excelia-ten.vercel.app).`);
  process.exit(1);
}

if (parsedUrl.protocol !== "https:") {
  console.error("Erro: O Microsoft Office exige que a URL do suplemento utilize protocolo seguro (HTTPS).");
  console.error(`Como corrigir: Substitua http:// por https:// na URL informada (exemplo: https://${parsedUrl.host}).`);
  process.exit(1);
}

const cleanBaseUrl = parsedUrl.origin;
const templatePath = path.join(rootDir, "manifest.xml");
const outputPath = path.join(rootDir, "manifest.prod.xml");

const xml = fs.readFileSync(templatePath, "utf-8");
const prodXml = xml.replaceAll("https://localhost:3000", cleanBaseUrl);

fs.writeFileSync(outputPath, prodXml, "utf-8");
console.log(`✓ Manifesto de produção gerado em: ${outputPath}`);
console.log(`  URL configurada: ${cleanBaseUrl}`);

