import https from "node:https";
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT_DIR = path.dirname(fileURLToPath(import.meta.url));
const PORT = process.env.PORT || 3000;

// Tipos MIME
const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".xml": "application/xml; charset=utf-8",
  ".ico": "image/x-icon"
};

function proxyToOllama(req, res, targetPath) {
  const rawTargetBase = req.headers["x-ollama-target"] || "http://127.0.0.1:11434";
  let targetUrl;
  try {
    const normalizedBase = rawTargetBase.replace(/\/\/localhost(?=[:/]|$)/i, "//127.0.0.1").replace(/\/$/, "");
    targetUrl = new URL(targetPath, normalizedBase + "/");
  } catch (err) {
    res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        error: `O endereço do servidor Ollama informado é inválido (${rawTargetBase}).`,
        howToFix:
          "Abra as configurações (⚙️) e digite um endereço válido começando com http:// ou https:// (por exemplo: http://localhost:11434)."
      })
    );
    return;
  }

  const client = targetUrl.protocol === "https:" ? https : http;
  const proxyHeaders = {
    "Content-Type": req.headers["content-type"] || "application/json",
    "Accept": req.headers["accept"] || "*/*"
  };
  if (req.headers["content-length"]) {
    proxyHeaders["Content-Length"] = req.headers["content-length"];
  }

  const proxyReq = client.request(
    targetUrl,
    {
      method: req.method,
      headers: proxyHeaders
    },
    (proxyRes) => {
      res.writeHead(proxyRes.statusCode || 200, {
        "Content-Type": proxyRes.headers["content-type"] || "application/json; charset=utf-8",
        "Cache-Control": "no-cache",
        "Connection": "keep-alive",
        "Access-Control-Allow-Origin": "*"
      });
      proxyRes.pipe(res);
    }
  );

  proxyReq.on("error", (err) => {
    res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        error: `Não foi possível conectar ao Ollama em ${rawTargetBase} (${err.code || err.message}).`,
        howToFix:
          "1) Certifique-se de que o aplicativo Ollama está aberto no seu computador ou execute 'ollama serve' no terminal; 2) Verifique se o endereço configurado na engrenagem (⚙️) está correto (padrão: http://localhost:11434)."
      })
    );
  });

  req.pipe(proxyReq);
}

function handleRequest(req, res) {
  // CORS Headers para suportar chamadas do Office
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, OPTIONS, POST");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, X-Ollama-Target");

  if (req.method === "OPTIONS") {
    res.writeHead(204);
    res.end();
    return;
  }

  let reqPath = req.url.split("?")[0];

  // Proxy HTTPS -> HTTP para o Ollama (evita bloqueio Mixed Content / ATS do WKWebView no Excel Desktop Mac)
  if (reqPath.startsWith("/ollama/")) {
    const ollamaPath = req.url.replace(/^\/ollama/, "");
    proxyToOllama(req, res, ollamaPath);
    return;
  }
  if (reqPath.startsWith("/api/")) {
    proxyToOllama(req, res, req.url);
    return;
  }

  if (reqPath === "/") {
    reqPath = "/index.html";
  }

  // Mapeamento explícito com path.join estático para garantir empacotamento completo de todos os arquivos
  const staticRouteMap = {
    "/index.html": path.join(ROOT_DIR, "index.html"),
    "/taskpane.html": path.join(ROOT_DIR, "src", "taskpane", "taskpane.html"),
    "/taskpane.css": path.join(ROOT_DIR, "src", "taskpane", "taskpane.css"),
    "/taskpane.js": path.join(ROOT_DIR, "src", "taskpane", "taskpane.js"),
    "/ollama-service.js": path.join(ROOT_DIR, "src", "taskpane", "ollama-service.js"),
    "/excel-commands.js": path.join(ROOT_DIR, "src", "taskpane", "excel-commands.js"),
    "/commands.html": path.join(ROOT_DIR, "src", "commands", "commands.html"),
    "/src/commands/commands.html": path.join(ROOT_DIR, "src", "commands", "commands.html"),
    "/src/shared/excel-commands.js": path.join(ROOT_DIR, "src", "shared", "excel-commands.js"),
    "/shared/excel-commands.js": path.join(ROOT_DIR, "src", "shared", "excel-commands.js"),
    "/manifest.prod.xml": path.join(ROOT_DIR, "manifest.prod.xml"),
    "/assets/hyve-logo-white.png": path.join(ROOT_DIR, "assets", "hyve-logo-white.png"),
    "/assets/icon-16.png": path.join(ROOT_DIR, "assets", "icon-16.png"),
    "/assets/icon-32.png": path.join(ROOT_DIR, "assets", "icon-32.png"),
    "/assets/icon-64.png": path.join(ROOT_DIR, "assets", "icon-64.png"),
    "/assets/icon-80.png": path.join(ROOT_DIR, "assets", "icon-80.png"),
    "/assets/icon-128.png": path.join(ROOT_DIR, "assets", "icon-128.png"),
  };

  let filePath;
  if (reqPath === "/manifest.xml") {
    const prodManifestPath = path.join(ROOT_DIR, "manifest.prod.xml");
    const devManifestPath = path.join(ROOT_DIR, "manifest.xml");
    const isCloudEnv = Boolean(process.env.VERCEL || process.env.VERCEL_ENV || process.env.AWS_LAMBDA_FUNCTION_NAME);
    if (isCloudEnv && fs.existsSync(prodManifestPath)) {
      filePath = prodManifestPath;
    } else {
      filePath = devManifestPath;
    }
  } else if (staticRouteMap[reqPath]) {
    filePath = staticRouteMap[reqPath];
  } else if (reqPath.startsWith("/assets/")) {
    filePath = path.join(ROOT_DIR, reqPath);
  } else if (reqPath.startsWith("/src/")) {
    filePath = path.join(ROOT_DIR, reqPath);
  } else if (reqPath.startsWith("/shared/")) {
    filePath = path.join(ROOT_DIR, "src", reqPath);
  } else {
    // Tenta em src/taskpane/ primeiro, depois na raiz
    const taskpanePath = path.join(ROOT_DIR, "src", "taskpane", reqPath);
    if (fs.existsSync(taskpanePath)) {
      filePath = taskpanePath;
    } else {
      filePath = path.join(ROOT_DIR, reqPath);
    }
  }

  const ext = path.extname(filePath).toLowerCase();
  const contentType = MIME_TYPES[ext] || "application/octet-stream";

  fs.readFile(filePath, (err, content) => {
    if (err) {
      if (err.code === "ENOENT") {
        res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
        res.end(
          `404: Arquivo não encontrado (${reqPath}). Como corrigir: Verifique se o caminho da URL está correto (ex: /taskpane.html) e se todos os arquivos da pasta src/taskpane/ estão presentes no projeto.`
        );
      } else {
        res.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" });
        res.end(
          `500: Erro interno ao ler arquivo no servidor (${err.message}). Como corrigir: Verifique as permissões de leitura da pasta do projeto e reinicie o servidor com 'npm start'.`
        );
      }
    } else {
      res.writeHead(200, {
        "Content-Type": contentType,
        "Cache-Control": "no-store, no-cache, must-revalidate"
      });
      res.end(content);
    }
  });
}

export default handleRequest;

// Inicia servidor local apenas quando executado diretamente via `node server.js` (npm start)
import os from "node:os";

const isServerless = Boolean(
  process.env.VERCEL ||
  process.env.VERCEL_ENV ||
  process.env.AWS_LAMBDA_FUNCTION_NAME ||
  process.env.VERCEL_INTROSPECTION_HANDLER
);

const isDirectExecution =
  !isServerless &&
  Boolean(process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url));

if (isDirectExecution) {
  const homeDir = os.homedir();
  const msDevCertKey = path.join(homeDir, ".office-addin-dev-certs", "localhost.key");
  const msDevCertCrt = path.join(homeDir, ".office-addin-dev-certs", "localhost.crt");

  let keyPath = path.join(ROOT_DIR, "certs", "localhost.key");
  let certPath = path.join(ROOT_DIR, "certs", "localhost.crt");

  // Se os certificados oficiais do Office já foram instalados no sistema, usa eles com prioridade
  if (fs.existsSync(msDevCertKey) && fs.existsSync(msDevCertCrt)) {
    keyPath = msDevCertKey;
    certPath = msDevCertCrt;
  }

  if (fs.existsSync(keyPath) && fs.existsSync(certPath)) {
    const httpsOptions = {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath)
    };

    const server = https.createServer(httpsOptions, handleRequest);
    server.on("error", (err) => {
      if (err.code === "EADDRINUSE") {
        console.error(`\n⚠️  A porta ${PORT} já está em uso por outro processo.`);
        console.error(`   Para liberar a porta, execute: kill -9 $(lsof -t -i:${PORT})\n`);
        process.exit(1);
      } else {
        throw err;
      }
    });

    server.listen(PORT, () => {
      console.log(`\n======================================================`);
      console.log(`✨ Excelia Suplemento Desktop rodando em:`);
      console.log(`   🔒 HTTPS: https://localhost:${PORT}/taskpane.html`);
      console.log(`======================================================\n`);
    });
  } else {
    // Fallback HTTP se os certificados não existirem
    const server = http.createServer(handleRequest);
    server.on("error", (err) => {
      if (err.code === "EADDRINUSE") {
        console.error(`\n⚠️  A porta ${PORT} já está em uso por outro processo.`);
        console.error(`   Para liberar a porta, execute: kill -9 $(lsof -t -i:${PORT})\n`);
        process.exit(1);
      } else {
        throw err;
      }
    });

    server.listen(PORT, () => {
      console.log(`Excelia rodando em modo HTTP: http://localhost:${PORT}/taskpane.html`);
    });
  }
}
