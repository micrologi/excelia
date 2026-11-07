import https from "node:https";
import http from "node:http";

export default function handler(req, res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, OPTIONS, POST");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, X-Ollama-Target");

  if (req.method === "OPTIONS") {
    res.writeHead(204);
    res.end();
    return;
  }

  const rawTargetBase = req.headers["x-ollama-target"] || process.env.OLLAMA_BASE_URL || "";
  if (!rawTargetBase) {
    res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        error: "Endereço do servidor Ollama não foi informado.",
        howToFix:
          "Abra as configurações do suplemento (ícone de engrenagem ⚙️ no topo do painel), preencha o campo 'Endereço do Servidor Ollama' (por exemplo: http://localhost:11434) e clique em 'Salvar Configurações'."
      })
    );
    return;
  }

  let targetUrl;
  try {
    const normalizedBase = rawTargetBase.replace(/\/$/, "");
    const reqUrlObj = new URL(req.url || "/", "http://localhost");
    const rewrittenPath = reqUrlObj.searchParams.get("__path");
    let ollamaPath;
    if (rewrittenPath) {
      reqUrlObj.searchParams.delete("__path");
      const remainingSearch = reqUrlObj.searchParams.toString();
      ollamaPath = `/${rewrittenPath.replace(/^\/+/, "")}${remainingSearch ? `?${remainingSearch}` : ""}`;
    } else {
      ollamaPath = (req.url || "").replace(/^\/ollama/, "") || "/";
    }
    targetUrl = new URL(ollamaPath, normalizedBase + "/");
  } catch (err) {
    res.writeHead(400, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        error: `O endereço do servidor Ollama informado é inválido (${rawTargetBase}).`,
        howToFix:
          "Abra as configurações (⚙️) e informe uma URL válida começando com http:// ou https:// (por exemplo: http://localhost:11434)."
      })
    );
    return;
  }

  const isLoopback =
    targetUrl.hostname === "localhost" ||
    targetUrl.hostname === "127.0.0.1" ||
    targetUrl.hostname === "::1";

  if (isLoopback) {
    res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        error: "Não é possível acessar o endereço local (localhost) a partir de um proxy remoto.",
        howToFix:
          "Configure a variável OLLAMA_ORIGINS=\"*\" na sua máquina local e reinicie o Ollama para conectar diretamente pelo cliente, ou informe um endereço HTTPS acessível externamente."
      })
    );
    return;
  }

  const client = targetUrl.protocol === "https:" ? https : http;
  const proxyHeaders = {
    "Content-Type": req.headers["content-type"] || "application/json",
    Accept: req.headers["accept"] || "*/*"
  };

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
        "Access-Control-Allow-Origin": "*"
      });
      proxyRes.pipe(res);
    }
  );

  proxyReq.on("error", (err) => {
    res.writeHead(502, { "Content-Type": "application/json; charset=utf-8" });
    res.end(
      JSON.stringify({
        error: `Não foi possível conectar ao servidor Ollama em ${rawTargetBase} (${err.code || err.message}).`,
        howToFix:
          "1) Verifique se o servidor Ollama está ligado e acessível no endereço informado; 2) Confirme se a porta e o protocolo (http/https) estão corretos nas configurações (⚙️)."
      })
    );
  });

  if (req.body && typeof req.body === "object" && !Buffer.isBuffer(req.body)) {
    proxyReq.write(JSON.stringify(req.body));
    proxyReq.end();
  } else if (req.body) {
    proxyReq.write(req.body);
    proxyReq.end();
  } else {
    req.pipe(proxyReq);
  }
}
