/* Serveur HTTPS local pour le complément (https://localhost:3000).
 * Usage : npm run serve
 * Génère et utilise les certificats de développement Office (office-addin-dev-certs).
 */
const https = require("https");
const fs = require("fs");
const path = require("path");
const certs = require("office-addin-dev-certs");

const PORT = 3000;
const ROOT = __dirname;

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon",
  ".xml": "text/xml; charset=utf-8"
};

function send(res, status, body, type) {
  res.writeHead(status, { "Content-Type": type || "text/plain; charset=utf-8" });
  res.end(body);
}

function handler(req, res) {
  let urlPath = decodeURIComponent(req.url.split("?")[0]);
  if (urlPath === "/") urlPath = "/src/taskpane/taskpane.html";
  const filePath = path.normalize(path.join(ROOT, urlPath));
  if (!filePath.startsWith(ROOT)) {
    send(res, 403, "Interdit");
    return;
  }
  fs.readFile(filePath, (error, data) => {
    if (error) {
      send(res, 404, "Introuvable : " + urlPath);
      return;
    }
    send(res, 200, data, MIME[path.extname(filePath).toLowerCase()]);
  });
}

certs
  .getHttpsServerOptions()
  .then((options) => {
    https.createServer(options, handler).listen(PORT, () => {
      console.log("");
      console.log("  Complément servi sur https://localhost:" + PORT);
      console.log("  Laissez cette fenêtre ouverte pendant l'utilisation de Word.");
      console.log("  Arrêter : Ctrl+C");
      console.log("");
    });
  })
  .catch((error) => {
    console.error("");
    console.error("  Certificats indisponibles : " + (error.message || error));
    console.error("  Relancez après avoir exécuté :  npx office-addin-dev-certs install");
    console.error("");
    process.exit(1);
  });
