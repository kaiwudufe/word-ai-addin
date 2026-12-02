/* Development-only static server.
   The add-in has no backend: the task pane calls the AI provider directly, so
   this file exists only to serve src/ and assets/ over HTTPS with a trusted
   local certificate while testing in Word. */

const express = require("express");
const https = require("https");
const { getHttpsServerOptions } = require("office-addin-dev-certs");

const PORT = 9000;
const app = express();
app.use(express.static(__dirname));

async function start() {
  const options = await getHttpsServerOptions();
  https.createServer(options, app).listen(PORT, () => {
    console.log(`Add-in dev server: https://localhost:${PORT}/src/taskpane.html`);
  });
}

start().catch((err) => {
  console.error("Failed to start dev server:", err);
  process.exit(1);
});
