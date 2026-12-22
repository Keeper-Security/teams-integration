require("dotenv").config();

const http = require("http");

const HEALTH_PORT = process.env.HEALTH_PORT || 3979;

const healthServer = http.createServer((req, res) => {
  if (req.url === "/api/health" || req.url === "/health") {
    res.writeHead(200, { "Content-Type": "application/json" });
    res.end(JSON.stringify({
      status: "healthy",
      service: "keeper-teams-app",
      timestamp: new Date().toISOString(),
      uptime: process.uptime(),
    }));
  } else {
    res.writeHead(404, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ error: "Not found" }));
  }
});

// The app keeps conversation references and approval state in data/. Fail fast with a clear
// message when it is not writable (for example a volume created by a release that ran as
// root), instead of starting healthy and losing state on every write.
function checkDataDirWritable() {
  const fs = require("fs");
  const path = require("path");
  const dataDir = path.join(__dirname, "data");
  const problems = [];
  try {
    fs.mkdirSync(dataDir, { recursive: true });
    const probe = path.join(dataDir, `.write-test-${process.pid}`);
    fs.writeFileSync(probe, "");
    fs.unlinkSync(probe);
    for (const name of fs.readdirSync(dataDir)) {
      try {
        fs.accessSync(path.join(dataDir, name), fs.constants.W_OK);
      } catch {
        problems.push(name);
      }
    }
  } catch (error) {
    problems.unshift(`${dataDir} (${error.code || error.message})`);
  }
  if (problems.length === 0) return;

  const uid = typeof process.getuid === "function" ? process.getuid() : "unknown";
  console.error(
    `${new Date().toISOString()} [ERROR] [Startup] The data directory is not writable by uid ${uid}: ${problems.join(", ")}\n` +
    "  Since 1.3.0 the container runs as uid 1000. Fix the ownership of the data volume once, then start the app again:\n" +
    "    docker compose: use the docker-compose.yml from 1.3.0 or later, which fixes it automatically, or run\n" +
    "    docker run --rm -v teams-app-data:/app/data --user 0 --entrypoint chown keeper/teams-app:latest -R 1000:1000 /app/data\n" +
    "    Kubernetes: set securityContext.fsGroup: 1000 on the pod"
  );
  process.exit(1);
}

(async () => {
  checkDataDirWritable();

  // Initialize configuration from KSM (if available) before loading app
  const { initializeConfig, getConfig } = require("./config");
  await initializeConfig();
  const config = getConfig();
  
  // Set environment variables from KSM config for Teams SDK
  // The Teams SDK reads credentials from process.env, not from config object
  if (config.MicrosoftAppId) process.env.CLIENT_ID = config.MicrosoftAppId;
  if (config.MicrosoftAppPassword) process.env.CLIENT_SECRET = config.MicrosoftAppPassword;
  if (config.MicrosoftAppTenantId) process.env.TENANT_ID = config.MicrosoftAppTenantId;
  if (config.MicrosoftAppType) process.env.BOT_TYPE = config.MicrosoftAppType;
  
  // Now load the app (config is already initialized)
  const app = require("./app");
  const { createLogger } = require("./services");
  const log = createLogger('Server');
  
  healthServer.listen(HEALTH_PORT);
  
  await app.start();
  log.info(`Bot started, app listening on port ${process.env.PORT || process.env.port || 3978}`);
  
  // Log KSM status
  if (config.ksm?.enabled) {
    log.info(`Configuration loaded from KSM: ${config.ksm.loadedSections.join(', ')}`);
  }
})();
