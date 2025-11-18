// src/server.js
import express from "express";
import basicAuth from "basic-auth";
import { buildExcelBuffer } from "./rota.js";
import path from "path";
import { fileURLToPath } from "url";

const __filename = fileURLToPath(import.meta.url);
const __dirname  = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 8080;

// Middleware to parse JSON requests
app.use(express.json());

// Basic Auth middleware
const requireAuth = (req, res, next) => {
  const creds = basicAuth(req);
  const user = process.env.BASIC_USER;
  const pass = process.env.BASIC_PASS;

  if (!user || !pass) return res.status(500).send("Server not configured.");

  if (!creds || creds.name !== user || creds.pass !== pass) {
    res.set("WWW-Authenticate", 'Basic realm="Protected"');
    return res.status(401).send("Authentication required.");
  }
  next();
};

// Apply auth to everything (or restrict to /generate if you prefer)
app.use(requireAuth);

// Static
app.use(express.static(path.join(__dirname, "..", "public")));

// Generate endpoint
app.post("/generate", async (req, res) => {
  try {
    const { month } = req.body;
    const buf = await buildExcelBuffer(month);
    const filename = month 
      ? `Cleaning_Calendar_${month}.xlsx`
      : `Cleaning_Calendar_${new Date().toISOString().slice(0,10)}.xlsx`;

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
    return res.status(200).send(Buffer.from(buf));
  } catch (e) {
    console.error("Error generating rota:", e.message);
    return res.status(500).send("Failed to generate rota");
  }
});

app.listen(PORT, () => {
  console.log(`Server listening on :${PORT}`);
});
