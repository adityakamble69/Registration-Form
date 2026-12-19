// Vercel Serverless Function: /api/register
// Forwards POST requests to the Google Apps Script Web App.
// Environment variables required (set in Vercel dashboard):
//   GAS_WEB_APP_URL
//   RELAY_SECRET

module.exports = async function handler(req, res) {
  // CORS preflight
  if (req.method === "OPTIONS") {
    res.setHeader("Access-Control-Allow-Origin", "*");
    res.setHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
    res.setHeader("Access-Control-Allow-Headers", "Content-Type");
    res.status(204).end();
    return;
  }

  if (req.method !== "POST") {
    res.status(405).json({ ok: false, code: "SERVER_ERROR", message: "Method not allowed." });
    return;
  }

  const gasUrl = process.env.GAS_WEB_APP_URL;
  const relaySecret = process.env.RELAY_SECRET;

  if (!gasUrl || !relaySecret) {
    res.status(500).json({ ok: false, code: "SERVER_ERROR", message: "Server configuration error." });
    return;
  }

  // Normalize body
  let payload = req.body;
  if (typeof payload === "string") {
    try {
      payload = JSON.parse(payload);
    } catch (e) {
      res.status(400).json({ ok: false, code: "VALIDATION_ERROR", message: "Invalid JSON body." });
      return;
    }
  }
  if (!payload || typeof payload !== "object") {
    res.status(400).json({ ok: false, code: "VALIDATION_ERROR", message: "Missing request body." });
    return;
  }

  // Inject relay secret server-side
  payload.relaySecret = relaySecret;

  try {
    const gasResponse = await fetch(gasUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
      redirect: "follow"
    });

    let data = null;
    try {
      data = await gasResponse.json();
    } catch (e) {
      data = null;
    }

    if (!data) {
      res.status(502).json({ ok: false, code: "SERVER_ERROR", message: "Invalid response from backend." });
      return;
    }

    // Map error codes to HTTP status
    if (data.ok === true) {
      res.status(200).json(data);
    } else if (data.code === "VALIDATION_ERROR") {
      res.status(400).json(data);
    } else if (data.code === "DUPLICATE_EMAIL") {
      res.status(409).json(data);
    } else if (data.code === "RATE_LIMITED") {
      res.status(429).json(data);
    } else {
      res.status(500).json(data);
    }
  } catch (err) {
    res.status(502).json({ ok: false, code: "SERVER_ERROR", message: "Backend unreachable. Please try again." });
  }
};