// Same-origin proxy: browser -> Vercel -> Google Apps Script.
// The Apps Script key is passed in the POST body and is never stored server-side.
const APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbwu5F9I717pVQ7ykrW3FdM7ii9DI0UB1WnZcEOmDh_LIHiVZM1GGk_U9jc_n0NxXrC9/exec";

module.exports = async function handler(req, res) {
  res.setHeader("Cache-Control", "no-store");
  if (req.method !== "POST") {
    res.setHeader("Allow", "POST");
    return res.status(405).json({ ok: false, error: "Gunakan metode POST." });
  }

  try {
    const body = typeof req.body === "string" ? JSON.parse(req.body) : req.body;
    if (!body || typeof body.key !== "string" || !body.key.trim()) {
      return res.status(400).json({ ok: false, error: "KUNCI Apps Script belum diisi." });
    }

    const upstream = await fetch(APPS_SCRIPT_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ key: body.key, ops: Array.isArray(body.ops) ? body.ops : [] }),
      redirect: "follow"
    });

    const raw = await upstream.text();
    let result;
    try {
      result = JSON.parse(raw);
    } catch {
      return res.status(502).json({
        ok: false,
        error: "Apps Script tidak mengirim JSON. Periksa apakah Web App sudah di-deploy dan aksesnya Anyone."
      });
    }

    return res.status(upstream.ok ? 200 : 502).json(result);
  } catch (error) {
    return res.status(502).json({
      ok: false,
      error: "Penghubung Vercel tidak dapat menghubungi Apps Script: " + (error.message || "kesalahan jaringan")
    });
  }
};
