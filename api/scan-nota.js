const rateLimitMap = new Map();
const EXPECTED_APP_TOKEN = "obe_sec_8f92a1c4e7b3d605";

export default async function handler(req, res) {
  // CORS support untuk request lintas origin dari aplikasi Android APK (WebViewAssetLoader)
  const reqOrigin = String(req.headers.origin || "");
  const allowedCorsOrigins = [
    "https://appassets.androidplatform.net",
    "https://aplikasi-kasir-geprek.vercel.app",
    "https://kasir-obe.vercel.app"
  ];
  if (
    allowedCorsOrigins.includes(reqOrigin) ||
    reqOrigin.startsWith("http://localhost") ||
    reqOrigin.startsWith("http://127.0.0.1")
  ) {
    res.setHeader("Access-Control-Allow-Origin", reqOrigin);
    res.setHeader("Vary", "Origin");
  }
  res.setHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");

  if (req.method === "OPTIONS") {
    return res.status(204).end();
  }

  if (req.method !== "POST") {
    return res.status(405).json({ status: "ERROR", message: "Method Not Allowed" });
  }

  // 1. Origin & Token Guard
  const origin = String(req.headers.origin || req.headers.referer || "").toLowerCase();
  const bodyToken = req.body && req.body.appToken;
  const isAllowedOrigin =
    origin.includes("aplikasi-kasir-geprek.vercel.app") ||
    origin.includes("kasir-obe.vercel.app") ||
    origin.includes("appassets.androidplatform.net") ||
    origin.includes("localhost") ||
    origin.includes("127.0.0.1");

  if (!isAllowedOrigin && bodyToken !== EXPECTED_APP_TOKEN) {
    return res.status(403).json({ status: "ERROR", message: "Forbidden: Unauthorized origin" });
  }

  // 2. Simple IP Rate Limiter (Max 12 requests / minute per IP)
  const clientIp = String(req.headers["x-forwarded-for"] || req.socket?.remoteAddress || "unknown").split(",")[0].trim();
  const now = Date.now();
  const windowMs = 60 * 1000;
  const recentHits = (rateLimitMap.get(clientIp) || []).filter(ts => now - ts < windowMs);
  if (recentHits.length >= 12) {
    return res.status(429).json({ status: "ERROR", message: "Terlalu banyak permintaan scan. Tunggu 1 menit." });
  }
  recentHits.push(now);
  rateLimitMap.set(clientIp, recentHits);

  const apiKey = process.env.GEMINI_API_KEY || process.env.GEMINI_BACKUP_KEY;
  if (!apiKey) {
    return res.status(500).json({
      status: "ERROR",
      message: "GEMINI_API_KEY belum dikonfigurasi di Environment Variables Vercel"
    });
  }

  try {
    const { photoBase64 } = req.body || {};
    if (!photoBase64) {
      return res.status(400).json({ status: "ERROR", message: "Foto nota tidak ditemukan" });
    }

    // 3. Payload Size Guard (Maks ~4.5MB Base64)
    if (String(photoBase64).length > 6000000) {
      return res.status(413).json({ status: "ERROR", message: "Ukuran foto terlalu besar (Maks 4.5MB)" });
    }

    let cleanBase64 = String(photoBase64);
    let mimeType = "image/jpeg";
    if (cleanBase64.includes(",")) {
      const parts = cleanBase64.split(",");
      const match = parts[0].match(/:(.*?);/);
      if (match) mimeType = match[1];
      cleanBase64 = parts[1];
    }

    const promptText =
      "Kamu adalah asisten kasir ahli pembaca nota/struk belanja untuk warung makan ayam geprek di Indonesia. " +
      "Analisis foto nota belanja ini (struk cetak / bon tulisan tangan pasar) dan ekstrak daftar barang belanjaan, berat/kuantitas, dan harga masing-masing.\n\n" +
      "Aturan:\n" +
      "1. Format output WAJIB HANYA berupa JSON Array murni: [{\"desc\": string, \"weight\": string, \"amount\": number}].\n" +
      "2. 'desc': Nama barang (contoh: 'Ayam Potong', 'Cabai Rawit Merah', 'Minyak Goreng 2L', 'Bawang Putih').\n" +
      "3. 'weight': Berat atau satuan (contoh: '10 kg', '2 kg', '1 ikat', '2 bungkus'). Jika tidak ada, isi string kosong (\"\").\n" +
      "4. 'amount': Harga total item tersebut dalam angka bulat murni (contoh: 240000, 35000).\n" +
      "5. Abaikan baris tanggal, jam, nomor nota, dan baris 'TOTAL' / 'GRAND TOTAL'.\n" +
      "6. Jika foto buram atau tidak ada barang yang terbaca, kembalikan [].";

    const payloadObj = {
      contents: [{
        parts: [
          { text: promptText },
          { inlineData: { mimeType, data: cleanBase64 } }
        ]
      }],
      generationConfig: {
        responseMimeType: "application/json",
        temperature: 0.1
      }
    };

    const models = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash"];
    let items = [];

    for (const m of models) {
      try {
        const resp = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${m}:generateContent?key=${apiKey}`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payloadObj)
        });

        if (resp.ok) {
          const data = await resp.json();
          const rawText = data?.candidates?.[0]?.content?.parts?.[0]?.text;
          if (rawText) {
            let clean = rawText.trim();
            if (clean.startsWith("```json")) {
              clean = clean.replace(/^```json\s*/i, "").replace(/\s*```$/, "");
            } else if (clean.startsWith("```")) {
              clean = clean.replace(/^```\s*/, "").replace(/\s*```$/, "");
            }
            const parsed = JSON.parse(clean);
            if (Array.isArray(parsed)) {
              items = parsed
                .filter(it => it && (it.desc || it.amount))
                .map(it => ({
                  desc: String(it.desc || "").trim(),
                  weight: String(it.weight || "").trim(),
                  amount: Number(it.amount) || 0
                }));
              break;
            }
          }
        }
      } catch (err) {
        // Coba model berikutnya jika gagal
      }
    }

    return res.status(200).json({ status: "OK", items });
  } catch (err) {
    return res.status(500).json({ status: "ERROR", message: err.message || "Gagal memproses nota" });
  }
}
