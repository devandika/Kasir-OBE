export default async function handler(req, res) {
  if (req.method !== "POST") {
    return res.status(405).json({ status: "ERROR", message: "Method Not Allowed" });
  }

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
