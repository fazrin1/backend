const express = require("express");
const multer = require("multer");
const xlsx = require("xlsx");
const cors = require("cors");
const fs = require("fs");
const path = require("path");

const app = express();
app.use(cors());
const PORT = 5000;

// 📂 Folder penyimpanan sementara
const uploadDir = path.join(__dirname, "uploads");
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir);

// ⚙️ Konfigurasi multer (validasi hanya .xlsx)
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, uploadDir),
  filename: (req, file, cb) => cb(null, file.originalname),
});
const fileFilter = (req, file, cb) => {
  if (
    file.mimetype ===
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  ) {
    cb(null, true);
  } else {
    cb(new Error("❌ Hanya file .xlsx yang diperbolehkan"), false);
  }
};
const upload = multer({ storage, fileFilter });

// 📌 Upload file Excel
app.post("/api/upload", upload.single("file"), (req, res) => {
  res.json({ message: "✅ File berhasil diupload", filename: req.file.filename });
});

// 📌 Ambil daftar file yang sudah diupload
app.get("/api/files", (req, res) => {
  const files = fs.readdirSync(uploadDir).filter((f) => f.endsWith(".xlsx"));
  res.json(files);
});

// 📌 Ambil daftar sheet dari file
app.get("/api/sheets/:filename", (req, res) => {
  const filePath = path.join(uploadDir, req.params.filename);
  if (!fs.existsSync(filePath))
    return res.status(404).json({ error: "File tidak ditemukan" });

  const workbook = xlsx.readFile(filePath);
  res.json(workbook.SheetNames);
});

// 📌 Ambil data dari sheet tertentu (dengan rumus Hari 1–7)
app.get("/api/data/:filename/:sheet", (req, res) => {
  const filePath = path.join(uploadDir, req.params.filename);
  if (!fs.existsSync(filePath))
    return res.status(404).json({ error: "File tidak ditemukan" });

  const workbook = xlsx.readFile(filePath);
  const sheet = workbook.Sheets[req.params.sheet];
  if (!sheet) return res.status(404).json({ error: "Sheet tidak ditemukan" });

  const sheetData = xlsx.utils.sheet_to_json(sheet);

  // 🔑 ambil nilai baik dari "Sum of SAMPLE_x" atau "SAMPLE_x"
  function getValue(row, index) {
    return (
      Number(row[`Sum of SAMPLE_${index}`]) || 
      Number(row[`SAMPLE_${index}`]) || 
      0
    );
  }


  // 🔑 fungsi menjumlahkan sample
  function sumSamples(row, start, count) {
    return Number(
      Array.from({ length: count }, (_, i) => getValue(row, start + i))
        .reduce((a, b) => a + b, 0)
        .toFixed(2)
    );
  }

 const hasil = sheetData.map((row) => ({
  no_das: row["No_DAS"] || "",   // ✅ ini bakal kepanggil
  nama_das: row["DAS FFWS"] || "",
  luas_das: row["Luas_DAS"] || "",
  
  hari1: sumSamples(row, 1, 4),
  hari2: sumSamples(row, 5, 8),
  hari3: sumSamples(row, 13, 8),
  hari4: sumSamples(row, 21, 8),
  hari5: sumSamples(row, 29, 8),
  hari6: sumSamples(row, 37, 8),
  hari7: sumSamples(row, 45, 4),
}));



  res.json(hasil);
});

// 📌 Download sheet tertentu sebagai Excel
app.get("/api/download/:filename/:sheet", (req, res) => {
  const { filename, sheet } = req.params;
  const filePath = path.join(uploadDir, filename);

  if (!fs.existsSync(filePath))
    return res.status(404).json({ error: "File tidak ditemukan" });

  try {
    const workbook = xlsx.readFile(filePath);
    const worksheet = workbook.Sheets[sheet];
    if (!worksheet) return res.status(404).json({ error: "Sheet tidak ditemukan" });

    // Konversi sheet ke JSON lalu buat workbook baru
    const data = xlsx.utils.sheet_to_json(worksheet);
    const newBook = xlsx.utils.book_new();
    const newSheet = xlsx.utils.json_to_sheet(data);
    xlsx.utils.book_append_sheet(newBook, newSheet, sheet);

    const outputPath = path.join(__dirname, `${sheet}_download.xlsx`);
    xlsx.writeFile(newBook, outputPath);

    res.download(outputPath, `${sheet}.xlsx`, () => {
      fs.unlinkSync(outputPath); // hapus file sementara
    });
  } catch (err) {
    console.error("❌ Error download:", err);
    res.status(500).json({ error: "Gagal membuat file download" });
  }
});

app.listen(PORT, () => {
  console.log(`✅ Server jalan di http://localhost:${PORT}`);
});
