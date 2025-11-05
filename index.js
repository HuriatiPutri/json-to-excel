import * as XLSX from "xlsx";
import fs from "fs";

// 1. Baca JSON
const jsonData = JSON.parse(fs.readFileSync("data.json", "utf8"));

// 2. Konversi ke worksheet
const worksheet = XLSX.utils.json_to_sheet(jsonData);

// 3. Buat workbook
const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, "Data");

// 4. Simpan ke file Excel
XLSX.writeFile(workbook, "output.xlsx");

console.log("✅ File Excel berhasil dibuat: output.xlsx");
