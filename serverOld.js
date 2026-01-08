import express from "express";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import xlsx from "xlsx";
import cors from "cors";

const app = express();
const PORT = 5000;

app.use(cors());
app.use(express.json({ limit: "50mb" }));

// Setup __dirname in ES modules
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// ✅ Serve frontend folder as static
app.use(express.static(path.join(__dirname, "frontend")));

// ✅ Serve index_Final.html as default page
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "frontend", "index_Final.html"));
});

// Load Excel workbook
const workbook = xlsx.readFile("./Quinnox TOPP - IQ scoring V1.xlsx");
const allsheetNames = workbook.SheetNames;
const allowedSheets = ["Technology", "Operating Model", "Process", "People"];
const sheetNames = allsheetNames.filter((name) => allowedSheets.includes(name));

// Get sheet names
app.get("/sheets", (req, res) => {
  res.json(sheetNames);
});

// Get unique values from Column C
app.get("/sheet/:name", (req, res) => {
  const sheetName = req.params.name;
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) return res.status(404).json({ error: "Sheet not found" });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });
  const colCValues = jsonData.map((row) => row[2]).filter(Boolean);
  const uniqueCValues = [...new Set(colCValues.slice(1))];

  res.json(uniqueCValues);
});

// Get unique values from Column A
app.get("/sheet1/:name", (req, res) => {
  const sheetName = req.params.name;
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) return res.status(404).json({ error: "Sheet not found" });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 }).slice(2);
  const colAValues = jsonData.map((row) => row[0]).filter(Boolean);
  const uniqueAValues = [...new Set(colAValues.slice(1))];

  res.json(uniqueAValues);
});

// Category → questions mapping
app.get("/data/:name", (req, res) => {
  const sheetName = req.params.name;
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) return res.status(404).json({ error: "Sheet not found" });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });

  const grouped = {};
  jsonData.forEach((row, index) => {
    if (index === 0) return; // skip header
    const category = row[2]; // Column C
    const question = row[4]; // Column E
    if (category && question) {
      if (!grouped[category]) grouped[category] = [];
      grouped[category].push(question);
    }
  });

  res.json(grouped);
});

// Checkpoints for a specific module and category
app.get("/checkpoints/:module/:category", (req, res) => {
  const { module, category } = req.params;
  const worksheet = workbook.Sheets[module];
  if (!worksheet) return res.status(404).json({ error: "Sheet not found" });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });
  const checkpoints = jsonData
    .filter((row) => row[0] === category)
    .map((row) => row[2])
    .filter(Boolean);

  const uniqueCheckpoints = [...new Set(checkpoints)];
  res.json(uniqueCheckpoints);
});

app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "frontend", "index_Final.html"));
});

// ✅ Save PDF to server
app.post("/save-pdf", (req, res) => {
  const { pdfData } = req.body;
  if (!pdfData) return res.status(400).json({ message: "No PDF data received" });

  const folderPath = "C:/Reports";
  if (!fs.existsSync(folderPath)) fs.mkdirSync(folderPath, { recursive: true });

  const filePath = path.join(folderPath, "QE_Assessment_Report.pdf");
  fs.writeFileSync(filePath, Buffer.from(pdfData, "base64"));

  res.json({ message: `PDF saved at ${filePath}` });
});

app.listen(PORT, () => {
  console.log(`🚀 Server running at: http://localhost:${PORT}`);
});
