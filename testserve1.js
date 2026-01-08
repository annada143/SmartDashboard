const express = require('express');
const xlsx = require('xlsx');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const app = express();
const PORT = 5000;

app.use(cors());
app.use(express.json());
// Serve static files from "public" directory
app.use(express.static(path.join(__dirname, 'frontend')));

// Load Excel workbook
const workbook = xlsx.readFile('./Quinnox TOPP - IQ scoring V1.xlsx');
const allsheetNames = workbook.SheetNames;
const allowedSheets = ["Technology", "Operating Model","Process","People"];
const sheetNames = allsheetNames.filter(name => allowedSheets.includes(name));

// Get sheet names
app.get('/sheets', (req, res) => {
  res.json(sheetNames);
});

// Get unique values from a specific sheet (assume data is in Column C)
app.get('/sheet/:name', (req, res) => {
  const sheetName = req.params.name;
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) return res.status(404).json({ error: 'Sheet not found' });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });
  
  const colCValues = jsonData.map(row => row[2]).filter(Boolean);
  const uniqueCValues = [...new Set(colCValues.slice(1))]; // skip header

  res.json(uniqueCValues);
});

// Get unique values from a specific sheet (assume data is in Column A)
app.get('/sheet1/:name', (req, res) => {
  const sheetName = req.params.name;
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) return res.status(404).json({ error: 'Sheet not found' });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 }).slice(2);
  
  const colAValues = jsonData.map(row => row[0]).filter(Boolean);
  const uniqueAValues = [...new Set(colAValues.slice(1))]; // skip header

  res.json(uniqueAValues);
});

// Get category → questions mapping for a sheet
app.get('/data/:name', (req, res) => {
  const sheetName = req.params.name;
  const worksheet = workbook.Sheets[sheetName];
  if (!worksheet) return res.status(404).json({ error: 'Sheet not found' });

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

// NEW: Get unique checkpoints for a specific module and category
app.get('/checkpoints/:module/:category', (req, res) => {
  const { module, category } = req.params;
  const worksheet = workbook.Sheets[module];
  if (!worksheet) return res.status(404).json({ error: 'Sheet not found' });

  const jsonData = xlsx.utils.sheet_to_json(worksheet, { header: 1 });

  // Assuming:
  // Column A → Framework Area (your category)
  // Column C → Checkpoint
  const checkpoints = jsonData
    .filter(row => row[0] === category) // match Framework Area
    .map(row => row[2]) // take Checkpoint values
    .filter(Boolean);

  const uniqueCheckpoints = [...new Set(checkpoints)];
  res.json(uniqueCheckpoints);
});

// Save pdf to File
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
  console.log(`Server running on http://localhost:${PORT}`);

});
