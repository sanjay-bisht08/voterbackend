const express = require("express");
const cors = require("cors");
const axios = require("axios");
const ExcelJS = require("exceljs");
const multer = require("multer");

const app = express();
app.use(cors());
app.use(express.json());

// MULTER STORAGE SETUP
const storage = multer.diskStorage({
  destination: function (req, file, cb) {
    cb(null, "./data");
  },
  filename: function (req, file, cb) {
    cb(null, "voterlist.xlsx");
  }
});
const upload = multer({ storage });

// UPLOAD ROUTE
app.post("/upload-excel", upload.single("excel"), (req, res) => {
  res.json({ success: true, message: "Excel uploaded successfully!" });
});

// READ EXCEL ROUTE
app.get("/excel", async (req, res) => {
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile("./data/voterlist.xlsx");

    const sheet = workbook.getWorksheet(1);
    let rows = [];

    sheet.eachRow((row) => {
      rows.push(row.values);
    });

    res.json({ data: rows });
  } catch (err) {
    res.status(500).json({ error: "Excel read error" });
  }
});

// SERVER LISTEN
app.listen(5000, () => console.log("Server running on port 5000"));