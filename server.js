const express = require("express");
const bodyParser = require("body-parser");
const cors = require("cors");
const ExcelJS = require("exceljs");
const fs = require("fs");
const path = require("path");

const app = express();
const PORT = process.env.PORT || 3000;
// إذا لديك قرص دائم على Render ضع mount path هنا
const FILE_PATH = path.join(process.env.DATA_DIR || __dirname, "data.xlsx");

app.use(cors());
app.use(bodyParser.json());
app.use(express.static("public"));

app.post("/save", async (req, res) => {
  try {
    const { type, name, amount } = req.body;

    const workbook = new ExcelJS.Workbook();
    if (fs.existsSync(FILE_PATH)) {
      await workbook.xlsx.readFile(FILE_PATH);
    }

    let sheet = workbook.getWorksheet(type);
    if (!sheet) {
      sheet = workbook.addWorksheet(type);
      sheet.addRow(["الاسم", "المبلغ", "التاريخ"]);
    }

    sheet.addRow([name, amount, new Date().toLocaleString()]);
    await workbook.xlsx.writeFile(FILE_PATH);

    res.json({ message: "✅ تم حفظ البيانات" });
  } catch (err) {
    console.error(err);
    res.status(500).json({ message: "حدث خطأ أثناء الحفظ" });
  }
});

app.get("/download", (req, res) => {
  if (fs.existsSync(FILE_PATH)) {
    res.download(FILE_PATH);
  } else {
    res.status(404).send("لا يوجد ملف بعد");
  }
});

app.listen(PORT, () => console.log(`Server running on http://localhost:${PORT}`));
