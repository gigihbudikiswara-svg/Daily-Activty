
const express = require("express");
const cors = require("cors");
const ExcelJS = require("exceljs");

const app = express();
const PORT = process.env.PORT || 3000;

const allowedOrigins = (process.env.FRONTEND_ORIGIN || "")
  .split(",")
  .filter(Boolean);

app.use(cors({
  origin(origin, callback) {
    if (!origin || allowedOrigins.length === 0 ||
        allowedOrigins.includes(origin)) {
      return callback(null, true);
    }
    callback(new Error("Origin tidak diizinkan"));
  }
}));

app.use(express.json({ limit: "50mb" }));

app.get("/", (req, res) => {
  res.json({
    app: "Daily Activity API",
    status: "running"
  });
});

app.post("/api/export", async (req, res) => {
  try {
    const { activities } = req.body;

    if (!Array.isArray(activities) || activities.length === 0) {
      return res.status(400).json({
        error: "Belum ada aktivitas untuk diekspor."
      });
    }

    if (activities.length > 100) {
      return res.status(400).json({
        error: "Maksimal 100 foto per laporan."
      });
    }

    const workbook = new ExcelJS.Workbook();
    workbook.creator = "Daily Activity";
    workbook.created = new Date();

    const sheet = workbook.addWorksheet("Daily Activity");

    sheet.columns = [
      { header: "No", key: "no", width: 8 },
      { header: "Tanggal", key: "date", width: 16 },
      { header: "Judul Aktivitas", key: "title", width: 28 },
      { header: "Foto", key: "photo", width: 27 },
      { header: "Deskripsi", key: "description", width: 50 }
    ];

    sheet.mergeCells("A1:E1");
    sheet.getCell("A1").value = "DAILY ACTIVITY REPORT";
    sheet.getCell("A1").font = {
      bold: true,
      size: 16,
      color: { argb: "FFFFFFFF" }
    };
    sheet.getCell("A1").fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF243B53" }
    };
    sheet.getRow(1).height = 32;

    sheet.getRow(2).values = [
      "No",
      "Tanggal",
      "Judul Aktivitas",
      "Foto",
      "Deskripsi"
    ];

    sheet.getRow(2).height = 25;
    sheet.getRow(2).font = { bold: true, color: { argb: "FFFFFFFF" } };
    sheet.getRow(2).eachCell(cell => {
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF2864DC" }
      };
      cell.alignment = {
        vertical: "middle",
        horizontal: "center"
      };
    });

    for (let i = 0; i < activities.length; i++) {
      const item = activities[i];

      if (!item.title || !item.date || !item.description) {
        return res.status(400).json({
          error: `Data aktivitas nomor ${i + 1} belum lengkap.`
        });
      }

      const match = /^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+/=]+)$/.exec(
        item.photo || ""
      );

      if (!match) {
        return res.status(400).json({
          error: `Foto aktivitas nomor ${i + 1} tidak valid.`
        });
      }

      const extension = match[1] === "jpeg" ? "jpeg" : match[1];
      const imageBuffer = Buffer.from(match[2], "base64");

      const rowNumber = i + 3;

      sheet.getRow(rowNumber).values = [
        i + 1,
        item.date,
        item.title,
        "",
        item.description
      ];

      sheet.getRow(rowNumber).height = 100;
      sheet.getRow(rowNumber).alignment = {
        vertical: "middle",
        wrapText: true
      };

      sheet.getRow(rowNumber).eachCell(cell => {
        cell.border = {
          bottom: {
            style: "thin",
            color: { argb: "FFE0E6ED" }
          }
        };
      });

      const imageId = workbook.addImage({
        buffer: imageBuffer,
        extension
      });

      sheet.addImage(imageId, {
        tl: { col: 3.1, row: rowNumber - 1 + 0.05 },
        ext: { width: 135, height: 90 }
      });
    }

    sheet.views = [{ state: "frozen", ySplit: 2 }];
    sheet.autoFilter = {
      from: "A2",
      to: `E${activities.length + 2}`
    };

    const buffer = await workbook.xlsx.writeBuffer();

    const filename =
      "Daily-Activity-" +
      new Date().toISOString().slice(0, 10) +
      ".xlsx";

    res.setHeader(
      "Content-Type",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
    res.setHeader(
      "Content-Disposition",
      `attachment; filename="${filename}"`
    );
    res.setHeader("Content-Length", buffer.length);

    res.send(Buffer.from(buffer));

  } catch (error) {
    console.error("Export error:", error);
    res.status(500).json({
      error: "Gagal membuat Excel. Silakan coba kembali."
    });
  }
});

app.listen(PORT, () => {
  console.log(`Daily Activity API berjalan di port ${PORT}`);
});
