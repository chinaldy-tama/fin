import { NextResponse } from "next/server";
import ExcelJS from "exceljs";

export async function POST(req) {
  try {
    const formData = await req.formData();
    const file = formData.get("file");

    if (!file) {
      return NextResponse.json({ error: "No file uploaded" }, { status: 400 });
    }

    const text = await file.text();
    const rows = text.split("\n").map((r) => r.split(","));

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("GPIUTANG");

    const borderAll = {
      top: { style: "medium" },
      left: { style: "medium" },
      bottom: { style: "medium" },
      right: { style: "medium" },
    };

    const borderVertical = {
      left: { style: "medium" },
      right: { style: "medium" },
    };

    const borderVerticalBottom = {
      left: { style: "medium" },
      right: { style: "medium" },
      bottom: { style: "medium" },
    };

    // ==== HEADER ====
    const header = rows[0];
    const headerRow = ws.addRow(header);
    headerRow.eachCell((cell) => {
      cell.border = borderAll;
      cell.font = { bold: true };
      cell.alignment = { vertical: "middle", horizontal: "center" };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFF00" }, // kuning
      };
    });

    // ==== DATA ====
    rows.slice(1).forEach((cols) => {
      const row = ws.addRow(cols);
      const isEmptyRow = cols.every((c) => !c || c.trim() === "");

      // === SHIPPER row ===
      if (cols[0] && cols[0].trim().startsWith("SHIPPER")) {
        row.font = { bold: true };
        row.alignment = { vertical: "middle", horizontal: "center" };
        row.eachCell((cell) => {
          cell.border = borderAll;
        });
        return;
      }

      // === EMPTY row ===
      if (isEmptyRow) {
        row.eachCell((cell) => {
          cell.border = borderVerticalBottom;
          cell.alignment = { vertical: "middle", horizontal: "center" };
        });
        return;
      }

      // === DATA row ===
      row.eachCell((cell, colNumber) => {
        cell.border = borderVertical;
        cell.alignment = { vertical: "middle", horizontal: "center" };

        // format angka di kolom 5–8 (US$, KURS, RP, TOTAL)
        if ([5, 6, 7, 8].includes(colNumber)) {
          if (cell.value && typeof cell.value === "string") {
            // hapus spasi / koma / simbol non angka
            const cleaned = cell.value.replace(/[^\d.-]/g, "");
            const num = parseFloat(cleaned);
            if (!isNaN(num)) {
              cell.value = num; // simpan sebagai number
              cell.numFmt = "#,##0.00"; // format ribuan
              cell.alignment = { vertical: "middle", horizontal: "right" };
            }
          }
        }
      });
    });

    // =============================
    // ==== GRAND TOTAL SECTION ====
    // =============================

    // Cari last row yang benar-benar ada data
    let lastDataRowNumber = ws.lastRow.number;
    while (
      lastDataRowNumber > 1 &&
      ws.getRow(lastDataRowNumber).values.every((v) => v === null || v === "")
    ) {
      lastDataRowNumber--;
    }

    // Ambil nilai angka dari cell
    function getNumericValue(cell) {
      if (!cell || cell.value == null) return 0;
      if (typeof cell.value === "object" && cell.value.result != null) {
        return parseFloat(cell.value.result) || 0;
      }
      if (typeof cell.value === "number") return cell.value;
      if (typeof cell.value === "string") {
        const cleaned = cell.value.replace(/[^\d.-]/g, "");
        return parseFloat(cleaned) || 0;
      }
      return 0;
    }

    const valG = getNumericValue(ws.getCell(`G${lastDataRowNumber}`));
    const valH = getNumericValue(ws.getCell(`H${lastDataRowNumber}`));

    // Kolom I → teks GRAND TOTAL
    const cellI = ws.getCell(`I${lastDataRowNumber}`);
    cellI.value = "GRAND TOTAL";
    cellI.font = { bold: true };
    cellI.alignment = { vertical: "middle", horizontal: "center" };

    // Kolom J → hasil valG + valH
    const cellJ = ws.getCell(`J${lastDataRowNumber}`);
    cellJ.value = valG + valH;
    cellJ.numFmt = "#,##0.00";
    cellJ.font = { bold: true };
    cellJ.alignment = { vertical: "middle", horizontal: "right" };

    // Border tebal untuk baris Grand Total
    ws.getRow(lastDataRowNumber).eachCell((cell) => {
      cell.border = {
        top: { style: "thick" },
        left: { style: "thick" },
        bottom: { style: "thick" },
        right: { style: "thick" },
      };
    });

    // Auto width
    ws.columns.forEach((col) => {
      let maxLength = 10;
      col.eachCell({ includeEmpty: true }, (cell) => {
        const len = cell.value ? cell.value.toString().length : 0;
        if (len > maxLength) maxLength = len;
      });
      col.width = maxLength + 2;
    });

    const buffer = await wb.xlsx.writeBuffer();

    return new Response(buffer, {
      status: 200,
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": 'attachment; filename="hasil.xlsx"',
      },
    });
  } catch (err) {
    console.error(err);
    return NextResponse.json({ error: "Gagal convert file" }, { status: 500 });
  }
}
