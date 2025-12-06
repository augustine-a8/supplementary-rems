import Excel from "exceljs";
import path from "path";
import fs from "fs";

type Remuneration = Record<
  string,
  { totalRate: number; totalStdCount: number; totalSetting: number }
>;

type SettingRem = Record<string, { tally: number; totalSetting: number }>;

type MarkingRem = Record<string, { tally: number; totalStdCount: number }>;

const totalTally: Remuneration = {};
const settingTotalTally: SettingRem = {};
const markingTotalTally: MarkingRem = {};

const isJunkRow = (row: Excel.Row): boolean => {
  if (!row.values || row.cellCount === 0) return true;
  if (!Array.isArray(row.values)) return false;

  const texts = row.values
    .map((cell: Excel.CellValue) => {
      if (cell === null || cell === undefined) return "";

      if (
        typeof cell === "object" &&
        "richText" in cell &&
        Array.isArray((cell as any).richText)
      ) {
        return (cell as any).richText.map((rt: any) => rt.text || "").join(" ");
      }

      if (typeof cell === "object") {
        return (
          (cell as any).text ??
          (cell as any).result ??
          (cell as any).value ??
          ""
        );
      }

      return String(cell);
    })
    .join(" ")
    .toLowerCase()
    .trim();

  return (
    texts.includes("november") ||
    texts.includes("total") ||
    texts.includes("session") ||
    (texts.includes("pm") && texts.includes("session"))
  );
};

const getWorkSheet = async (filePath: string, sheetName: string) => {
  const wb = new Excel.Workbook();
  await wb.xlsx.readFile(filePath);
  const ws = wb.getWorksheet(sheetName);
  if (!ws) throw new Error(`Sheet "${sheetName}" not found`);
  return ws;
};

const getRemunerations = async (ws: Excel.Worksheet) => {
  const examinerIndex = 3;
  const rateIndex = 5;
  const stdsIndex = 7;
  const settingIndex = 8;

  ws.eachRow({ includeEmpty: false }, (row) => {
    if (isJunkRow(row)) return;

    // Safely extract and parse values
    const examinerCell = row.getCell(examinerIndex);
    const examiner = (examinerCell.text || examinerCell.value)
      ?.toString()
      .trim();
    if (!examiner) return; // Skip if no examiner name

    const rate = Number(row.getCell(rateIndex).value ?? 0);
    const stdCount = Number(row.getCell(stdsIndex).value ?? 0);
    const setting = Number(row.getCell(settingIndex).value ?? 0);

    // Skip invalid numeric rows
    if (isNaN(rate) || isNaN(stdCount) || isNaN(setting)) return;

    // Accumulate totals
    // Ensure the examiner entry exists
    totalTally[examiner] ??= {
      totalRate: 0,
      totalStdCount: 0,
      totalSetting: 0,
    };

    totalTally[examiner].totalSetting += setting;
  });

  // Setting Rems
  ws.eachRow({ includeEmpty: false }, (row) => {
    if (isJunkRow(row)) return;

    // Safely extract and parse values
    const examinerCell = row.getCell(examinerIndex);
    const examiner = (examinerCell.text || examinerCell.value)
      ?.toString()
      .trim();
    if (!examiner) return; // Skip if no examiner name

    const setting = Number(row.getCell(settingIndex).value ?? 0);

    // Skip invalid numeric rows
    if (isNaN(setting)) return;

    // Accumulate totals
    // Ensure the examiner entry exists
    settingTotalTally[examiner] ??= {
      tally: 0,
      totalSetting: 0,
    };

    settingTotalTally[examiner].totalSetting += setting;
    settingTotalTally[examiner].tally += 1;
  });

  // Marking Rems
  ws.eachRow({ includeEmpty: false }, (row) => {
    if (isJunkRow(row)) return;

    // Safely extract and parse values
    const examinerCell = row.getCell(examinerIndex);
    const examiner = (examinerCell.text || examinerCell.value)
      ?.toString()
      .trim();
    if (!examiner) return; // Skip if no examiner name

    const stdCount = Number(row.getCell(stdsIndex).value ?? 0);

    // Skip invalid numeric rows
    if (isNaN(stdCount)) return;

    // Accumulate totals
    // Ensure the examiner entry exists
    markingTotalTally[examiner] ??= {
      tally: 0,
      totalStdCount: 0,
    };

    markingTotalTally[examiner].totalStdCount += stdCount;
    markingTotalTally[examiner].tally += 1;
  });

  // Final result
  //   console.log("Final Remuneration Tally:");
  //   console.table(totalTally);

  // === EXPORT SUMMARY ===
  await writeSummaryToExcel(settingTotalTally, markingTotalTally);
};

const writeSummaryToExcel = async (
  settingTally: SettingRem,
  markingTally: MarkingRem,
  outputPath: string = "./output/Supplementary_Remuneration_Summary.xlsx"
) => {
  const wb = new Excel.Workbook();
  const ws = wb.addWorksheet("Remuneration Summary");

  // Ensure output directory exists
  const dir = path.dirname(outputPath);
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }

  // Header
  ws.addRow([
    "Examiner Name",
    "Setting Sessions",
    "Total Setting Score",
    "Marking Scripts",
    "Total Students Marked",
  ]);

  // Style header
  const headerRow = ws.getRow(1);
  headerRow.font = { bold: true };
  headerRow.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF366092" },
  };
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.alignment = { horizontal: "center", vertical: "middle" };
  });

  // Get all unique examiner names
  const allExaminers = new Set([
    ...Object.keys(settingTally),
    ...Object.keys(markingTally),
  ]);

  // Add data rows
  allExaminers.forEach((name) => {
    const setting = settingTally[name] || { tally: 0, totalSetting: 0 };
    const marking = markingTally[name] || { tally: 0, totalStdCount: 0 };

    ws.addRow([
      name,
      setting.tally,
      setting.totalSetting,
      marking.tally,
      marking.totalStdCount,
    ]);
  });

  // Auto-size columns
  //   ws.columns.forEach((column) => {
  //     column.width = column.header.length < 15 ? 20 : column.header.length + 5;
  //   });

  // Save file
  await wb.xlsx.writeFile(outputPath);
  console.log("Combined remuneration summary saved →", outputPath);
};

// const writeSummaryToExcel = async (
//   settingTally: SettingRem,
//   markingTally: MarkingRem,
//   outputDir: string = "./output"
// ) => {
//   const timestamp = new Date().toISOString().slice(0, 19).replace(/:/g, "-");
//   const settingFile = path.join(
//     outputDir,
//     `Setting_Remuneration_${timestamp}.xlsx`
//   );
//   const markingFile = path.join(
//     outputDir,
//     `Marking_Remuneration_${timestamp}.xlsx`
//   );

//   if (!fs.existsSync(outputDir)) {
//     fs.mkdirSync(outputDir, { recursive: true });
//   }

//   // Setting file
//   const settingWb = new Excel.Workbook();
//   const settingWs = settingWb.addWorksheet("Setting");

//   settingWs.columns = [
//     { header: "Examiner Name", key: "name", width: 35 },
//     { header: "No. of Sessions", key: "tally", width: 18 },
//     { header: "Total Setting Score", key: "totalSetting", width: 22 },
//   ];

//   Object.entries(settingTally).forEach(([name, data]) => {
//     settingWs.addRow({
//       name,
//       tally: data.tally,
//       totalSetting: data.totalSetting,
//     });
//   });

//   await settingWb.xlsx.writeFile(settingFile);

//   // Marking file
//   const markingWb = new Excel.Workbook();
//   const markingWs = markingWb.addWorksheet("Marking");

//   markingWs.columns = [
//     { header: "Examiner Name", key: "name", width: 35 },
//     { header: "No. of Scripts", key: "tally", width: 18 },
//     { header: "Total Students", key: "totalStdCount", width: 18 },
//   ];

//   Object.entries(markingTally).forEach(([name, data]) => {
//     markingWs.addRow({
//       name,
//       tally: data.tally,
//       totalStdCount: data.totalStdCount,
//     });
//   });

//   await markingWb.xlsx.writeFile(markingFile);

//   console.log("Setting file →", settingFile);
//   console.log("Marking file →", markingFile);
// };

// const writeSummaryToExcel = async (
//   totalTally: Remuneration,
//   outputPath: string = "./output/remuneration_summary.xlsx"
// ) => {
//   const workbook = new Excel.Workbook();
//   const worksheet = workbook.addWorksheet("Examiner Summary");

//   // === Styling ===
//   const headerFill = {
//     type: "pattern" as const,
//     pattern: "solid" as const,
//     fgColor: { argb: "FF4472C4" },
//   };

//   const headerFont = { bold: true, color: { argb: "FFFFFFFF" }, size: 12 };

//   // === Define columns ===
//   worksheet.columns = [
//     { header: "Examiner Name", key: "name", width: 30 },
//     { header: "Total Rate", key: "totalRate", width: 15 },
//     { header: "Total Students", key: "totalStdCount", width: 15 },
//     { header: "Total Setting Score", key: "totalSetting", width: 20 },
//     { header: "Grand Total", key: "grandTotal", width: 18 },
//   ];

//   // === Add header style ===
//   worksheet.getRow(1).fill = headerFill;
//   worksheet.getRow(1).font = headerFont;
//   worksheet.getRow(1).alignment = { vertical: "middle", horizontal: "center" };

//   let overallTotal = 0;

//   // === Add data rows ===
//   Object.entries(totalTally).forEach(([name, data]) => {
//     const grandTotal = data.totalRate; // Assuming rate is already the final payable amount
//     overallTotal += grandTotal;

//     worksheet.addRow({
//       name,
//       totalRate: data.totalRate,
//       totalStdCount: data.totalStdCount,
//       totalSetting: data.totalSetting,
//       grandTotal,
//     });
//   });

//   // === Add final total row ===
//   const totalRow = worksheet.addRow({
//     name: "GRAND TOTAL",
//     grandTotal: overallTotal,
//   });
//   totalRow.font = { bold: true, size: 13, color: { argb: "FFED7D31" } };
//   totalRow.fill = {
//     type: "pattern",
//     pattern: "solid",
//     fgColor: { argb: "FFFCE4D6" },
//   };
//   totalRow.getCell("name").alignment = { horizontal: "right" };

//   // === Format number columns ===
//   //   worksheet.columns.forEach((column, i) => {
//   //     if (i > 0) {
//   //       // Apply currency or number format
//   //       column.numFmt = i === 1 || i === 4 ? "₹#,##0;-₹#,##0" : "#,##0";
//   //     }
//   //   });

//   // === Auto-fit and borders (optional polish) ===
//   //   worksheet.eachRow((row, rowNumber) => {
//   //     if (rowNumber === 1) return; // skip header
//   //     row.eachCell((cell) => {
//   //       cell.border = {
//   //         top: { style: "thin" },
//   //         left: { style: "thin" },
//   //         bottom: { style: "thin" },
//   //         right: { style: "thin" },
//   //       };
//   //       cell.alignment = {
//   //         vertical: "middle",
//   //         horizontal: i > 0 ? "right" : "left",
//   //       };
//   //     });
//   //   });

//   // === Create output directory if needed ===
//   const dir = path.dirname(outputPath);
//   if (!fs.existsSync(dir)) {
//     fs.mkdirSync(dir, { recursive: true });
//   }

//   // === Write file ===
//   await workbook.xlsx.writeFile(outputPath);
//   console.log(`Summary exported successfully → ${outputPath}`);
// };

const processRemunerations = async (wb: Excel.Workbook) => {
  const settingSheet = wb.getWorksheet("Setting");
  const markingSheet = wb.getWorksheet("Marking");

  if (!settingSheet) throw new Error('Worksheet "Setting" not found');
  if (!markingSheet) throw new Error('Worksheet "Marking" not found');

  // === Process Setting Sheet ===
  settingSheet.eachRow({ includeEmpty: false }, (row) => {
    if (isJunkRow(row)) return;

    const examinerCell = row.getCell(3);
    const examiner = (examinerCell.text || examinerCell.value)
      ?.toString()
      .trim();
    if (!examiner) return;

    const setting = Number(row.getCell(8).value ?? 0);
    if (isNaN(setting)) return;

    settingTotalTally[examiner] ??= { tally: 0, totalSetting: 0 };
    settingTotalTally[examiner].totalSetting += setting;
    settingTotalTally[examiner].tally += 1;
  });

  // === Process Marking Sheet ===
  markingSheet.eachRow({ includeEmpty: false }, (row) => {
    if (isJunkRow(row)) return;

    const examinerCell = row.getCell(3);
    const examiner = (examinerCell.text || examinerCell.value)
      ?.toString()
      .trim();
    if (!examiner) return;

    const stdCount = Number(row.getCell(7).value ?? 0);
    if (isNaN(stdCount)) return;

    markingTotalTally[examiner] ??= { tally: 0, totalStdCount: 0 };
    markingTotalTally[examiner].totalStdCount += stdCount;
    markingTotalTally[examiner].tally += 1;
  });

  // Export both files
  await writeSummaryToExcel(settingTotalTally, markingTotalTally);
};

const main = async () => {
  const filePath =
    "/home/logos/projects/node/supplementary_rems/input/supplementary_rems.xlsx";

  try {
    const wb = new Excel.Workbook();
    await wb.xlsx.readFile(filePath);

    await processRemunerations(wb);
  } catch (err) {
    console.error("Application Error\n", err);
  }
};

main();
// const main = async () => {
//   const filePath =
//     "/home/logos/projects/node/supplementary_rems/input/supplementary_rems.xlsx";
//   const sheetName = "Sheet1";

//   try {
//     const ws = await getWorkSheet(filePath, sheetName);
//     await getRemunerations(ws);
//   } catch (err) {
//     console.error("Application Error\n", err);
//   }
// };

// main();
