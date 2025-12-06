import Excel from "exceljs";
const getWorkSheet = async (filePath, sheetName) => {
    try {
        const wb = new Excel.Workbook();
        await wb.xlsx.readFile(filePath);
        return wb.getWorksheet(sheetName);
    }
    catch (err) {
        console.error("Error Getting WorkSheet\n", err);
    }
};
const main = () => {
    const filePath = "/home/logos/projects/node/supplementary_rems/input/supplementary_rems.xlsx";
    const sheetName = "Sheet1";
    try {
        const ws = getWorkSheet(filePath, sheetName);
    }
    catch (err) {
        console.error("Application Error\n", err);
    }
};
main();
//# sourceMappingURL=index.js.map