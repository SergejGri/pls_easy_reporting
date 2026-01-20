import * as XLSX from "xlsx";

const fileInput = document.getElementById("file") as HTMLInputElement;
const statusFileSize = document.getElementById("fileSize") as HTMLElement;
const statusFileName = document.getElementById("fileName") as HTMLElement;
const statusRows = document.getElementById("rows") as HTMLElement;



function formatFileSize(bytes: number): string {
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  const kb = bytes / 1024;
  if (kb < 1024) {
    return `${kb.toFixed(1)} KB`;
  }
  const mb = kb / 1024;
  return `${mb.toFixed(1)} MB`; 
}


interface importantCols {
  name: string;
  date: Date;
  qty: number;
  serviceOrder: number;
  lineItem: number;
}


function trafoExcelDate(val: any) {
  if (val instanceof Date) {
    return val;
  }
  if (val === "number") {
    const jsTimestamp = (val - 25569) * 86400 * 1000;
    return new Date(Math.round(jsTimestamp));
  }
  if (val === "string") {
    const parsed = new Date(val);
    if (!isNaN(parsed.getTime())) {
      return parsed;
    }
  }

  console.warn("Please check >>Date (Act/Exp)<< column. Undefined date value found:", val);
  return new Date();
}


function CleanData(row: any): importantCols {
  return {
    name: row["Employee/app.name"],
    date: trafoExcelDate(row["Date (Act/Exp)"]),
    qty: row["Cats Qty"] || 0,
    serviceOrder: row["Sales Document"],
    lineItem: row["Item (Contract)"]
  }
}


fileInput.addEventListener("change", async () => {
  const file = fileInput.files?.[0];
  if (!file) return;

  const fileSizeText = formatFileSize(file.size)
  statusFileName.textContent = `Loaded file: ${file.name}`;
  statusFileSize.textContent = `Size: (${fileSizeText})`;

  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: "array" });
  
  const sheetName = wb.SheetNames[0];
  if (!sheetName) return;
  const ws = wb.Sheets[sheetName];
  
  const rawRows = XLSX.utils.sheet_to_json(ws);
  const cleanExcel: importantCols[] = rawRows.map(CleanData)

  statusRows.textContent = `Rows: ${cleanExcel.length}`;
  console.log("Erste bereinigte Zeile:", cleanExcel[0]);
});


