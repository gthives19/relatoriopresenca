const XLSX = require('xlsx');
const path = require('path');
try {
  const wb = XLSX.readFile(path.join(__dirname, 'Banco_De_Dados_Dash.xlsx'));
  const ws = wb.Sheets['Meta_Semanal'];
  if (ws) {
    const data = XLSX.utils.sheet_to_json(ws);
    console.log("Meta_Semanal data:", JSON.stringify(data, null, 2));
  } else {
    console.log("Sheet Meta_Semanal not found. Sheets:", wb.SheetNames);
  }
} catch(e) {
  console.error("Error:", e);
}
