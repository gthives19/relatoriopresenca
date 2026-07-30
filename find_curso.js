const xlsx = require('xlsx');

const workbook = xlsx.readFile('Banco_De_Dados_Dash.xlsx');
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const data = xlsx.utils.sheet_to_json(sheet, { defval: "" });

if (data.length > 0) {
    const keys = Object.keys(data[0]);
    
    const results = data.filter(row => {
        return Object.values(row).some(val => 
            typeof val === 'string' && val.toUpperCase().includes('CURSO')
        );
    });
    
    console.log(`Encontrados ${results.length} registros com 'CURSO':`);
    results.forEach(r => {
        const mat = r['Matrícula'] || r['Matricula'] || r['Mat'] || r['mat'] || r[keys[1]] || '';
        const nome = r['Nome'] || r['Colaborador'] || r['Nome do Colaborador'] || r[keys[2]] || '';
        const dataStr = r['Data'] || r['Data '] || r[keys[0]] || '';
        const obs = JSON.stringify(r);
        console.log(`Data: ${dataStr} | Mat: ${mat} | Nome: ${nome} | Details: ${obs.substring(0, 100)}...`);
    });
}
