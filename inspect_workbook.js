const XLSX = require('xlsx');
const wb = XLSX.readFile('travel_expense.xlsx', {cellDates:true});
console.log('Sheets:', wb.SheetNames.join(' | '));
wb.SheetNames.forEach((name, idx) => {
  const ws = wb.Sheets[name];
  const rows = XLSX.utils.sheet_to_json(ws, {header:1, defval:'', raw:false});
  const preview = rows.slice(0, 15);
  console.log(`\n--- Sheet ${idx+1}: ${name} (rows=${rows.length}) ---`);
  preview.forEach((r,i)=>console.log(String(i+1).padStart(2,'0')+': '+JSON.stringify(r)));
});
