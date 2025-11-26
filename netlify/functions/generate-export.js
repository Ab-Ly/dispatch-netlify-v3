const ExcelJS = require('exceljs');

function inRange(dStr, from, to){
  if(!dStr) return false;
  const d = new Date(dStr + 'T00:00:00');
  if(from && new Date(from + 'T00:00:00') > d) return false;
  if(to && new Date(to + 'T23:59:59') < d) return false;
  return true;
}

exports.handler = async function(event, context){
  try{
    const body = event.body ? JSON.parse(event.body) : {};
    const entries = Array.isArray(body.entries) ? body.entries : [];
    const filters = body.filters || {};
    const from = filters.from || null;
    const to = filters.to || null;

    const wb = new ExcelJS.Workbook();

    // History sheet
    const wsHist = wb.addWorksheet('History');
    wsHist.columns = [
      { header: 'ID', key: 'id', width: 10 },
      { header: 'DATE', key: 'date', width: 12 },
      { header: 'DESIGNATION', key: 'name', width: 40 },
      { header: 'PU', key: 'pu', width: 10 },
      { header: 'LOCATION', key: 'location', width: 18 },
      { header: 'QTE', key: 'qte', width: 10 },
      { header: 'MONTANT', key: 'montant', width: 14 },
      { header: 'NOTE', key: 'note', width: 30 }
    ];
    wsHist.getRow(1).font = { bold: true };

    // DailyDetails
    const wsDay = wb.addWorksheet('DailyDetails');
    wsDay.columns = wsHist.columns;
    wsDay.getRow(1).font = { bold: true };

    // Recap
    const wsRec = wb.addWorksheet('Recap');
    wsRec.columns = [
      { header: 'Emplacement', key:'location', width:20 },
      { header: 'Qte Totale', key:'qte', width:12 },
      { header: 'Montant Total', key:'montant', width:16 }
    ];
    wsRec.getRow(1).font = { bold: true };

    // CA per emplacement
    const wsCA = wb.addWorksheet('CA_Par_Emplacement');
    wsCA.columns = [
      { header:'Emplacement', key:'loc', width:20 },
      { header:'Montant', key:'mont', width:18 }
    ];
    wsCA.getRow(1).font = { bold:true };

    // filter entries
    const filtered = entries.filter(e => {
      if(!e || !e.date) return false;
      return inRange(e.date, from, to);
    });

    // populate history & daily map & recap
    const dailyMap = {};
    const recapMap = {};
    filtered.forEach(e => {
      const montant = (Number(e.pu)||0) * (Number(e.qte)||0);
      wsHist.addRow({ id: e.id||'', date: e.date||'', name: e.name||'', pu: e.pu||0, location: e.location||'', qte: e.qte||0, montant: montant, note: e.note||'' });
      if(!dailyMap[e.date]) dailyMap[e.date]=[];
      dailyMap[e.date].push({ id:e.id, name:e.name, pu:e.pu, qte:e.qte, montant:montant, location:e.location });
      const loc = (e.location||'UNKNOWN').toString().toUpperCase();
      if(!recapMap[loc]) recapMap[loc] = { qte:0, montant:0 };
      recapMap[loc].qte += Number(e.qte)||0;
      recapMap[loc].montant += montant;
    });

    // write daily details grouped by date
    Object.keys(dailyMap).sort().forEach(date => {
      wsDay.addRow({ id:'', date: date, name: `--- ${date} ---`, pu:'', location:'', qte:'', montant:'' });
      dailyMap[date].forEach(r => {
        wsDay.addRow({ id: r.id||'', date: date, name: r.name||'', pu: r.pu||0, location: r.location||'', qte: r.qte||0, montant: r.montant||0 });
      });
    });

    // write recap
    Object.keys(recapMap).forEach(loc => {
      wsRec.addRow({ location: loc, qte: recapMap[loc].qte, montant: recapMap[loc].montant });
    });

    // write CA per emplacement (PISTE & CENTRE BOSCH focus)
    const keys = Object.keys(recapMap);
    const pisteKey = keys.find(k => k.includes('PISTE')) || 'PISTE';
    const centreKey = keys.find(k => k.includes('CENTRE') || k.includes('BOSCH')) || 'CENTRE BOSCH';
    wsCA.addRow({ loc: pisteKey, mont: recapMap[pisteKey] ? recapMap[pisteKey].montant : 0 });
    wsCA.addRow({ loc: centreKey, mont: recapMap[centreKey] ? recapMap[centreKey].montant : 0 });
    wsCA.addRow({ loc: 'TOTAL', mont: ( (recapMap[pisteKey]?recapMap[pisteKey].montant:0) + (recapMap[centreKey]?recapMap[centreKey].montant:0) ) });

    const buf = await wb.xlsx.writeBuffer();
    return {
      statusCode: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="dispatch_export_with_daily_and_recap.xlsx"',
        'Access-Control-Allow-Origin': '*'
      },
      isBase64Encoded: true,
      body: Buffer.from(buf).toString('base64')
    };
  }catch(err){
    console.error('Function error', err);
    return { statusCode:500, headers:{'Access-Control-Allow-Origin':'*'}, body: JSON.stringify({ error: err.message || String(err) }) };
  }
};
