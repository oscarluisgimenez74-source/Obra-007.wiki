
<!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>007 OSCAR V10 FIX PISO R10</title><script src="https://cdn.jsdelivr.net/npm/exceljs@4.3.0/dist/exceljs.min.js"></script><style>*{box-sizing:border-box;font-family:system-ui}body{margin:0;background:#0f172a;color:#fff;padding:12px}.card{background:#1e293b;border-radius:16px;padding:12px;margin-bottom:10px;border:1px solid #334155}label{font-size:11px;color:#94a3b8;font-weight:700;text-transform:uppercase;display:block;margin:8px 0 3px}.row{display:flex;gap:6px}input,textarea{flex:1;background:#0f172a;border:1px solid #475569;color:#fff;border-radius:10px;padding:12px;width:100%}.mic{width:48px;min-width:48px;height:48px;border-radius:50%;border:1px solid #f97316;background:#1e293b;color:#f97316;font-size:18px}.[mic.activo](http://mic.activo/){background:#f97316;color:#fff}.btn{width:100%;padding:14px;border-radius:12px;border:none;font-weight:900;margin-top:8px}.btn-save{background:#f97316;color:#fff}.btn-excel{background:#16a34a;color:#fff}</style></head><body>
<h2>🛡️ 007 ÓSCAR V10 FIX</h2>
<div id="fechaTop" style="text-align:center;color:#fbbf24;font-size:13px;margin-bottom:8px;font-weight:900;background:#1e293b;padding:8px;border-radius:8px"></div>
<div class="card">
<input type="date" id="fecha">
<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px">
<div><label>CONSTRUCTORA</label><div class="row"><input id="constructora" value="Alza"><button class="mic" id="m-constructora" onclick="voz('constructora','texto')">🎤</button></div></div>
<div><label>OBRA</label><div class="row"><input id="obra"><button class="mic" id="m-obra" onclick="voz('obra','texto')">🎤</button></div></div>
</div>
<label>COMPAÑERO</label><div class="row"><input id="companero" value="Juan"><button class="mic" id="m-companero" onclick="voz('companero','texto')">🎤</button></div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px">
<div><label>Portal</label><div class="row"><input id="portal"><button class="mic" id="m-portal" onclick="voz('portal','numero')">🎤</button></div></div>
<div><label>Planta</label><div class="row"><input id="planta"><button class="mic" id="m-planta" onclick="voz('planta','numero')">🎤</button></div></div>
<div><label>PISO A-Z + Ñ</label><div class="row"><input id="piso" maxlength="1" placeholder="A" style="text-transform:uppercase;text-align:center;font-weight:900;font-size:18px"><button class="mic" id="m-piso" onclick="voz('piso','piso')">🎤</button></div></div>
</div>
<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px">
<div><label>Tarima m2</label><div class="row"><input id="tarima"><button class="mic" id="m-tarima" onclick="voz('tarima','numero')">🎤</button></div></div>
<div><label>Rodapié ml</label><div class="row"><input id="rodapie"><button class="mic" id="m-rodapie" onclick="voz('rodapie','numero')">🎤</button></div></div>
</div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px">
<div><label>Rod 7cm</label><div class="row"><input id="r7"><button class="mic" id="m-r7" onclick="voz('r7','numero')">🎤</button></div></div>``
<div><label>Rod 9cm</label><div class="row"><input id="r9"><button class="mic" id="m-r9" onclick="voz('r9','numero')">🎤</button></div></div>
<div><label>Rod 10cm</label><div class="row"><input id="r10"><button class="mic" id="m-r10" onclick="voz('r10','numero')">🎤</button></div></div>
</div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px">
<div><label>Una goma</label><div class="row"><input id="g1"><button class="mic" id="m-g1" onclick="voz('g1','numero')">🎤</button></div></div>
<div><label>Doble goma</label><div class="row"><input id="g2"><button class="mic" id="m-g2" onclick="voz('g2','numero')">🎤</button></div></div>
<div><label>Chapa</label><div class="row"><input id="chapa"><button class="mic" id="m-chapa" onclick="voz('chapa','numero')">🎤</button></div></div>
</div>
<label>OBSERVACIÓN</label><div class="row"><textarea id="obs" rows="2"></textarea><button class="mic" id="m-obs" onclick="voz('obs','texto')">🎤</button></div>
<button class="btn btn-save" onclick="guardar()">💾 Guardar Parte 007</button>
</div>
<div class="card"><div id="tabla"></div><button class="btn btn-excel" onclick="excelConLogo()">📥 EXCEL A COLORES</button></div>
<script>
let ahora=new Date(); [fecha.valueAsDate](http://fecha.valueasdate/)=ahora;
[document.getElementById](http://document.getelementbyid/)('fechaTop').innerText=[ahora.toLocaleDateString](http://ahora.tolocaledatestring/)('es-ES',{weekday:'long',day:'2-digit',month:'long',year:'numeric'}).toUpperCase();

function textoANumero(t){
 if(!t) return '';
 t=[t.toLowerCase](http://t.tolowercase/)().replace('coma','.').trim();
 let m=[t.match](http://t.match/)(/(\d+([.,]\d+)?)/); if(m) return m[0].replace(',','.');
 const map={cero:0,uno:1,una:1,dos:2,tres:3,cuatro:4,cinco:5,seis:6,siete:7,ocho:8,nueve:9,diez:10,once:11,doce:12,trece:13,catorce:14,quince:15,dieciseis:16,veinte:20,treinta:30,cuarenta:40,cincuenta:50,sesenta:60,setenta:70,ochenta:80,noventa:90,cien:100};
 let tot=0; [t.split](http://t.split/)(/[\s-]+/).forEach(p=>{if(map[p]!==undefined) tot+=map[p];});
 return tot>0?String(tot):'';
}
// FIX PISO - NO SE CONFUNDE
function letraPiso(v){
 if(!v) return '';
 v=[v.toLowerCase](http://v.tolowercase/)().trim().replace(/piso|letra/g,'').trim();
 const mapa={'a':'A','ha':'A','ah':'A','be':'B','b':'B','ce':'C','c':'C','se':'C','de':'D','d':'D','e':'E','efe':'F','f':'F','ge':'G','g':'G','hache':'H','ache':'H','h':'H','i':'I','jota':'J','j':'J','ka':'K','k':'K','ele':'L','l':'L','eme':'M','m':'M','ene':'N','n':'N','eñe':'Ñ','enye':'Ñ','ñ':'Ñ','o':'O','pe':'P','p':'P','cu':'Q','q':'Q','ere':'R','erre':'R','r':'R','ese':'S','s':'S','te':'T','t':'T','u':'U','uve':'V','ve':'V','v':'V','doble ve':'W','doble uve':'W','uve doble':'W','w':'W','equis':'X','x':'X','ye':'Y','i griega':'Y','y':'Y','zeta':'Z','z':'Z','seta':'Z'};
 let keys=[Object.keys](http://object.keys/)(mapa).sort((a,b)=>[b.length-a.length](http://b.length-a.length/));
 for(let k of keys){ if(v===k || [v.endsWith](http://v.endswith/)(' '+k) || [v.startsWith](http://v.startswith/)(k+' ')) return mapa[k]; }
 let m=[v.toUpperCase](http://v.touppercase/)().match(/[A-ZÑ]/); return m?m[0].slice(-1):'';
}
function cap(s){if(!s)return'';return [s.split](http://s.split/)(' ').map(w=>[w.charAt](http://w.charat/)(0).toUpperCase()+[w.slice](http://w.slice/)(1).toLowerCase()).join(' ')}
let datos=[JSON.parse](http://json.parse/)([localStorage.getItem](http://localstorage.getitem/)('oscar007final')||'[]');
function voz(id,tipo){
 const SR=[window.SpeechRecognition](http://window.speechrecognition/)||[window.webkitSpeechRecognition](http://window.webkitspeechrecognition/);
 if(!SR){alert('Usa Chrome');return}
 const r=new SR(); [r.lang](http://r.lang/)='es-ES';
 const btn=[document.getElementById](http://document.getelementbyid/)('m-'+id); const inp=[document.getElementById](http://document.getelementbyid/)(id);
 if(btn)[btn.classList.add](http://btn.classlist.add/)('activo'); [inp.placeholder](http://inp.placeholder/)='🎧...';
 [r.start](http://r.start/)();
 [r.onresult](http://r.onresult/)=e=>{
  let v=[e.results](http://e.results/)[0][0].transcript;
  if(tipo=='numero') v=textoANumero(v);
  if(tipo=='piso') v=letraPiso(v);
  if(tipo=='texto') v=cap(v);
  [inp.value](http://inp.value/)=v;
  if(btn)[btn.classList.remove](http://btn.classlist.remove/)('activo'); [inp.placeholder](http://inp.placeholder/)='';
 };
 [r.onend](http://r.onend/)=()=>{if(btn)[btn.classList.remove](http://btn.classlist.remove/)('activo');};
}
[document.getElementById](http://document.getelementbyid/)('piso').addEventListener('input',e=>{
 let v=[e.target.value.toUpperCase](http://e.target.value.touppercase/)().replace(/[^A-ZÑ]/g,'').slice(0,1);
 [e.target.value](http://e.target.value/)=v;
});
function guardar(){
 if(![obra.value](http://obra.value/)||![tarima.value](http://tarima.value/)){alert('Falta obra y tarima');return}
 let d={
  fecha:[fecha.value](http://fecha.value/), constructora:cap([constructora.value](http://constructora.value/)), obra:cap([obra.value](http://obra.value/)), companero:cap([companero.value](http://companero.value/)),
  portal:textoANumero([portal.value](http://portal.value/))||[portal.value](http://portal.value/), planta:textoANumero([planta.value](http://planta.value/))||[planta.value](http://planta.value/), piso:letraPiso([piso.value](http://piso.value/)),
  tarima:textoANumero([tarima.value](http://tarima.value/))||[tarima.value](http://tarima.value/), rodapie:textoANumero([rodapie.value](http://rodapie.value/))||[rodapie.value](http://rodapie.value/),
  r7:textoANumero([document.getElementById](http://document.getelementbyid/)('r7').value)||0,
  r9:textoANumero([document.getElementById](http://document.getelementbyid/)('r9').value)||0,
  r10:textoANumero([document.getElementById](http://document.getelementbyid/)('r10').value)||0,
  g1:textoANumero([document.getElementById](http://document.getelementbyid/)('g1').value)||0,
  g2:textoANumero([document.getElementById](http://document.getelementbyid/)('g2').value)||0,
  chapa:textoANumero([document.getElementById](http://document.getelementbyid/)('chapa').value)||0,
  obs:[obs.value](http://obs.value/)
 };
 [datos.push](http://datos.push/)(d); [localStorage.setItem](http://localstorage.setitem/)('oscar007final',[JSON.stringify](http://json.stringify/)(datos)); render();
}
function render(){[tabla.innerHTML](http://tabla.innerhtml/)=[datos.map](http://datos.map/)((x,i)=>`<div style="font-size:11px;border-bottom:1px solid #334155;padding:4px 0">${[x.fecha](http://x.fecha/)} ${[x.obra](http://x.obra/)} P${[x.portal](http://x.portal/)}${[x.piso](http://x.piso/)} - ${[x.tarima](http://x.tarima/)}m² R10:${x.r10} - ${[x.obs](http://x.obs/)} <b style="color:red;cursor:pointer" onclick="[datos.splice](http://datos.splice/)(${i},1);[localStorage.setItem](http://localstorage.setitem/)('oscar007final',[JSON.stringify](http://json.stringify/)(datos));render()"> ✕</b></div>`).join('');}
async function excelConLogo(){
 if(![datos.length](http://datos.length/)){alert('Sin datos');return}
 const wb=new [ExcelJS.Workbook](http://exceljs.workbook/)(); const ws=[wb.addWorksheet](http://wb.addworksheet/)('007 OSCAR');
 [ws.getCell](http://ws.getcell/)('A1').value='🛡️ 007 OSCAR - '+[document.getElementById](http://document.getelementbyid/)('fechaTop').innerText;
 const headers=["Fecha","Constructora","Obra","Compañero","Portal","Planta","Piso","Tarima m2","Rodapie ml","Rod 7cm","Rod 9cm","Rod 10cm","Una goma","Doble goma","Chapa","Observación"];
 const colores=["FF1E3A8A","FF15803D","FFEA580C","FF7C3AED","FFDB2777","FF0E7490","FFDC2626","FFF97316","FF16A34A","FF2563EB","FF9333EA","FFEA580C","FF059669","FF0891B2","FF4F46E5","FF1F2937"];
 const row=[ws.getRow](http://ws.getrow/)(3); [row.values](http://row.values/)=headers;
 [row.eachCell](http://row.eachcell/)((c,i)=>{[c.fill](http://c.fill/)={type:'pattern',pattern:'solid',fgColor:{argb:colores[i-1]}};[c.font](http://c.font/)={bold:true,color:{argb:'FFFFFFFF'}};[c.alignment](http://c.alignment/)={horizontal:'center',vertical:'middle',wrapText:true};});
 [ws.columns](http://ws.columns/)=[{width:12},{width:14},{width:20},{width:14},{width:8},{width:10},{width:8},{width:12},{width:12},{width:10},{width:10},{width:10},{width:12},{width:12},{width:10},{width:50}];
 [datos.forEach](http://datos.foreach/)(d=>{
  const r=[ws.addRow](http://ws.addrow/)([[d.fecha](http://d.fecha/),[d.constructora](http://d.constructora/),[d.obra](http://d.obra/),[d.companero](http://d.companero/),[d.portal](http://d.portal/),[d.planta](http://d.planta/),[d.piso](http://d.piso/),[d.tarima](http://d.tarima/),[d.rodapie](http://d.rodapie/),d.r7,d.r9,d.r10,d.g1,d.g2,[d.chapa](http://d.chapa/),[d.obs](http://d.obs/)]);
  [r.eachCell](http://r.eachcell/)((c,j)=>{
   [c.alignment](http://c.alignment/)={wrapText:true, vertical:'middle', horizontal:j===16?'left':'center'};
   [c.border](http://c.border/)={top:{style:'thin',color:{argb:'FF334155'}},left:{style:'thin',color:{argb:'FF334155'}},bottom:{style:'thin',color:{argb:'FF334155'}},right:{style:'thin',color:{argb:'FF334155'}}};
   if(j===16){
    [c.fill](http://c.fill/)={type:'pattern',pattern:'solid',fgColor:{argb:'FFE5E7EB'}};
    [c.font](http://c.font/)={color:{argb:'FF111827'}, size:11};
   }
  });
 });
 const b=await [wb.xlsx.writeBuffer](http://wb.xlsx.writebuffer/)();
 const a=[document.createElement](http://document.createelement/)('a'); [a.href](http://a.href/)=[URL.createObjectURL](http://url.createobjecturl/)(new Blob([b],{type:'application/[vnd.openxmlformats-officedocument.spreadsheetml.sheet](http://vnd.openxmlformats-officedocument.spreadsheetml.sheet/)'})); [a.download](http://a.download/)='[007_OSCAR.xlsx](http://007_oscar.xlsx/)'; [a.click](http://a.click/)();
}
render();
</script></body></html><!DOCTYPE html><html><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>007 OSCAR V10 FIX PISO R10</title><script src="https://cdn.jsdelivr.net/npm/exceljs@4.3.0/dist/exceljs.min.js"></script><style>*{box-sizing:border-box;font-family:system-ui}body{margin:0;background:#0f172a;color:#fff;padding:12px}.card{background:#1e293b;border-radius:16px;padding:12px;margin-bottom:10px;border:1px solid #334155}label{font-size:11px;color:#94a3b8;font-weight:700;text-transform:uppercase;display:block;margin:8px 0 3px}.row{display:flex;gap:6px}input,textarea{flex:1;background:#0f172a;border:1px solid #475569;color:#fff;border-radius:10px;padding:12px;width:100%}.mic{width:48px;min-width:48px;height:48px;border-radius:50%;border:1px solid #f97316;background:#1e293b;color:#f97316;font-size:18px}.[mic.activo](http://mic.activo/){background:#f97316;color:#fff}.btn{width:100%;padding:14px;border-radius:12px;border:none;font-weight:900;margin-top:8px}.btn-save{background:#f97316;color:#fff}.btn-excel{background:#16a34a;color:#fff}</style></head><body>
<h2>🛡️ 007 ÓSCAR V10 FIX</h2>
<div id="fechaTop" style="text-align:center;color:#fbbf24;font-size:13px;margin-bottom:8px;font-weight:900;background:#1e293b;padding:8px;border-radius:8px"></div>
<div class="card">
<input type="date" id="fecha">
<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px">
<div><label>CONSTRUCTORA</label><div class="row"><input id="constructora" value="Alza"><button class="mic" id="m-constructora" onclick="voz('constructora','texto')">🎤</button></div></div>
<div><label>OBRA</label><div class="row"><input id="obra"><button class="mic" id="m-obra" onclick="voz('obra','texto')">🎤</button></div></div>
</div>
<label>COMPAÑERO</label><div class="row"><input id="companero" value="Juan"><button class="mic" id="m-companero" onclick="voz('companero','texto')">🎤</button></div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px">
<div><label>Portal</label><div class="row"><input id="portal"><button class="mic" id="m-portal" onclick="voz('portal','numero')">🎤</button></div></div>
<div><label>Planta</label><div class="row"><input id="planta"><button class="mic" id="m-planta" onclick="voz('planta','numero')">🎤</button></div></div>
<div><label>PISO A-Z + Ñ</label><div class="row"><input id="piso" maxlength="1" placeholder="A" style="text-transform:uppercase;text-align:center;font-weight:900;font-size:18px"><button class="mic" id="m-piso" onclick="voz('piso','piso')">🎤</button></div></div>
</div>
<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px">
<div><label>Tarima m2</label><div class="row"><input id="tarima"><button class="mic" id="m-tarima" onclick="voz('tarima','numero')">🎤</button></div></div>
<div><label>Rodapié ml</label><div class="row"><input id="rodapie"><button class="mic" id="m-rodapie" onclick="voz('rodapie','numero')">🎤</button></div></div>
</div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px">
<div><label>Rod 7cm</label><div class="row"><input id="r7"><button class="mic" id="m-r7" onclick="voz('r7','numero')">🎤</button></div></div>
<div><label>Rod 9cm</label><div class="row"><input id="r9"><button class="mic" id="m-r9" onclick="voz('r9','numero')">🎤</button></div></div>
<div><label>Rod 10cm</label><div class="row"><input id="r10"><button class="mic" id="m-r10" onclick="voz('r10','numero')">🎤</button></div></div>
</div>
<div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px">
<div><label>Una goma</label><div class="row"><input id="g1"><button class="mic" id="m-g1" onclick="voz('g1','numero')">🎤</button></div></div>
<div><label>Doble goma</label><div class="row"><input id="g2"><button class="mic" id="m-g2" onclick="voz('g2','numero')">🎤</button></div></div>
<div><label>Chapa</label><div class="row"><input id="chapa"><button class="mic" id="m-chapa" onclick="voz('chapa','numero')">🎤</button></div></div>
</div>
<label>OBSERVACIÓN</label><div class="row"><textarea id="obs" rows="2"></textarea><button class="mic" id="m-obs" onclick="voz('obs','texto')">🎤</button></div>
<button class="btn btn-save" onclick="guardar()">💾 Guardar Parte 007</button>
</div>
<div class="card"><div id="tabla"></div><button class="btn btn-excel" onclick="excelConLogo()">📥 EXCEL A COLORES</button></div>
<script>
let ahora=new Date(); [fecha.valueAsDate](http://fecha.valueasdate/)=ahora;
[document.getElementById](http://document.getelementbyid/)('fechaTop').innerText=[ahora.toLocaleDateString](http://ahora.tolocaledatestring/)('es-ES',{weekday:'long',day:'2-digit',month:'long',year:'numeric'}).toUpperCase();

function textoANumero(t){
 if(!t) return '';
 t=[t.toLowerCase](http://t.tolowercase/)().replace('coma','.').trim();
 let m=[t.match](http://t.match/)(/(\d+([.,]\d+)?)/); if(m) return m[0].replace(',','.');
 const map={cero:0,uno:1,una:1,dos:2,tres:3,cuatro:4,cinco:5,seis:6,siete:7,ocho:8,nueve:9,diez:10,once:11,doce:12,trece:13,catorce:14,quince:15,dieciseis:16,veinte:20,treinta:30,cuarenta:40,cincuenta:50,sesenta:60,setenta:70,ochenta:80,noventa:90,cien:100};
 let tot=0; [t.split](http://t.split/)(/[\s-]+/).forEach(p=>{if(map[p]!==undefined) tot+=map[p];});
 return tot>0?String(tot):'';
}
// FIX PISO - NO SE CONFUNDE
function letraPiso(v){
 if(!v) return '';
 v=[v.toLowerCase](http://v.tolowercase/)().trim().replace(/piso|letra/g,'').trim();
 const mapa={'a':'A','ha':'A','ah':'A','be':'B','b':'B','ce':'C','c':'C','se':'C','de':'D','d':'D','e':'E','efe':'F','f':'F','ge':'G','g':'G','hache':'H','ache':'H','h':'H','i':'I','jota':'J','j':'J','ka':'K','k':'K','ele':'L','l':'L','eme':'M','m':'M','ene':'N','n':'N','eñe':'Ñ','enye':'Ñ','ñ':'Ñ','o':'O','pe':'P','p':'P','cu':'Q','q':'Q','ere':'R','erre':'R','r':'R','ese':'S','s':'S','te':'T','t':'T','u':'U','uve':'V','ve':'V','v':'V','doble ve':'W','doble uve':'W','uve doble':'W','w':'W','equis':'X','x':'X','ye':'Y','i griega':'Y','y':'Y','zeta':'Z','z':'Z','seta':'Z'};
 let keys=[Object.keys](http://object.keys/)(mapa).sort((a,b)=>[b.length-a.length](http://b.length-a.length/));
 for(let k of keys){ if(v===k || [v.endsWith](http://v.endswith/)(' '+k) || [v.startsWith](http://v.startswith/)(k+' ')) return mapa[k]; }
 let m=[v.toUpperCase](http://v.touppercase/)().match(/[A-ZÑ]/); return m?m[0].slice(-1):'';
}
function cap(s){if(!s)return'';return [s.split](http://s.split/)(' ').map(w=>[w.charAt](http://w.charat/)(0).toUpperCase()+[w.slice](http://w.slice/)(1).toLowerCase()).join(' ')}
let datos=[JSON.parse](http://json.parse/)([localStorage.getItem](http://localstorage.getitem/)('oscar007final')||'[]');
function voz(id,tipo){
 const SR=[window.SpeechRecognition](http://window.speechrecognition/)||[window.webkitSpeechRecognition](http://window.webkitspeechrecognition/);
 if(!SR){alert('Usa Chrome');return}
 const r=new SR(); [r.lang](http://r.lang/)='es-ES';
 const btn=[document.getElementById](http://document.getelementbyid/)('m-'+id); const inp=[document.getElementById](http://document.getelementbyid/)(id);
 if(btn)[btn.classList.add](http://btn.classlist.add/)('activo'); [inp.placeholder](http://inp.placeholder/)='🎧...';
 [r.start](http://r.start/)();
 [r.onresult](http://r.onresult/)=e=>{
  let v=[e.results](http://e.results/)[0][0].transcript;
  if(tipo=='numero') v=textoANumero(v);
  if(tipo=='piso') v=letraPiso(v);
  if(tipo=='texto') v=cap(v);
  [inp.value](http://inp.value/)=v;
  if(btn)[btn.classList.remove](http://btn.classlist.remove/)('activo'); [inp.placeholder](http://inp.placeholder/)='';
 };
 [r.onend](http://r.onend/)=()=>{if(btn)[btn.classList.remove](http://btn.classlist.remove/)('activo');};
}
[document.getElementById](http://document.getelementbyid/)('piso').addEventListener('input',e=>{
 let v=[e.target.value.toUpperCase](http://e.target.value.touppercase/)().replace(/[^A-ZÑ]/g,'').slice(0,1);
 [e.target.value](http://e.target.value/)=v;
});
function guardar(){
 if(![obra.value](http://obra.value/)||![tarima.value](http://tarima.value/)){alert('Falta obra y tarima');return}
 let d={
  fecha:[fecha.value](http://fecha.value/), constructora:cap([constructora.value](http://constructora.value/)), obra:cap([obra.value](http://obra.value/)), companero:cap([companero.value](http://companero.value/)),
  portal:textoANumero([portal.value](http://portal.value/))||[portal.value](http://portal.value/), planta:textoANumero([planta.value](http://planta.value/))||[planta.value](http://planta.value/), piso:letraPiso([piso.value](http://piso.value/)),
  tarima:textoANumero([tarima.value](http://tarima.value/))||[tarima.value](http://tarima.value/), rodapie:textoANumero([rodapie.value](http://rodapie.value/))||[rodapie.value](http://rodapie.value/),
  r7:textoANumero([document.getElementById](http://document.getelementbyid/)('r7').value)||0,
  r9:textoANumero([document.getElementById](http://document.getelementbyid/)('r9').value)||0,
  r10:textoANumero([document.getElementById](http://document.getelementbyid/)('r10').value)||0,
  g1:textoANumero([document.getElementById](http://document.getelementbyid/)('g1').value)||0,
  g2:textoANumero([document.getElementById](http://document.getelementbyid/)('g2').value)||0,
  chapa:textoANumero([document.getElementById](http://document.getelementbyid/)('chapa').value)||0,
  obs:[obs.value](http://obs.value/)
 };
 [datos.push](http://datos.push/)(d); [localStorage.setItem](http://localstorage.setitem/)('oscar007final',[JSON.stringify](http://json.stringify/)(datos)); render();
}
function render(){[tabla.innerHTML](http://tabla.innerhtml/)=[datos.map](http://datos.map/)((x,i)=>`<div style="font-size:11px;border-bottom:1px solid #334155;padding:4px 0">${[x.fecha](http://x.fecha/)} ${[x.obra](http://x.obra/)} P${[x.portal](http://x.portal/)}${[x.piso](http://x.piso/)} - ${[x.tarima](http://x.tarima/)}m² R10:${x.r10} - ${[x.obs](http://x.obs/)} <b style="color:red;cursor:pointer" onclick="[datos.splice](http://datos.splice/)(${i},1);[localStorage.setItem](http://localstorage.setitem/)('oscar007final',[JSON.stringify](http://json.stringify/)(datos));render()"> ✕</b></div>`).join('');}
async function excelConLogo(){
 if(![datos.length](http://datos.length/)){alert('Sin datos');return}
 const wb=new [ExcelJS.Workbook](http://exceljs.workbook/)(); const ws=[wb.addWorksheet](http://wb.addworksheet/)('007 OSCAR');
 [ws.getCell](http://ws.getcell/)('A1').value='🛡️ 007 OSCAR - '+[document.getElementById](http://document.getelementbyid/)('fechaTop').innerText;
 const headers=["Fecha","Constructora","Obra","Compañero","Portal","Planta","Piso","Tarima m2","Rodapie ml","Rod 7cm","Rod 9cm","Rod 10cm","Una goma","Doble goma","Chapa","Observación"];
 const colores=["FF1E3A8A","FF15803D","FFEA580C","FF7C3AED","FFDB2777","FF0E7490","FFDC2626","FFF97316","FF16A34A","FF2563EB","FF9333EA","FFEA580C","FF059669","FF0891B2","FF4F46E5","FF1F2937"];
 const row=[ws.getRow](http://ws.getrow/)(3); [row.values](http://row.values/)=headers;
 [row.eachCell](http://row.eachcell/)((c,i)=>{[c.fill](http://c.fill/)={type:'pattern',pattern:'solid',fgColor:{argb:colores[i-1]}};[c.font](http://c.font/)={bold:true,color:{argb:'FFFFFFFF'}};[c.alignment](http://c.alignment/)={horizontal:'center',vertical:'middle',wrapText:true};});
 [ws.columns](http://ws.columns/)=[{width:12},{width:14},{width:20},{width:14},{width:8},{width:10},{width:8},{width:12},{width:12},{width:10},{width:10},{width:10},{width:12},{width:12},{width:10},{width:50}];
 [datos.forEach](http://datos.foreach/)(d=>{
  const r=[ws.addRow](http://ws.addrow/)([[d.fecha](http://d.fecha/),[d.constructora](http://d.constructora/),[d.obra](http://d.obra/),[d.companero](http://d.companero/),[d.portal](http://d.portal/),[d.planta](http://d.planta/),[d.piso](http://d.piso/),[d.tarima](http://d.tarima/),[d.rodapie](http://d.rodapie/),d.r7,d.r9,d.r10,d.g1,d.g2,[d.chapa](http://d.chapa/),[d.obs](http://d.obs/)]);
  [r.eachCell](http://r.eachcell/)((c,j)=>{
   [c.alignment](http://c.alignment/)={wrapText:true, vertical:'middle', horizontal:j===16?'left':'center'};
   [c.border](http://c.border/)={top:{style:'thin',color:{argb:'FF334155'}},left:{style:'thin',color:{argb:'FF334155'}},bottom:{style:'thin',color:{argb:'FF334155'}},right:{style:'thin',color:{argb:'FF334155'}}};
   if(j===16){
    [c.fill](http://c.fill/)={type:'pat

