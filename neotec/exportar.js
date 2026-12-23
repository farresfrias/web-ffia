/* Excel con las mismas columnas (A–Z) y colores que el listado inicial; a partir de AB, los datos que añade la app */
window.crearExcel=async function({P,zona,gris}){
 if(!window.ExcelJS)await new Promise((ok,ko)=>{const s=document.createElement('script');s.src='exceljs.min.js';s.onload=ok;s.onerror=()=>ko(new Error('sin conexión'));document.head.append(s)});
 const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Sheet1',{views:[{state:'frozen',ySplit:5,zoomScale:100}],pageSetup:{orientation:'landscape',paperSize:8,fitToPage:true,fitToWidth:1,fitToHeight:0,printTitlesRow:'2:5'}});
 const now=new Date(),dd=n=>String(n).padStart(2,'0'),stamp=dd(now.getDate())+'/'+dd(now.getMonth()+1)+'/'+now.getFullYear()+' '+dd(now.getHours())+':'+dd(now.getMinutes());
 const W={A:12.6,B:13.5,C:12,D:11.5,E:11,F:11,G:10,H:11,I:12,J:14,K:4.8,L:46,M:10.8,N:25,O:33,P:2,Q:2,R:34,S:22,T:60,U:7,V:22,W:26,X:8,Y:24,Z:22,AA:2,AB:10,AC:18,AD:26,AE:60};for(const k in W)ws.getColumn(k).width=W[k];
 const T={style:'thin',color:{argb:'FFBFBFBF'}},M={style:'medium'},box={top:T,left:T,bottom:T,right:T},fill=c=>({type:'pattern',pattern:'solid',fgColor:{argb:'FF'+c}});
 const H=(a,v,o={})=>{const c=ws.getCell(a);c.value=v;c.font={name:'Calibri',size:11,bold:!o.n};c.fill=fill('D9D9D9');c.border=o.n?box:{top:M,left:M,bottom:M,right:M};c.alignment={horizontal:'center',vertical:'top',wrapText:true}};
 [['A','ACTIVIDAD'],['B','EMPRESA'],['C','PROMOCIÓN'],['D','PRIORIDAD'],['E','ORDEN/ PRIORIDAD'],['F','HACER PROYECTO'],['G','TIPO PROYECTO'],['H','N VIVIENDAS'],['I','IMPORTE VENTA'],['J','TOTAL']].forEach(([c,v])=>H(c+'2',v));ws.getRow(2).height=31;
 H('M3','PROYECTO');ws.mergeCells('M3:N3');H('U3','UBICACIÓN');ws.mergeCells('U3:Y3');H('Z3','TIPO');ws.mergeCells('Z3:Z4');H('AB3','DATOS DE LA APP');ws.mergeCells('AB3:AE3');
 H('R4','ESTADO');ws.mergeCells('R4:S4');H('T4','CONCRECIONES');ws.mergeCells('T4:T5');
 [['M4','Nomencl.'],['N4','Nombre'],['O4','Cliente, notas/arq?'],['U4','PROV.'],['V4','MUNICIPIO'],['W4','calle'],['X4','C.P.'],['Y4','REF.CAT.'],['R5','PROYECTO'],['S5','OBRA'],['AB4','PLAZAS'],['AC4','RESPONSABLE'],['AD4','ZONA'],['AE4','TAREAS PENDIENTES']].forEach(([a,v])=>H(a,v,{n:1}));
 const s4=ws.getCell('L4');s4.value=stamp;s4.font={name:'Calibri',size:11};s4.fill=fill('FFFF00');
 const CA={ACTIVO:'00B050',CANCELADO:'FF0000',PARADA:'FFC000',WIP:'00B0F0',TERMINADO:'BFBFBF'},CE={'FVALSTEC SL':'C5E0B4','CM SL':'8FAADC','NEO-IKS':'FFFF99','NEOTEC':'ADB9CA','SOZARBA':'B4C7E7','MANDARINA':'C55A11'},CP={1:'FF0000',2:'FFFF00',3:'FFC000'},
  CQ={ArqRibera:'C5E0B4','AdriánH':'BDD7EE',JoseCosta:'F8CBAD'},CU={N:'FBE5D6',TOL:'E8D1FB',VA:'FFFF99',AL:'FFFF99',ZAR:'FF9999',TE:'FF9999',HUES:'FF9999',SO:'B4C7E7',CA:'C5E0B4',GI:'FFC000',AN:'5B9BD5',CAD:'C9C9C9',MAL:'C9C9C9',MAD:'CC9900',FORM:'BDD7EE'},
  CZ={'V.BQ':'FF9999','R-V.BQ':'FF9999','VU.AIS':'F6E4DE','VU.ADOS':'F6E4DE',HOTEL:'FFF2CC',RESIDENCIA:'FFF2CC'},CS={LOSA:'F4B183',REVESTIMIENTOS:'C5E0B4',INTERIORES:'FFC000',ESTRUCTURA:'AFABAB',CUBIERTA:'B4C7E7'};
 const est=(v,pte)=>pte||/PTE/i.test(v)?'FF99CC':CS[v]||'',hr=p=>/^(hotel|residencia)$/i.test(String(p.tipo||'').trim()),txt=v=>String(v??'').trim();
 const L=P.slice().sort((a,b)=>(a.n??1e9)-(b.n??1e9)||String(a.name).localeCompare(b.name,'es'));let n=Math.max(0,...L.map(p=>p.n||0)),r=6,sv=0,st=0,sp=0;const last=5+L.length,tareas=[];
 for(const p of L){const k=p.n||++n,A=txt(p.status).toUpperCase(),off=A==='CANCELADO';let nom='',cp='',ref='';const resto=[];
  for(const x of txt(p.note).split(' · ')){let m;if(m=/^Nombre de proyecto: (.*)$/.exec(x))nom=m[1];else if(m=/^C\.P\. (\d{4,5})$/.exec(x))cp=m[1];else if(m=/^ref\. cat\. (.*)$/.exec(x))ref=m[1];else if(x&&!/^N\.º \d+ del listado$/.test(x)&&x!=='Empresa con asterisco en el listado')resto.push(x)}
  const pend=(p.milestones||[]).filter(m=>!m.done),f=d=>d?d.split('-').reverse().join('/'):'',viv=txt(p.viv)===''?null:Number(p.viv),imp=Number(p.imp)||null,tot=(viv||0)*(imp||0),plz=hr(p)&&txt(p.plz)!==''?Number(p.plz):null,h=/^(SI|NO)/.exec(txt(p.hp));
  sv+=viv||0;st+=tot;sp+=plz||0;
  const row={A,B:txt(p.emp),C:p.propia?'PROPIA':'',D:off&&p.prio===2?'':{1:'ALTA',2:'NORMAL',3:'BAJA'}[p.prio||2],E:p.ord||'',F:h?h[1]:'',G:/BIM/.test(txt(p.hp))?'BIM':'',H:viv,I:imp,J:{formula:`H${r}*I${r}`,result:tot},K:k,L:txt(p.name),M:txt(p.code),N:nom,O:p.client||p.arq?(txt(p.client)||'-')+' / '+(txt(p.arq)||'-'):'',R:txt(p.pyE),S:txt(p.obE),T:resto.join(' · '),U:txt(p.prov),V:txt(p.mun),W:txt(p.dir),X:cp,Y:ref,Z:txt(p.tipo),AB:plz,AC:txt(p.resp),AD:zona(p),AE:pend.map(m=>'• '+m.title+(m.date?' ('+f(m.date)+')':'')+(m.resp?' — '+m.resp:'')).join('\n')};
  const pc=row.D?CP[p.prio||2]:'',C={A:CA[A],B:CE[row.B],C:row.C?'FFE699':'',D:pc,E:pc,F:pc,G:pc,O:CQ[txt(p.arq)],R:est(row.R,p.pyp),S:est(row.S,p.obp),U:CU[row.U],Z:CZ[row.Z]};if(!row.R)C.R='';if(!row.S)C.S='';
  for(const c in row){const x=ws.getCell(c+r),v=row[c];x.value=v===''?null:v;x.font={name:'Calibri',size:c==='L'||c==='M'?12:11,strike:off&&!'BCDEFGHIJK'.includes(c),color:{argb:c==='B'&&row.B==='MANDARINA'?'FFFFFFFF':'FF000000'}};x.border=box;x.alignment={vertical:'middle',wrapText:'LOTRAE'.includes(c),horizontal:['L','N','O','T','V','W','B','AD','AE','A','C','D'].includes(c)?'left':'center'};if(C[c])x.fill=fill(C[c]);if('HIJ'.includes(c)||c==='AB')x.numFmt='#,##0';if(c==='M'||c==='X'||c==='Y')x.numFmt='@'}
  const lin=(s,w)=>String(s||'').split('\n').reduce((a,q)=>a+Math.max(1,Math.ceil(q.length/w)),0);ws.getRow(r).height=Math.max(1,lin(row.T,62),lin(row.L,40),lin(row.AE,62),lin(row.O,34),lin(row.R,34))*15.5;
  for(const m of p.milestones||[])tareas.push([k,txt(p.name),txt(p.emp),m.title,{hito:'Hito',tarea:'Tarea',entrega:'Entrega',decision:'Decisión',cobro:'Cobro'}[m.kind]||'',m.date?new Date(m.date+'T00:00:00Z'):null,txt(m.resp)||txt(p.resp),m.note||'',m.done?'SÍ':'NO',A]);r++}
 for(const[a,v]of[['H4',{formula:`SUM(H6:H${last})`,result:sv}],['J4',{formula:`SUM(J6:J${last})`,result:st}],['AB5',{formula:`SUM(AB6:AB${last})`,result:sp}]]){const c=ws.getCell(a);c.value=v;c.font={name:'Calibri',size:11,bold:true};c.alignment={horizontal:'center'};c.numFmt='#,##0'}
 ws.autoFilter={from:'A5',to:'AE'+last};
 const w2=wb.addWorksheet('Tareas',{views:[{state:'frozen',ySplit:1}],pageSetup:{orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0}});
 w2.columns=[['Nº',6],['PROYECTO',40],['EMPRESA',14],['TAREA',50],['TIPO',11],['FECHA',12],['RESPONSABLE',18],['NOTA',46],['HECHA',9],['ACTIVIDAD',13]].map(([header,width])=>({header,width}));
 w2.getRow(1).eachCell(c=>{c.font={name:'Calibri',size:11,bold:true};c.fill=fill('D9D9D9');c.border=box});
 for(const q of tareas){const x=w2.addRow(q);x.eachCell({includeEmpty:true},c=>{c.font={name:'Calibri',size:11};c.border=box;c.alignment={vertical:'top',wrapText:true}});x.getCell(6).numFmt='dd/mm/yyyy'}
 if(tareas.length)w2.autoFilter={from:'A1',to:'J'+(tareas.length+1)};
 const nombre=now.getFullYear()+'.'+dd(now.getMonth()+1)+'.'+dd(now.getDate())+' listado Proyectos-Obras.xlsx';
 return new File([await wb.xlsx.writeBuffer()],nombre,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})};
