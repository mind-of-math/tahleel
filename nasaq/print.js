/* ترويسة وترميز نموذج المدرسة للجدول المطبوع (م ك – ع 02 – ن 1) */
(function(){
const A='https://mind-of-math.github.io/tahleel/nasaq/';
const st=document.createElement('style');st.textContent=`
.phd,.pft{display:none;color:#1b2333}
@media print{
.phd{display:grid;grid-template-columns:1fr auto 1fr;align-items:center;gap:8px;margin:0 0 6px;break-inside:avoid}
.phd .r{justify-self:start}.phd .r img{height:62px}
.phd .c{text-align:center;font-weight:700;font-size:14px;line-height:1.6}
.phd .l{justify-self:end;display:flex;flex-direction:column;align-items:center;gap:3px}
.phd .l img{height:40px}.phd .nm{border:1.5px solid #1b2333;padding:1px 10px;font-weight:700;font-size:12px}
.phd .dt{font-size:11px}
.pft{display:flex;justify-content:center;margin-top:10px;break-inside:avoid}
.pft table{border-collapse:collapse;font-size:11px}.pft td{border:1px solid #1b2333;padding:2px 14px;text-align:center}
#out .sc{overflow:visible}table.tt,table.wkt{min-width:0!important;width:100%}table.wkt th,table.wkt td{font-size:8px;padding:2px 1px}table.wkt td small{font-size:7px}
}`;document.head.appendChild(st);
const hdate=()=>{try{return new Intl.DateTimeFormat('ar-SA-u-ca-islamic-umalqura-nu-latn',{day:'numeric',month:'numeric',year:'numeric'}).format(new Date()).replace(/\s*هـ$/,'')+'هـ'}catch(e){return ''}};
const HD=()=>`<div class="phd"><div class="r"><img src="${A}logo-zikr.png" alt="مدارس الذكر"></div><div class="c">المملكة العربية السعودية<br>مدارس الذكر</div><div class="l"><span class="nm">نسخة مضبوطة</span><img src="${A}logo-moe.png" alt="وزارة التعليم"><span class="dt">${hdate()}</span></div></div>`;
const FT='<div class="pft"><table><tr><td>رقم الإصدار (4)</td><td>تاريخ الإصدار 1/ 2 / 1445هـ</td><td>رمز النموذج م ك – ع 02 – ن 1</td></tr></table></div>';
function deco(){const out=document.getElementById('out');if(!out)return;
 out.querySelectorAll('.ttt').forEach(t=>{if(t.previousElementSibling&&t.previousElementSibling.classList.contains('phd'))return;
  t.insertAdjacentHTML('beforebegin',HD());
  let n=t.nextElementSibling;while(n&&!n.classList.contains('sc'))n=n.nextElementSibling;
  let end=n;if(end){let m=end.nextElementSibling;while(m&&!m.classList.contains('phd')&&!m.classList.contains('ttt')){end=m;m=m.nextElementSibling}end.insertAdjacentHTML('afterend',FT)}});
 const wk=out.querySelector('.phd + .ttt.wk');if(wk){wk.classList.remove('wk');wk.previousElementSibling.classList.add('wk')}}
function btn(){const tb=document.getElementById('tabs');if(!tb||tb.querySelector('.wdb')||!document.querySelector('#out table'))return;
 tb.insertAdjacentHTML('beforeend','<button class="o wdb" onclick="nsqWord()">⬇ تنزيل Word</button>')}
if(typeof rT==='function'){const _rT=rT;rT=function(){_rT.apply(this,arguments);deco();btn()};deco();btn()}
/* ---------- Word (.docx) ---------- */
const X=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const hex=c=>{if(!c)return '';c=c.trim();if(c[0]=='#'){c=c.slice(1);if(c.length==3)c=c.split('').map(x=>x+x).join('');return c.toUpperCase()}const m=c.match(/\d+/g);if(m&&m.length>=3){if(m.length>3&&+m[3]===0)return '';return m.slice(0,3).map(v=>(+v).toString(16).padStart(2,'0')).join('').toUpperCase()}return ''};
const run=(t,sz,b)=>`<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>${b?'<w:b/><w:bCs/>':''}<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:rtl/></w:rPr><w:t xml:space="preserve">${X(t)}</w:t></w:r>`;
const par=(inner,jc='center',after=0)=>`<w:p><w:pPr><w:bidi/><w:spacing w:before="0" w:after="${after}" w:line="240" w:lineRule="auto"/><w:jc w:val="${jc}"/></w:pPr>${inner}</w:p>`;
function tblXml(tb,small){const TW=15398,rows=[...tb.rows],occ=[];const cells=[];
 rows.forEach((tr,r)=>{occ[r]=occ[r]||[];let c=0;[...tr.cells].forEach(td=>{while(occ[r][c])c++;const rs=td.rowSpan||1,cs=td.colSpan||1;cells.push({r,c,rs,cs,td});for(let i=0;i<rs;i++){occ[r+i]=occ[r+i]||[];for(let j=0;j<cs;j++)occ[r+i][c+j]=1}c+=cs})});
 const N=Math.max(...occ.slice(0,rows.length).map(a=>a.length)),c0=small?1300:1700,BW=800,bc=new Set(cells.filter(x=>x.td.classList.contains('brk')&&x.cs==1).map(x=>x.c)),cw=Math.floor((TW-c0-BW*bc.size)/Math.max(1,N-1-bc.size)),W=j=>j==0?c0:bc.has(j)?BW:cw;
 const at={};cells.forEach(x=>at[x.r+','+x.c]=x);const sz=small?12:18;
 let h=`<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="${Array.from({length:N},(_,j)=>W(j)).reduce((a,b)=>a+b,0)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${['top','left','bottom','right','insideH','insideV'].map(b=>`<w:${b} w:val="single" w:sz="6" w:space="0" w:color="4A5568"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="20" w:type="dxa"/><w:right w:w="20" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${Array.from({length:N},(_,j)=>`<w:gridCol w:w="${W(j)}"/>`).join('')}</w:tblGrid>`;
 for(let r=0;r<rows.length;r++){h+=`<w:tr><w:trPr><w:cantSplit/><w:jc w:val="center"/></w:trPr>`;let c=0;
  while(c<N){const x=at[r+','+c];let own=x;if(!own){own=cells.find(y=>y.c==c&&y.r<r&&y.r+y.rs>r)}
   if(!own){h+=`<w:tc><w:tcPr><w:tcW w:w="${W(c)}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;c++;continue}
   const w=Array.from({length:own.cs},(_,j)=>W(c+j)).reduce((a,b)=>a+b,0),td=own.td,cs=getComputedStyle(td);
   let fill=hex(td.style.background||td.style.backgroundColor)||hex(cs.backgroundColor);if(fill=='FFFFFF')fill='';
   const brk=td.classList.contains('brk');
   const pr=`<w:tcW w:w="${w}" w:type="dxa"/>${own.cs>1?`<w:gridSpan w:val="${own.cs}"/>`:''}${own.rs>1?(own.r==r?'<w:vMerge w:val="restart"/>':'<w:vMerge/>'):''}${fill?`<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`:''}<w:vAlign w:val="center"/>`;
   if(own.r!=r){h+=`<w:tc><w:tcPr>${pr}</w:tcPr><w:p/></w:tc>`;c+=own.cs;continue}
   const isTh=td.tagName=='TH',parts=[];const b=td.querySelector('b');const sm=td.querySelector('small');
   if(b||sm){if(b)parts.push(par(run(b.textContent.trim(),sz,true)));if(sm)parts.push(par(run(sm.textContent.trim(),sz-2,false)));const rest=[...td.childNodes].filter(n=>n.nodeType==3&&n.textContent.trim());rest.forEach(n=>parts.push(par(run(n.textContent.trim(),sz,isTh))))}
   else{const lines=td.innerText.split('\n').map(t=>t.trim()).filter(Boolean);(lines.length?lines:['']).forEach(t=>parts.push(par(run(t,sz,isTh))))}
   h+=`<w:tc><w:tcPr>${pr}</w:tcPr>${parts.join('')}</w:tc>`;c+=own.cs}
  h+='</w:tr>'}
 return h+'</w:tbl>'}
function loadZip(){return window.JSZip?Promise.resolve():new Promise((ok,no)=>{const s=document.createElement('script');s.src='https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js';s.onload=ok;s.onerror=no;document.head.appendChild(s)})}
async function nsqWord(){const b=document.querySelector('.wdb');try{if(b)b.textContent='جارٍ التجهيز…';await loadZip();
 const out=document.getElementById('out');let body='',first=true;
 out.querySelectorAll('.ttt').forEach(t=>{let n=t.nextElementSibling;while(n&&!n.classList.contains('sc'))n=n.nextElementSibling;const tb=n&&n.querySelector('table');if(!tb)return;
  const small=tb.classList.contains('wkt');
  if(!first)body+='<w:p><w:r><w:br w:type="page"/></w:r></w:p>';first=false;
  body+=t.innerText.split('\n').map(x=>x.trim()).filter(Boolean).map(x=>par(run(x,24,true),'center',40)).join('')+tblXml(tb,small);
  let m=n.nextElementSibling;while(m&&!m.classList.contains('ttt')&&!m.classList.contains('phd')){if(m.classList.contains('ft'))body+=par(run(m.innerText.trim(),18,false),'right',0);m=m.nextElementSibling}});
 const z=new JSZip(),zf=z.file.bind(z);z.file=(n,d)=>zf(n,d,{createFolders:false});const get=async f=>new Uint8Array(await (await fetch(f)).arrayBuffer());
 z.file('word/media/zikr.png',await get(A+'logo-zikr.png'));z.file('word/media/moe.png',await get(A+'logo-moe.png'));
 const img=(id,rid,cx,cy)=>`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="logo${id}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="logo${id}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
 const NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"';
 const noB=`<w:tblBorders>${['top','left','bottom','right','insideH','insideV'].map(b=>`<w:${b} w:val="nil"/>`).join('')}</w:tblBorders>`;
 const cell=(w,inner)=>`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${inner}</w:tc>`;
 const hdr=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${NS}><w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="15398" w:type="dxa"/>${noB}<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5132"/><w:gridCol w:w="5134"/><w:gridCol w:w="5132"/></w:tblGrid><w:tr>`+
  cell(5132,par(img(1,'rZ',720000,684000),'right'))+cell(5134,par(run('المملكة العربية السعودية',22,true))+par(run('مدارس الذكر',22,true)))+
  cell(5132,`<w:tbl><w:tblPr><w:tblW w:w="1700" w:type="dxa"/><w:jc w:val="left"/><w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="1700"/></w:tblGrid><w:tr>${cell(1700,par(run('نسخة مضبوطة',18,true)))}</w:tr></w:tbl>`+par(img(2,'rM',820000,650000),'left')+par(run(hdate(),16,false),'left'))+
  `</w:tr></w:tbl><w:p/></w:hdr>`;
 const ftr=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${NS}><w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="9000" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${['top','left','bottom','right','insideH','insideV'].map(b=>`<w:${b} w:val="single" w:sz="6" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="3000"/><w:gridCol w:w="3400"/></w:tblGrid><w:tr>`+
  cell(2600,par(run('رقم الإصدار (4)',18,false)))+cell(3000,par(run('تاريخ الإصدار 1/ 2 / 1445هـ',18,false)))+cell(3400,par(run('رمز النموذج م ك – ع 02 – ن 1',18,false)))+`</w:tr></w:tbl><w:p/></w:ftr>`;
 z.file('word/header1.xml',hdr);z.file('word/footer1.xml',ftr);
 z.file('word/_rels/header1.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rZ" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/zikr.png"/><Relationship Id="rM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/moe.png"/></Relationships>');
 z.file('word/_rels/document.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>');
 z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>');
 z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
 z.file('word/document.xml',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rH"/><w:footerReference w:type="default" r:id="rF"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="2000" w:right="720" w:bottom="1100" w:left="720" w:header="300" w:footer="300" w:gutter="0"/><w:bidi/></w:sectPr></w:body></w:document>`);
 const blob=await z.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
 const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='جدول الحصص.docx';document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1500);
 }catch(e){alert('تعذّر تجهيز ملف Word، تأكدي من الإنترنت ثم حاولي مرة أخرى.')}finally{if(b)b.textContent='⬇ تنزيل Word'}}
window.nsqWord=nsqWord;
})();
