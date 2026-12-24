/* TPV local-only preview. No upload, external URLs or conversion service. */
'use strict';
window.TPVViewer=(()=>{
const el=(tag,cls,text)=>{const n=document.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;return n};
const button=(text,action)=>{const b=el('button','secondary',text);b.type='button';b.onclick=action;return b};
const kids=(e,n)=>Array.from(e?.children||[]).filter(x=>x.localName===n);
const first=(e,n)=>kids(e,n)[0];
const all=(e,n)=>Array.from(e?.getElementsByTagNameNS('*',n)||[]);
const attr=(e,n)=>e&&[...e.attributes].find(a=>a.localName===n)?.value||'';
const xml=text=>{const d=new DOMParser().parseFromString(text,'application/xml');if(d.getElementsByTagName('parsererror').length)throw Error('Officeファイルの内容を読み取れません');return d};
const pathJoin=(base,path)=>{const parts=(path.startsWith('/')?path.slice(1):base+'/'+path).split('/'),out=[];for(const p of parts){if(p==='..')out.pop();else if(p&&p!=='.')out.push(p)}return out.join('/')};
const textDecoder=new TextDecoder('utf-8');
/* Read the OOXML ZIP central directory; never execute content, macros or external relationships. */
async function zipReader(blob){
 const u=new Uint8Array(await blob.arrayBuffer()),v=new DataView(u.buffer);let e=-1;
 for(let i=u.length-22;i>=Math.max(0,u.length-65557);i--)if(v.getUint32(i,true)===0x06054b50&&i+22+v.getUint16(i+20,true)===u.length){e=i;break}
 if(e<0||v.getUint16(e+4,true)||v.getUint16(e+6,true))throw Error('対応していないOfficeファイル形式です');
 const count=v.getUint16(e+10,true);let p=v.getUint32(e+16,true);const index=new Map();
 if(count>20000)throw Error('ファイルが大きすぎます');
 for(let i=0;i<count;i++){if(p+46>u.length||v.getUint32(p,true)!==0x02014b50)throw Error('Officeファイルが破損しています');
 const flags=v.getUint16(p+8,true),method=v.getUint16(p+10,true),csize=v.getUint32(p+20,true),usize=v.getUint32(p+24,true),nl=v.getUint16(p+28,true),xl=v.getUint16(p+30,true),cl=v.getUint16(p+32,true),offset=v.getUint32(p+42,true);
 if(p+46+nl+xl+cl>u.length)throw Error('Officeファイルが破損しています');
 const name=textDecoder.decode(u.subarray(p+46,p+46+nl));index.set(name,{flags,method,csize,usize,offset});p+=46+nl+xl+cl}
 async function read(name){const q=index.get(name);if(!q)return null;
 if(q.flags&1||q.usize>64*1024*1024)throw Error('暗号化されたファイルまたは大きすぎるファイルです');
 const o=q.offset;if(o+30>u.length||v.getUint32(o,true)!==0x04034b50)throw Error('Officeファイルが破損しています');
 const from=o+30+v.getUint16(o+26,true)+v.getUint16(o+28,true),to=from+q.csize;if(to>u.length)throw Error('Officeファイルが破損しています');
 if(q.method===0){if(q.csize!==q.usize)throw Error('ファイルサイズが不正です');return u.subarray(from,to)}
 if(q.method!==8||!('DecompressionStream' in window))throw Error('この端末ではOfficeの展開に対応していません');
 const reader=new Blob([u.subarray(from,to)]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
 let total=0;const chunks=[];for(;;){const r=await reader.read();if(r.done)break;total+=r.value.length;if(total>q.usize||total>64*1024*1024){await reader.cancel();throw Error('展開サイズが不正です')}chunks.push(r.value)}
 if(total!==q.usize)throw Error('ファイルサイズが不正です');const out=new Uint8Array(total);let pos=0;for(const c of chunks){out.set(c,pos);pos+=c.length}return out
 }
 return {read,async text(n){const r=await read(n);return r?textDecoder.decode(r):null},async xml(n){const t=await this.text(n);return t?xml(t):null}}
}
function relationships(d,base){const map=new Map;for(const r of all(d,'Relationship'))if(attr(r,'TargetMode')!=='External'){const t=attr(r,'Target');if(t&&!/^(?:[a-z]+:|\/\/)/i.test(t))map.set(attr(r,'Id'),pathJoin(base,t))}return map}
function wordText(run){let out='';for(const n of run.childNodes){if(n.nodeType!==1)continue;switch(n.localName){case't':out+=n.textContent;break;case'tab':out+='\t';break;case'br':case'cr':out+='\n';break;default:if(!['rPr','drawing','pict','instrText'].includes(n.localName))out+=wordText(n)}}return out}
const colIndex=s=>{let n=0;for(const c of String(s).match(/^[A-Z]+/i)?.[0].toUpperCase()||'')n=n*26+c.charCodeAt(0)-64;return n};
function colLabel(n){let s='';for(;n>0;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s}
function open(body,name,typ,blob,url){
 let active=true,loadingTask=null,renderTask=null,doc=null,passwordProtected=false;const extraUrls=[],ext=name.split('.').pop().toLowerCase();
 const session={dispose(){active=false;try{renderTask?.cancel()}catch{};if(loadingTask)Promise.resolve(loadingTask.destroy()).catch(()=>{});extraUrls.forEach(u=>URL.revokeObjectURL(u))}};
 const live=()=>active,reset=()=>{if(live())body.replaceChildren()};
 function status(msg,error=false){if(!active)return;reset();body.append(el('div','viewerstatus'+(error?' error':''),msg))}
 function note(msg){const n=el('p','viewer-note',msg);body.append(n);return n}
 function layout(){reset();const bar=el('div','viewerbar'),scroll=el('div','viewerscroll');body.append(bar,scroll);return {bar,scroll}}
 async function pdf(){
   status('PDFを読み込み中…');
   let runtime;
   try{runtime=await (await import('./pdf-runtime-v8.js')).loadPDFRuntime()}
   catch(cause){throw Object.assign(Error('PDF閲覧機能の読み込みに失敗しました。オンラインでアプリを更新し、設定でオフライン準備完了を確認してください。'),{name:'PDFRuntimeError',cause})}
   if(!live())return;
   const data=await blob.arrayBuffer();if(!live())return;
   loadingTask=runtime.engine.getDocument({...runtime.options,data});
   loadingTask.onPassword=()=>{loadingTask.destroy().catch(()=>{});if(live())status('パスワード付きPDFはアプリ内表示に対応していません。元ファイルは保持されています。',true);passwordProtected=true};
   doc=await loadingTask.promise;if(!live())return;
   const {bar,scroll}=layout();let pageNo=1,zoom=1,seq=0;
   const prev=button('前へ',()=>go(pageNo-1)),next=button('次へ',()=>go(pageNo+1));
   const pageInput=el('input');pageInput.type='number';pageInput.min='1';pageInput.max=String(doc.numPages);pageInput.value='1';pageInput.setAttribute('aria-label','ページ番号');
   const count=el('span','pagecount','/ '+doc.numPages+' ページ');
   const label=el('span','zoomlabel','100%');
   const minus=button('−',()=>setZoom(zoom/1.25));minus.setAttribute('aria-label','縮小');
   const plus=button('＋',()=>setZoom(zoom*1.25));plus.setAttribute('aria-label','拡大');
   const fit=button('幅に合わせる',()=>setZoom(1));
   bar.append(prev,pageInput,count,next,minus,label,plus,fit);pageInput.onchange=()=>go(Number(pageInput.value));pageInput.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();go(Number(pageInput.value))}};
   const sheet=el('div','pdfsheet');scroll.append(sheet);
   async function draw(){const k=++seq;try{try{renderTask?.cancel()}catch{};renderTask=null;prev.disabled=pageNo===1;next.disabled=pageNo===doc.numPages;pageInput.value=String(pageNo);label.textContent=Math.round(zoom*100)+'%';
     sheet.replaceChildren(el('div','viewerstatus','表示中…'));const page=await doc.getPage(pageNo);if(!live()||k!==seq)return;
     const base=page.getViewport({scale:1});const width=Math.max(200,scroll.clientWidth-32);const scale=Math.min(6,width/base.width*zoom);const vp=page.getViewport({scale});
     const dpr=Math.min(devicePixelRatio||1,1.5,Math.sqrt(5000000/(vp.width*vp.height)));const canvas=el('canvas');canvas.width=Math.max(1,Math.round(vp.width*dpr));canvas.height=Math.max(1,Math.round(vp.height*dpr));canvas.style.width=vp.width+'px';canvas.style.height=vp.height+'px';canvas.setAttribute('aria-label','PDF '+pageNo+'ページ');sheet.replaceChildren(canvas);
     const context=canvas.getContext('2d',{alpha:false});if(!context)throw Error('Canvas unavailable');
     renderTask=page.render({canvas,canvasContext:context,viewport:vp,transform:[dpr,0,0,dpr,0,0],background:'#ffffff'});await renderTask.promise;
   }catch(e){if(live()&&k===seq&&e?.name!=='RenderingCancelledException'){console.warn('TPV PDF render:',e);sheet.replaceChildren(el('div','viewerstatus error','PDFのページ描画に失敗しました。縮小や別ページを試してください。登録データはそのままです。'),button('再試行',draw))}}}
   function go(n){pageNo=Math.min(doc.numPages,Math.max(1,Math.trunc(n)||pageNo));scroll.scrollTop=0;scroll.scrollLeft=0;draw()}
   function setZoom(v){zoom=Math.min(4,Math.max(.5,v));draw()}
   draw()
 }
 async function word(){
   const z=await zipReader(blob);const d=await z.xml('word/document.xml');if(!d)throw Error('Word文書の本文が見つかりません');
   const rel=relationships(await z.xml('word/_rels/document.xml.rels'),'word');if(!live())return;
   const {bar,scroll}=layout();bar.hidden=true;
   note('Word簡易閲覧：本文・表・対応画像を表示します。ページ配置や装飾は原本と異なる場合があります。');
   const page=el('div','officepage');scroll.append(page);
   async function paragraph(n){const p=el('p');const style=attr(first(first(n,'pPr'),'pStyle'),'val');if(/heading|title/i.test(style)){p.style.fontWeight='700';p.style.fontSize='1.2em'}
     for(const run of all(n,'r')){if(!live())return p;
       const span=el('span','',wordText(run));const pr=first(run,'rPr');if(first(pr,'b')&&attr(first(pr,'b'),'val')!=='0')span.style.fontWeight='700';if(first(pr,'i'))span.style.fontStyle='italic';if(first(pr,'u'))span.style.textDecoration='underline';p.append(span);
       for(const blip of all(run,'blip')){const path=rel.get(attr(blip,'embed'));if(!path||!/^word\/media\//.test(path))continue;const ex=path.split('.').pop().toLowerCase();const mt={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',webp:'image/webp',bmp:'image/bmp'}[ex];if(!mt)continue;const data=await z.read(path);if(!data||!live())continue;const u=URL.createObjectURL(new Blob([data],{type:mt}));extraUrls.push(u);const img=el('img','officeimage');img.src=u;img.alt='文書内画像';p.append(img)}
     }
     if(!p.childNodes.length)p.append(document.createTextNode(' '));return p
   }
   async function blocks(parent,target){for(const n of parent?.children||[]){if(!live())return;if(n.localName==='p')target.append(await paragraph(n));else if(n.localName==='tbl'){const t=el('table');for(const row of kids(n,'tr')){const tr=el('tr');for(const cell of kids(row,'tc')){const td=el('td');const span=Number(attr(first(first(cell,'tcPr'),'gridSpan'),'val'));if(span>1&&span<100)td.colSpan=span;await blocks(cell,td);tr.append(td)}t.append(tr)}target.append(t)}else if(n.localName==='sdt'){await blocks(first(n,'sdtContent'),target)}}}
   await blocks(first(d.documentElement,'body'),page);if(!page.childNodes.length&&active)page.append(el('p','','表示できる本文がありません'));
 }
 async function excel(){
   const z=await zipReader(blob),wb=await z.xml('xl/workbook.xml');if(!wb)throw Error('Excelブックが見つかりません');
   const rel=relationships(await z.xml('xl/_rels/workbook.xml.rels'),'xl');const sheets=all(wb,'sheet').map(s=>({name:attr(s,'name'),path:rel.get(attr(s,'id'))})).filter(s=>s.path);
   const shared=await z.xml('xl/sharedStrings.xml'),strings=all(shared,'si').map(x=>all(x,'t').map(t=>t.textContent).join(''));if(!live())return;
   if(!sheets.length)throw Error('表示できるシートがありません');
   const {bar,scroll}=layout();note('Excel簡易閲覧：セルの値・保存された数式結果を表示します。書式、図表、再計算には対応していません。');
   const select=el('select');select.setAttribute('aria-label','シート');for(const [i,s] of sheets.entries()){const o=el('option','',s.name);o.value=i;select.append(o)}
   let rows=[],page=0,cols=1,colPage=0,seq=0;const rowsPer=80,colsPer=20;
   const prev=button('前の行',()=>{page--;draw()}),next=button('次の行',()=>{page++;draw()}),left=button('前の列',()=>{colPage--;draw()}),right=button('次の列',()=>{colPage++;draw()}),info=el('span','pagecount');bar.append(select,prev,next,left,right,info);
   function draw(){if(!live())return;page=Math.max(0,Math.min(page,Math.ceil(rows.length/rowsPer)-1));colPage=Math.max(0,Math.min(colPage,Math.ceil(cols/colsPer)-1));const min=colPage*colsPer+1,max=Math.min(cols,min+colsPer-1);prev.disabled=page===0;next.disabled=(page+1)*rowsPer>=rows.length;left.disabled=colPage===0;right.disabled=max===cols;info.textContent=(rows.length?String(page*rowsPer+1)+'–'+Math.min(rows.length,(page+1)*rowsPer):'0')+' / '+rows.length+' 行　'+colLabel(min)+'–'+colLabel(max);const t=el('table','sheettable'),thead=el('thead'),heading=el('tr');heading.append(el('th','','行'));for(let c=min;c<=max;c++)heading.append(el('th','',colLabel(c)));thead.append(heading);t.append(thead);const tbody=el('tbody');for(const row of rows.slice(page*rowsPer,(page+1)*rowsPer)){const tr=el('tr');tr.append(el('td','',row.n));for(let c=min;c<=max;c++)tr.append(el('td','',row.vals.get(c)||''));tbody.append(tr)}t.append(tbody);scroll.replaceChildren(t);scroll.scrollTop=0;scroll.scrollLeft=0}
   async function load(){const k=++seq;scroll.replaceChildren(el('div','viewerstatus','シートを読み込み中…'));for(const b of [prev,next,left,right])b.disabled=true;
     try{const x=await z.xml(sheets[Number(select.value)].path);if(!live()||k!==seq)return;if(!x)throw Error('シートデータがありません');rows=[];cols=1;page=0;colPage=0;
     for(const r of all(x,'row')){const vals=new Map;let col=0;for(const c of kids(r,'c')){col=colIndex(attr(c,'r'))||col+1;const type=attr(c,'t'),v=first(c,'v')?.textContent??'',f=first(c,'f')?.textContent??'';let value=v;if(type==='s')value=strings[Number(v)]??'';else if(type==='inlineStr')value=all(first(c,'is'),'t').map(t=>t.textContent).join('');else if(type==='b')value=v==='1'?'TRUE':'FALSE';if(!value&&f)value='='+f;if(value!==''){vals.set(col,value);cols=Math.max(cols,col)}}rows.push({n:attr(r,'r')||String(rows.length+1),vals})}
     draw()}catch(e){if(live()&&k===seq)scroll.replaceChildren(el('div','viewerstatus error','シートを表示できません。'))}
   }
   select.onchange=load;await load()
 }
 async function run(){
  try{if(typ==='PDF')await pdf();
  else if(ext==='docx')await word();
  else if(ext==='xlsx')await excel();
  else if(typ==='IMG'&&ext!=='svg'&&blob.type!=='image/svg+xml'){const {bar,scroll}=layout();const image=el('img','viewerimage');image.src=url;image.alt=name;const zoom=button('拡大 / 元に戻す',()=>image.classList.toggle('zoomed'));bar.append(zoom);scroll.append(image);image.onerror=()=>status('この画像形式を表示できません。',true)}
  else if(typ==='TXT'||ext==='csv'){const {bar,scroll}=layout();bar.hidden=true;const txt=await blob.slice(0,2000000).text();if(!live())return;scroll.append(el('pre','',txt));if(blob.size>2000000)note('先頭2MBを表示しています。全体は必要時のみ保存してください。')}
  else status('この形式はアプリ内表示に対応していません。旧形式（.doc・.xls）などは、PDF・.docx・.xlsxに変換して登録するとアプリ内で閲覧できます。必要な場合のみ保存してください。');
  }catch(e){if(live()&&!passwordProtected){
    console.warn('TPV viewer:',e);
    let msg;
    if(e?.name==='PDFRuntimeError')msg=e.message;
    else if(e?.name==='PasswordException')msg='パスワード付きPDFはアプリ内表示に対応していません。';
    else if(e?.name==='InvalidPDFException')msg='PDF形式を読み取れません。元ファイルが正常に開けるか確認してください。';
    else if(e?.name==='NotReadableError')msg='保存済みファイルを読み取れませんでした。';
    else if(typ==='PDF'&&/worker|module|version|import|fetch/i.test(e?.message||''))msg='PDF閲覧機能を起動できませんでした。オンラインで更新し、アプリを開き直してください。';
    else if(typ==='PDF')msg='PDF表示処理に失敗しました。ブラウザの更新またはアプリの再起動を試してください。';
    else msg='ファイルを表示できません。形式やブラウザの対応状況を確認してください。';
    status(msg+' 登録データは削除されていません。',true);
    body.append(button('再試行',async()=>{if(loadingTask){try{await loadingTask.destroy()}catch{}loadingTask=null}if(live())run()}));
  }}
 }
 run();return session
}
return {open}
})();
