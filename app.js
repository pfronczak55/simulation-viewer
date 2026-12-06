'use strict';
const $=id=>document.getElementById(id);let source='',name='',settings=null;
const status=s=>$('status').textContent=s;
function render(){ $('frame').srcdoc=source||'<body style="font:18px Arial;text-align:center;padding:35px">Wybierz samodzielny plik HTML z symulacją.</body>'; }
function toolbar(hidden){$('bar').hidden=hidden;$('show').hidden=!hidden;}
$('hide').onclick=()=>toolbar(true);$('show').onclick=()=>toolbar(false);$('restart').onclick=render;
$('file').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{if(f.size>1000000)throw Error('Limit prototypu: 1 MB');source=await f.text();name=f.name;render();status(name+' — niezapisany');$('save').disabled=!settings;}catch(err){status(err.message);}finally{e.target.value='';}};
$('save').onclick=()=>{if(!settings||!source)return;const savedName=name;$('save').disabled=true;try{settings.set('simulationViewerSource',JSON.stringify({name,source}));settings.saveAsync(r=>{$('save').disabled=false;if(r.status===Office.AsyncResultStatus.Succeeded)status(savedName+' — zapisano ustawienia; zapisz prezentację Ctrl+S');else status('Błąd zapisu: '+r.error.message);});}catch(e){$('save').disabled=false;status('Błąd: '+e.message);}};
render();if(window.Office){Office.onReady(info=>{if(info.host!==Office.HostType.PowerPoint)return;try{settings=Office.context.document.settings;const raw=settings.get('simulationViewerSource');if(raw){const data=JSON.parse(raw);source=data.source;name=data.name;render();toolbar(true);}status(name||'PowerPoint — wybierz HTML');$('save').disabled=!source;}catch(e){status('Błąd Office: '+e.message);}});}

// Import local HTML and its directly referenced CSS/JS files.
$('folder').onchange=async e=>{
 try{
  const files=Array.from(e.target.files), map=new Map(files.map(f=>[f.webkitRelativePath,f]));
  const htmls=files.filter(f=>/\.html?$/i.test(f.name));
  if(!htmls.length)throw Error('Brak pliku HTML');
  let main=htmls[0];
  if(htmls.length>1){const chosen=prompt('Wpisz numer pliku HTML:\n'+htmls.map((f,i)=>`${i+1}: ${f.webkitRelativePath}`).join('\n'),'1');if(chosen===null)return;main=htmls[Number(chosen)-1];if(!main)throw Error('Nieprawidłowy numer');}
  const doc=new DOMParser().parseFromString(await main.text(),'text/html');
  const base='https://local.invalid/'+main.webkitRelativePath;
  async function get(ref){const u=new URL(ref,base);if(u.origin!=='https://local.invalid')return null;const f=map.get(decodeURIComponent(u.pathname.slice(1)));if(!f)throw Error('Brak pliku: '+ref);return await f.text();}
  for(const el of doc.querySelectorAll('link[rel="stylesheet"][href]')){const css=await get(el.getAttribute('href'));if(css===null)continue;const style=doc.createElement('style');style.textContent=css;el.replaceWith(style);}
  for(const el of doc.querySelectorAll('script[src]')){const js=await get(el.getAttribute('src'));if(js===null)continue;if(el.type==='module')throw Error('Import modułów JS nie jest obsługiwany');el.removeAttribute('src');el.removeAttribute('integrity');el.removeAttribute('crossorigin');el.textContent=js.replace(/<\/script/gi,'<\\/script');}
  const packed='<!DOCTYPE html>\n'+doc.documentElement.outerHTML;
  if(new Blob([packed]).size>1000000)throw Error('Limit prototypu: 1 MB');
  source=packed;name=main.name;render();status(name+' — połączono pliki; niezapisany');$('save').disabled=!settings;
 }catch(err){status(err.message);}finally{e.target.value='';}
};
