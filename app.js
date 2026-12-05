'use strict';
const $=id=>document.getElementById(id);let source='',name='',settings=null;
const status=s=>$('status').textContent=s;
function render(){ $('frame').srcdoc=source||'<body style="font:18px Arial;text-align:center;padding:35px">Wybierz samodzielny plik HTML z symulacją.</body>'; }
function toolbar(hidden){$('bar').hidden=hidden;$('show').hidden=!hidden;}
$('hide').onclick=()=>toolbar(true);$('show').onclick=()=>toolbar(false);$('restart').onclick=render;
$('file').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{if(f.size>1000000)throw Error('Limit prototypu: 1 MB');source=await f.text();name=f.name;render();status(name+' — niezapisany');$('save').disabled=!settings;}catch(err){status(err.message);}finally{e.target.value='';}};
$('save').onclick=()=>{if(!settings||!source)return;const savedName=name;$('save').disabled=true;try{settings.set('simulationViewerSource',JSON.stringify({name,source}));settings.saveAsync(r=>{$('save').disabled=false;if(r.status===Office.AsyncResultStatus.Succeeded)status(savedName+' — zapisano ustawienia; zapisz prezentację Ctrl+S');else status('Błąd zapisu: '+r.error.message);});}catch(e){$('save').disabled=false;status('Błąd: '+e.message);}};
render();if(window.Office){Office.onReady(info=>{if(info.host!==Office.HostType.PowerPoint)return;try{settings=Office.context.document.settings;const raw=settings.get('simulationViewerSource');if(raw){const data=JSON.parse(raw);source=data.source;name=data.name;render();toolbar(true);}status(name||'PowerPoint — wybierz HTML');$('save').disabled=!source;}catch(e){status('Błąd Office: '+e.message);}});}
