'use strict';
const $=id=>document.getElementById(id),video=$('video'),still=$('still'),timeline=$('timeline');
let clips=[],busy=false,validPreview=false,frames=0,fps=0,frame=0,duration=0;
const post=(cmd,extra={})=>window.chrome.webview.postMessage({cmd,...extra});
const controls=['rows','cols','gap','border','bg','borderColor','labels','font','text'];
const settings=()=>({ids:clips.map(c=>c.id),names:clips.map(c=>c.title),rows:+$('rows').value,cols:+$('cols').value,gap:+$('gap').value,border:+$('border').value,bg:$('bg').value,borderColor:$('borderColor').value,labels:$('labels').checked,font:+$('font').value,text:$('text').value,percent:+$('percent').value,rate:$('rate').value,quality:$('quality').value,frame});
function warning(){const s=settings(),a=clips[0];if(!a)return '';if(clips.length>s.rows*s.cols||s.rows*s.cols>9||s.rows<1||s.cols<1)return 'Layout must contain all videos (maximum 9 cells).';if(clips.some(c=>!c.cfr||c.width!==a.width||c.height!==a.height||Math.abs(c.fps-a.fps)>1e-5||c.frames!==a.frames))return 'Resolution, FPS, frame count or CFR differs. Preview/export blocked; no automatic trimming or distortion.';return ''}
function status(msg,error=false){$('message').textContent=msg;$('message').style.color=error?'#a12424':'';$('message').title=msg}
function invalidate(){video.pause();video.removeAttribute('src');video.load();video.hidden=true;still.hidden=true;validPreview=false;frames=0;frame=0;fps=0;duration=0;timeline.max=0;updateTime();render();}
function setLayout(r,c){$('rows').value=r;$('cols').value=c;const k=r+','+c;$('preset').value=[...$('preset').options].some(o=>o.value===k)?k:'custom';invalidate()}
function autoLayout(){if(clips.length>+$('rows').value*+$('cols').value){const a=clips.length;setLayout(a<=3?1:a<=6?2:3,a<=3?a:3)}}
function button(label,fn){let b=document.createElement('button');b.textContent=label;b.onclick=fn;b.disabled=busy;return b}
function render(){const list=$('list');list.replaceChildren();clips.forEach((c,i)=>{let box=document.createElement('div');box.className='item';let input=document.createElement('input');input.value=c.title;input.maxLength=180;input.disabled=busy;input.title=c.name;input.onchange=()=>{c.title=input.value;invalidate()};let meta=document.createElement('div');meta.className='meta';meta.textContent=c.name+' · '+c.width+' × '+c.height+' · '+c.fps.toFixed(3)+' fps · '+c.duration.toFixed(3)+' s · '+c.codec+(c.cfr?'':' · VFR');let b=document.createElement('div');b.className='buttons';b.append(button('↑',()=>move(i,-1)),button('↓',()=>move(i,1)),button('Replace',()=>post('replace',{id:c.id})),button('Remove',()=>remove(i)));box.append(input,meta,b);list.append(box)});
 let s=settings(),a=clips[0],w=warning();$('warning').hidden=!w;$('warning').textContent=w;$('count').textContent='('+clips.length+'/9)';$('stats').textContent=clips.length+' videos';if(a){let W=s.cols*(a.width+2*s.border)+(s.cols-1)*s.gap,H=s.rows*(a.height+2*s.border+(s.labels?s.font+12:0))+(s.rows-1)*s.gap;let even=x=>Math.max(2,Math.round(x/2)*2);let out=even(W*s.percent/100)+' × '+even(H*s.percent/100);$('resolution').textContent='Output: '+out+' px · '+(s.rate||a.rate)+' fps';$('stats').textContent+=' · '+out+' · '+(s.rate||a.rate)+' fps'}else $('resolution').textContent='No videos';
 $('empty').hidden=clips.length>0||validPreview;$('layoutGrid').hidden=validPreview||!clips.length;$('layoutGrid').style.gridTemplateColumns='repeat('+Math.max(1,Math.min(9,s.cols))+',1fr)';$('layoutGrid').replaceChildren();for(let i=0;i<Math.min(9,s.rows*s.cols);i++){let p=document.createElement('div');p.className='placeholder';p.textContent=clips[i]?.title||'Empty';p.style.background=s.bg;p.style.borderColor=s.borderColor;p.style.color=s.text;$('layoutGrid').append(p)}
 $('previewInfo').textContent=validPreview?'Synchronized composite · '+frames+' frames':clips.length?'Build preview to apply current layout.':'Add matching videos to begin.';
 $('previewBtn').disabled=busy||!a||!!w;$('imageBtn').disabled=busy||!validPreview||!!w;$('exportBtn').disabled=busy||!a||!!w;$('addBtn').disabled=busy||clips.length>=9;$('cancelBtn').hidden=!busy;$('progress').hidden=!busy;
 [...document.querySelectorAll('aside input,aside select')].forEach(e=>e.disabled=busy);
}
function add(){if(!busy&&clips.length<9)post('add')}
function remove(i){if(busy)return;post('remove',{id:clips[i].id});clips.splice(i,1);invalidate()}
function clearAll(){if(busy)return; // host removals serialized by message dispatch, synchronous state changes
 for(const c of clips)post('remove',{id:c.id});clips=[];invalidate()}
function move(i,d){if(busy||i+d<0||i+d>=clips.length)return;[clips[i],clips[i+d]]=[clips[i+d],clips[i]];invalidate()}
function preview(){if(!busy&&clips.length&&!warning()){video.pause();post('preview',{settings:settings()})}}
function exportImage(){if(!busy&&validPreview&&!warning()){video.pause();post('image',{settings:settings()})}}
function exportVideo(){if(!busy&&clips.length&&!warning()){video.pause();post('export',{settings:settings()})}}
function fmt(v){let ms=Math.round(Math.max(0,v)*1000);return String(Math.floor(ms/60000)).padStart(2,'0')+':'+String(Math.floor(ms/1000)%60).padStart(2,'0')+'.'+String(ms%1000).padStart(3,'0')}
function updateTime(){timeline.value=frame;$('time').textContent=fmt(fps?frame/fps:0)+' / '+fmt(duration);$('frameLabel').textContent=frames?'Frame '+(frame+1)+' / '+frames:'Frame —'}
function go(n){if(!validPreview||busy)return;video.pause();frame=Math.max(0,Math.min(frames-1,Math.round(n)));updateTime();post('frame',{frame})}
function step(d){go(frame+d)}
function play(){if(!validPreview||busy)return;still.hidden=true;if(video.ended||frame===frames-1)frame=0;video.currentTime=frame/fps;video.playbackRate=+$('speed').value;video.play().catch(e=>status(e.message,true))}
video.addEventListener('timeupdate',()=>{if(validPreview&&!video.paused){frame=Math.min(frames-1,Math.max(0,Math.round(video.currentTime*fps)));updateTime()}});
if(video.requestVideoFrameCallback){const tick=(_,m)=>{if(validPreview&&!video.paused){frame=Math.min(frames-1,Math.max(0,Math.round(m.mediaTime*fps)));updateTime()}video.requestVideoFrameCallback(tick)};video.requestVideoFrameCallback(tick)}
video.onended=()=>{frame=frames-1;updateTime()};video.onerror=()=>status('WebView2 could not decode the generated WebM preview. Check runtime/codec.',true);
timeline.onchange=()=>go(+timeline.value);timeline.oninput=()=>{if(!busy&&validPreview){frame=+timeline.value;updateTime()}};$('speed').onchange=()=>video.playbackRate=+$('speed').value;
$('preset').onchange=()=>{if($('preset').value!=='custom')setLayout(...$('preset').value.split(',').map(Number))};controls.forEach(id=>$(id).onchange=()=>{if(id==='rows'||id==='cols')$('preset').value='custom';invalidate()});['percent','quality','rate'].forEach(id=>$(id).onchange=render);
document.addEventListener('click',e=>{document.querySelectorAll('details[open]').forEach(d=>{if(!d.contains(e.target)||e.target.tagName==='BUTTON')d.open=false})});
window.chrome.webview.addEventListener('message',e=>{let m=e.data;switch(m.type){case 'busy':busy=m.value;if(busy)$('progress').value=0;render();break;case 'added':{let items=m.items.map(c=>({...c,title:c.name.replace(/\.[^.]+$/,'')}));if(m.replace){let i=clips.findIndex(c=>c.id===m.replace);clips.splice(i,1,...items)}else clips.push(...items);autoLayout();invalidate();status('Video metadata loaded.');break}case 'preview':frames=m.frames;fps=m.fps;duration=m.duration;frame=0;validPreview=true;timeline.max=frames-1;video.src=m.url;video.hidden=false;still.hidden=true;updateTime();render();status('Preview ready.');break;case 'frame':frame=m.frame;still.src=m.url;still.hidden=false;updateTime();break;case 'progress':$('progress').value=m.value;break;case 'done':case 'note':status(m.message);break;case 'error':status(m.message,true);break;}});
render();post('ready');
