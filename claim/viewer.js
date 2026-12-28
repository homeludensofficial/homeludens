/* 사진 크게 보기 — 새 창 없이 화면 위에서 옆으로 넘긴다. (원본: shared/viewer.js, 클레임·현장지원포털 공용)
   쓰는 법: 사진 묶음에 data-pics="제목", 그 안의 사진 링크 <a href="사진 주소"><img></a> 에 data-pic 을 붙인다.
   넘기기 = 화살표 버튼 · ←→ 키 · 밀기 / 닫기 = × · Esc · 뒤로가기 · 사진 바깥 */
(()=>{
const css=`.hlv{position:fixed;inset:0;z-index:80;background:rgba(24,24,24,.98);color:#fff;outline:none}
.hlv[hidden],.hlv [hidden]{display:none!important}
.hlv-top{position:absolute;top:0;left:0;right:0;z-index:2;display:flex;align-items:center;gap:12px;height:calc(52px + env(safe-area-inset-top,0px));padding:env(safe-area-inset-top,0px) 10px 0 18px;font-size:13px}
.hlv-top b{font-weight:600;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.hlv-top span{flex:1;white-space:nowrap;opacity:.75;font-variant-numeric:tabular-nums}
.hlv button,.hlv .hlv-org{border:0;background:none;color:#fff;font:inherit;cursor:pointer;white-space:nowrap;text-decoration:none;padding:0}
.hlv button:focus-visible,.hlv .hlv-org:focus-visible{outline:2px solid #fff;outline-offset:-2px}
.hlv .hlv-org{opacity:.75;padding:8px}
.hlv .hlv-x{width:44px;height:44px;font-size:26px;line-height:1}
.hlv-track{position:absolute;inset:calc(52px + env(safe-area-inset-top,0px)) 0 calc(20px + env(safe-area-inset-bottom,0px));display:flex;overflow-x:auto;overflow-y:hidden;scroll-snap-type:x mandatory;overscroll-behavior:contain;scrollbar-width:none}
.hlv-track::-webkit-scrollbar{display:none}
.hlv-s{flex:0 0 100%;min-width:0;height:100%;box-sizing:border-box;display:flex;align-items:center;justify-content:center;padding:0 72px;scroll-snap-align:center;scroll-snap-stop:always}
.hlv-s img{max-width:100%;max-height:100%;object-fit:contain;display:block}
.hlv-s.fail img{display:none}
.hlv-s.fail::after{content:"사진을 불러오지 못했습니다";font-size:13px;opacity:.75}
.hlv .lbar{position:absolute;top:50%;z-index:2;transform:translateY(-50%);width:52px;height:88px;font-size:40px;line-height:1;border-radius:8px}
.hlv .lbar:hover{background:rgba(255,255,255,.12)}
.hlv .prev{left:10px}.hlv .next{right:10px}
@media (max-width:760px){.hlv-s{padding:0}.hlv .lbar{width:44px;height:64px;font-size:30px;background:rgba(24,24,24,.45)}.hlv .prev{left:4px}.hlv .next{right:4px}}
@media print{.hlv{display:none!important}}`;
document.head.appendChild(Object.assign(document.createElement('style'),{textContent:css}));
const box=Object.assign(document.createElement('div'),{className:'hlv',hidden:true,tabIndex:-1});
box.setAttribute('role','dialog');box.setAttribute('aria-modal','true');box.setAttribute('aria-label','사진 크게 보기');
box.innerHTML=`<div class="hlv-top"><b></b><span aria-live="polite"></span><a class="hlv-org" target="_blank" rel="noopener">원본 열기</a><button type="button" class="hlv-x" aria-label="닫기">×</button></div>
<div class="hlv-track"></div><button type="button" class="lbar prev" aria-label="이전 사진">‹</button><button type="button" class="lbar next" aria-label="다음 사진">›</button>`;
document.body.appendChild(box);
const q=s=>box.querySelector(s), track=q('.hlv-track'), prev=q('.prev'), next=q('.next');
let list=[], i=0, back=null;
const load=k=>{const im=track.children[k]?.firstChild;if(!im||im.src)return;im.onerror=()=>im.parentNode.classList.add('fail');im.src=list[k];};
function mark(){
  q('.hlv-top span').textContent=`${i+1} / ${list.length}`;q('.hlv-org').href=list[i];
  prev.hidden=i<=0;next.hidden=i>=list.length-1;[i,i+1,i-1].forEach(load);
}
function to(k){i=Math.max(0,Math.min(list.length-1,k));track.scrollLeft=i*track.clientWidth;mark();}
function open(urls,k,title){
  list=urls;back=document.activeElement;q('.hlv-top b').textContent=title||'';
  track.innerHTML=list.map((u,n)=>`<div class="hlv-s"><img alt="사진 ${n+1}"></div>`).join('');
  box.hidden=false;history.pushState({hlv:1},'');to(k);box.focus();
}
function hide(){if(box.hidden)return;box.hidden=true;track.innerHTML='';back?.focus?.({preventScroll:true});}
function close(){hide();if(history.state?.hlv)history.back();}
addEventListener('popstate',hide);
addEventListener('resize',()=>{if(!box.hidden)to(i);});
track.addEventListener('scroll',()=>{const k=Math.round(track.scrollLeft/(track.clientWidth||1));if(k!==i&&list[k]){i=k;mark();}});
box.addEventListener('click',e=>{
  if(e.target===prev)to(i-1);else if(e.target===next)to(i+1);
  else if(e.target.closest('.hlv-x')||e.target.classList.contains('hlv-s'))close();});
document.addEventListener('click',e=>{
  const a=e.target.closest?.('a[data-pic]');if(!a||e.metaKey||e.ctrlKey||e.shiftKey)return;
  e.preventDefault();
  const g=a.closest('[data-pics]')||a.parentNode, ready=[...g.querySelectorAll('a[data-pic]')].filter(x=>x.getAttribute('href')!=='#');
  if(ready.includes(a))open(ready.map(x=>x.href),ready.indexOf(a),g.dataset.pics);
});
addEventListener('keydown',e=>{
  if(box.hidden)return;
  const f={Escape:close,ArrowLeft:()=>to(i-1),ArrowRight:()=>to(i+1),Home:()=>to(0),End:()=>to(list.length-1)}[e.key];
  if(f){e.preventDefault();e.stopImmediatePropagation();f();return;}
  if(e.key==='Tab'){const b=[...box.querySelectorAll('a,button')].filter(x=>!x.hidden),k=b.indexOf(document.activeElement);
    e.preventDefault();b[k<0?0:(k+(e.shiftKey?-1:1)+b.length)%b.length].focus();}
},true);
})();
