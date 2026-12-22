/* The poll as horizontal bars, shared by index.html, host.html and overlay.html.
   All sizes are in em, so a page scales it by setting font-size on .pb.
   sw.js serves this file from its cache first: change the cache name there whenever this file changes. */
(function(){
const COL=['#15803d','#1d5fe0','#e8650a','#7e22ce'];
const st=document.createElement('style');
st.textContent=`.pb{margin:8px 0;padding:.6em .6em .5em;border-radius:12px;background:#fff8e6;color:#1a1a1a;font-size:16px;line-height:1.3}
.pb h4{margin:0 0 .35em;font-size:1.05em;text-align:center;color:#7a0c12}
.pbr{display:grid;grid-template-columns:auto minmax(0,1fr)}
.pbr>b{align-self:center;margin:.18em 0;padding:.25em .5em;border-radius:.55em 0 0 .55em;background:#f3e3b0;font-size:.94em;white-space:nowrap}
.pbr>b.ok{background:#14532d;color:#fff}
.pbr>div{display:flex;align-items:center;gap:.3em;padding-right:3.1em;border-left:2px solid #1a1a1a}
.pbr i{flex:none;height:1.5em;width:var(--w);border-radius:0 4px 4px 0;background:var(--c)}
.pbr em{font-style:normal;font-family:'Times New Roman',serif;font-size:1.12em;font-weight:bold}
.pbr .ax{position:relative;display:block;height:1.25em;padding:0;margin-right:3.1em;border-left:0;border-top:2px solid #1a1a1a}
.ax span{position:absolute;top:.1em;transform:translateX(-50%);font-family:'Times New Roman',serif;font-size:.75em;color:#444}
.pb p{margin:.35em 0 0;padding:.3em .5em;border-radius:999px;background:#0b1f4d;color:#fff;text-align:center;font-size:.94em}
.pb p b{color:#ffd84a}`;
document.head.appendChild(st);
/* n: how many chose each option, ans: the right option (1-4) */
window.pollBars=function(n,ans){
  const sum=n.reduce((a,b)=>a+b,0),pc=n.map(x=>sum?Math.round(x*100/sum):0),most=Math.max(...n),full=Math.max(...pc)>50?100:50;
  const top=n.map((x,i)=>x===most?i+1:0).filter(Boolean);
  return `<div class="pb"><h4>📊 ಉತ್ತರಿಸಿದವರ ಪ್ರತಿಶತ ವಿವರ (ಒಟ್ಟು ${sum})</h4><div class="pbr">`
    +n.map((x,i)=>`<b class="${i+1===ans?'ok':''}">${i+1===ans?'✓ ':''}ಆಯ್ಕೆ ${i+1}</b><div title="${x} ಜನ"><i style="--w:${pc[i]*100/full}%;--c:${COL[i]}"></i><em>${pc[i]}%</em></div>`).join('')
    +`<span></span><div class="ax">${[0,1,2,3,4,5].map(k=>`<span style="left:${k*20}%">${k*full/5}%</span>`).join('')}</div></div>
    <p>${sum?`ಅತಿ ಹೆಚ್ಚು ಜನ ಆರಿಸಿದ್ದು: <b>ಆಯ್ಕೆ ${top.join(', ')} (${pc[top[0]-1]}%)</b>`:'ಈ ಪ್ರಶ್ನೆಗೆ ಯಾರೂ ಉತ್ತರಿಸಿಲ್ಲ'}</p></div>`;
};
})();
