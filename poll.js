/* The poll as horizontal bars, shared by index.html, host.html and overlay.html.
   All sizes are in em, so a page scales it by setting font-size on .pb.
   Browsers keep this file: when it changes, raise ?v= in the three pages and in sw.js, and the cache name in sw.js. */
(function(){
const COL=['#15803d','#1d5fe0','#e8650a','#7e22ce'];
const st=document.createElement('style');
st.textContent=`.pb{margin:8px 0;padding:.6em .6em .5em;border-radius:12px;background:#fff8e6;color:#1a1a1a;font-size:16px;line-height:1.3}
.pb h4{margin:0 0 .35em;font-size:1.05em;text-align:center;color:#7a0c12}
.pr{display:flex;align-items:stretch;width:100%;padding:0;border:0;background:none;color:inherit;font:inherit;text-align:left}
.pr>b{flex:0 0 6.2em;box-sizing:border-box;margin:.18em 0;padding:.25em .4em;border-radius:.55em 0 0 .55em;background:#f3e3b0;font-size:.94em;white-space:nowrap}
.pr>b.ok{background:#14532d;color:#fff}.pr>b.bad{background:#a8262d;color:#fff}.pr>b.pick{background:#7a5a00;color:#fff}
button.pr{min-height:46px;cursor:pointer;touch-action:manipulation}
button.pr>b,button.pr>span{display:flex;align-items:center}
button.pr>span{background:#efe6cc;margin:.18em 0;border-radius:0 .55em .55em 0}
button.pr:active>b,button.pr:active>span{background:#e6c75a}
.pr>span{flex:1;min-width:0;display:flex;align-items:center;gap:.3em;padding-right:5em;border-left:2px solid #1a1a1a}
.pr i{flex:none;transition:width .6s;height:1.5em;width:var(--w);border-radius:0 4px 4px 0;background:var(--c)}
.pr em{white-space:nowrap;font-style:normal;font-family:'Times New Roman',serif;font-size:1.12em;font-weight:bold}
.pb .ax{position:relative;height:1.25em;margin:0 5em 0 5.83em;border-top:2px solid #1a1a1a}
.pb .ax span{position:absolute;top:.1em;transform:translateX(-50%);font-family:'Times New Roman',serif;font-size:.75em;color:#444}
.pb p{margin:.35em 0 0;padding:.3em .5em;border-radius:999px;background:#0b1f4d;color:#fff;text-align:center;font-size:.94em}
.pb p b{color:#ffd84a}`;
document.head.appendChild(st);
/* n: how many chose each option, or null while they must stay hidden.
   mark: {option: 'ok'|'bad'|'pick'} colours an option's label. tap: the rows are buttons (data-lq = option). */
window.pollBars=function(n,mark,tap){
  const sum=n?n.reduce((a,b)=>a+b,0):0,pc=[0,1,2,3].map(i=>sum?Math.round(n[i]*100/sum):0),most=n?Math.max(...n):0;
  const top=n?n.map((x,i)=>x===most?i+1:0).filter(Boolean):[],sign={ok:'✓ ',bad:'✗ '};
  return `<div class="pb"><h4>${n?`📊 ಉತ್ತರಿಸಿದವರ ಪ್ರತಿಶತ ವಿವರ (ಒಟ್ಟು ${sum})`:tap?'👆 ಸರಿಯಾದ ಆಯ್ಕೆಯನ್ನು ಮುಟ್ಟಿ':'📊 ಪೋಲ್'}</h4>`
    +pc.map((x,i)=>{const k=i+1,m=mark&&mark[k]||'',g=tap?'button':'div';
      return `<${g} class="pr"${tap?` data-lq="${k}"`:''}><b class="${m}">${sign[m]||''}ಆಯ್ಕೆ ${k}</b><span><i style="--w:${tap?3:x}%;--c:${COL[i]}"></i>${n?`<em>${x}% (${n[i]})</em>`:''}</span></${g}>`}).join('')
    +(n?`<div class="ax">${[0,20,40,60,80,100].map(k=>`<span style="left:${k}%">${k}%</span>`).join('')}</div>
    <p>${sum?`ಅತಿ ಹೆಚ್ಚು ಜನ ಆರಿಸಿದ್ದು: <b>ಆಯ್ಕೆ ${top.join(', ')} (${pc[top[0]-1]}%)</b>`:'ಈ ಪ್ರಶ್ನೆಗೆ ಯಾರೂ ಉತ್ತರಿಸಿಲ್ಲ'}</p>`:'')+'</div>';
};
})();
