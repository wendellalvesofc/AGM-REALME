const {chromium}=require('playwright');
const [,,file,slide,dur,fps,out]=process.argv;
(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1920,height:1080}});
await p.addInitScript(()=>{document.addEventListener('DOMContentLoaded',()=>{const s=document.createElement('style');s.textContent='.ui,.hint,.rotate{display:none!important}';document.head.appendChild(s)})});
await p.goto('file://'+file+'#'+slide);
await p.evaluate(()=>document.fonts.ready);
// restart slide cleanly and freeze time at 0
await p.evaluate(()=>{const s=document.querySelector('.slide.is-active');s.classList.remove('is-active');void s.offsetWidth;s.classList.add('is-active');void s.offsetWidth;document.getAnimations().forEach(a=>{a.pause();a.currentTime=0});});
const n=Math.round(dur*fps);
for(let i=0;i<n;i++){const t=i*1000/fps;
  await p.evaluate(t=>document.getAnimations().forEach(a=>{a.pause();a.currentTime=t}),t);
  await p.screenshot({path:`${out}/f${String(i).padStart(4,'0')}.png`});}
console.log('frames',n);await b.close();})();
