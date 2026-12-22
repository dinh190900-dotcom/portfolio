// Runs every automated check twice against one version of the page and writes the results as JSON.
// Usage: node run-tests.js tested-version/index.html results-before.json [screenshots]
const {chromium}=require('playwright'),fs=require('fs'),path=require('path');
const [,,file,out,shots]=process.argv,url='file://'+path.resolve(file);
const good={name:'Test Person',email:'test@example.com',item:'2',qty:'2',day:'2026-12-23'};
const T=[],t=(id,fn,opt={})=>T.push({id,fn,opt});
const fill=async(p,v)=>{for(const [k,x] of Object.entries({...good,...v})){if(k==='item')await p.selectOption('#item',x);else await p.fill('#'+k,x)}};
const send=p=>p.click('#f .btn'),err=(p,k)=>p.textContent('#'+k+'-e'),done=p=>p.textContent('#done');
const count=(r,what)=>[r.length>0&&r.every(Boolean),`${r.filter(Boolean).length} of ${r.length} ${what}`];
const field=(k,v,ok)=>async p=>{await fill(p,{[k]:v});await send(p);const e=await err(p,k),d=await done(p);return[ok?!e&&!!d:!!e&&!d,e?`Message: "${e}"`:'Accepted, confirmation shown']};

t('TC-01',async p=>{await fill(p,{});await send(p);const d=await done(p);return[d.startsWith('Demo form: nothing was sent'),`Confirmation: "${d}"`]});
t('TC-02',async p=>{await send(p);const n=await p.locator('.e:not(:empty)').count(),f=await p.evaluate(()=>document.activeElement.id);return[n===4&&f==='name',`${n} messages shown, focus on "${f}"`]});
t('TC-03',field('name','   ',false));
t('TC-04',async p=>{const r=[];for(const e of['plain','a@b','a b@example.com']){await fill(p,{email:e});await send(p);r.push(!!await err(p,'email'))}return count(r,'invalid addresses rejected')});
t('TC-05',async p=>{const r=[];for(const q of['0','21','-1','1.5']){await fill(p,{qty:q});await send(p);r.push(!!await err(p,'qty'))}return count(r,'invalid quantities rejected')});
t('TC-06',async p=>{const r=[];for(const q of['1','20']){await fill(p,{qty:q});await send(p);r.push(!await err(p,'qty'))}return count(r,'boundary quantities accepted')});
t('TC-07',field('day','2026-12-19',false));
t('TC-08',async p=>{const r=[];for(const d of['2026-12-27','2026-12-28']){await fill(p,{day:d});await send(p);r.push((await err(p,'day')).includes('closed'))}return count(r,'closed days rejected')});
t('TC-09',field('day','2026-12-22',true));
t('TC-10',field('day','2026-12-22',false),{time:'2026-12-22T20:00:00',shot:'BUG-01'});
t('TC-11',field('day','2036-12-23',false),{shot:'BUG-02'});
t('TC-12',async p=>{await fill(p,{});const a=await p.textContent('#est');return[a.includes('$24'),`"${a}"`]});
t('TC-13',async p=>{const r=[],o=await p.$$eval('#item option',a=>a.slice(1).map(x=>[x.value,x.text.split('$')[1].replace(')','')]));for(const [v,c] of o){await p.selectOption('#item',v);r.push((await p.textContent('#est')).includes('$'+c+','))}return count(r,'items match their listed price')});
t('TC-14',async p=>{await fill(p,{qty:'25'});const a=await p.textContent('#est');return[!a.includes('Choose an item'),`"${a}"`]},{shot:'BUG-03'});
t('TC-15',async p=>{await fill(p,{});await send(p);const v=await p.inputValue('#name');await send(p);const again=!!await done(p);return[!v&&!again,v?`Fields stay filled ("${v}"); a second press ${again?'is accepted again':'is refused'}`:'Fields are cleared; a second press asks for the details again']},{shot:'BUG-04'});
t('TC-16',async p=>{await fill(p,{email:'x'});await send(p);await p.fill('#email','test@example.com');const e=await err(p,'email');return[!e,e?`Still shows "${e}"`:'Message disappears once the value is valid']});
t('TC-17',async p=>{const v=await p.$$eval('nav a',x=>x.filter(a=>a.offsetParent).map(a=>a.textContent));return[v.length===3,`Links visible: ${v.join(', ')}`]},{w:390,shot:'BUG-05'});
t('TC-18',async p=>{const r=[];for(const w of[360,768,1440]){await p.setViewportSize({width:w,height:800});r.push(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth))}return count(r,'widths without sideways scrolling')});
t('TC-19',async p=>count(await p.$$eval('a:not(.skip),button,input,select,textarea',a=>a.filter(x=>x.offsetParent).map(x=>x.getBoundingClientRect().height>=43.5)),'controls are at least 44 px high'),{w:390});
t('TC-20',async p=>{await p.keyboard.press('Tab');await p.keyboard.press('Enter');const n=[];for(let i=0;i<4;i++){await p.keyboard.press('Tab');n.push(await p.evaluate(()=>document.activeElement.id))}return[n.join()==='name,email,item,qty',`After "Skip to booking form", Tab goes to: ${n.join(', ')}`]});
t('TC-21',async p=>count(await p.$$eval('input,select,textarea',a=>a.map(x=>x.labels.length>0)),'fields have a label'));
t('TC-22',async p=>{const r=await p.evaluate(()=>{
  const c=document.createElement('canvas').getContext('2d',{willReadFrequently:true});
  const rgb=s=>{c.clearRect(0,0,1,1);c.fillStyle=s;c.fillRect(0,0,1,1);return[...c.getImageData(0,0,1,1).data]};
  const lum=a=>{const [r,g,b]=a.map(v=>(v/=255)<=.03928?v/12.92:((v+.055)/1.055)**2.4);return .2126*r+.7152*g+.0722*b},o=[];
  for(const e of document.querySelectorAll('h1,h2,h3,p,a,b,span,td,th,label,button,strong')){
    if(!e.offsetParent||e.closest('.skip')||![...e.childNodes].some(n=>n.nodeType===3&&n.data.trim()))continue;
    let n=e,bg=[0,0,0,0];while(n&&!bg[3]){bg=rgb(getComputedStyle(n).backgroundColor);n=n.parentElement}
    const f=lum(rgb(getComputedStyle(e).color)),b=lum(bg);o.push([(Math.max(f,b)+.05)/(Math.min(f,b)+.05),e.textContent.trim().slice(0,25)])}
  return o.sort((a,b)=>a[0]-b[0])});return[r[0][0]>=4.5,`Lowest text contrast ${r[0][0].toFixed(2)}:1 ("${r[0][1]}") across ${r.length} texts`]});
t('TC-23',async p=>{await fill(p,{name:'<img src=x onerror=window.hit=1>'});await p.fill('#notes','<script>window.hit=1</script>');await send(p);const h=await p.evaluate(()=>window.hit);return[!h&&!!await done(p),h?'Script ran':'Text accepted, no script ran']});
t('TC-24',async p=>{const r=[];for(const h of['prices','method','book']){await p.click(`nav a[href="#${h}"]`);await p.waitForTimeout(900);r.push(await p.evaluate(h=>{const y=document.getElementById(h).getBoundingClientRect().top;return y>-5&&y<200},h))}return count(r,'links reach their section')});

(async()=>{
  const b=await chromium.launch(),res={};
  for(const {id,fn,opt} of T){
    const runs=[];
    for(let i=0;i<2;i++){
      const c=await b.newContext({viewport:{width:opt.w||1280,height:800},timezoneId:'Asia/Ho_Chi_Minh',locale:'en-US'}),p=await c.newPage(),er=[];
      p.on('pageerror',e=>er.push(e.message));p.setDefaultTimeout(5000);
      await p.clock.setFixedTime(new Date((opt.time||'2026-12-22T10:00:00')+'+07:00'));await p.goto(url);
      let r;try{r=await fn(p)}catch(e){r=[false,'Check stopped: '+e.message.slice(0,150)]}
      if(er.length)r=[false,'Page error: '+er[0]];runs.push(r);
      if(shots&&opt.shot&&!i)await(opt.w?p.screenshot({path:`${shots}/${opt.shot}.png`,clip:{x:0,y:0,width:390,height:420}}):p.locator('#f').screenshot({path:`${shots}/${opt.shot}.png`}));
      await c.close()}
    res[id]={pass:runs[0][0],actual:runs[0][1],same:JSON.stringify(runs[0])===JSON.stringify(runs[1])}}
  fs.writeFileSync(out,JSON.stringify({browser:'Chromium '+b.version(),res},null,1));await b.close();
  console.log(file,Object.values(res).filter(x=>x.pass).length+'/'+T.length);
  for(const [k,v] of Object.entries(res))if(!v.pass||!v.same)console.log(k,v)})();
