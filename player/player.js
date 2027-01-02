// Two views onto one score. OM, OM_DEFAULTS, the audio engine and the seal are shared with the original player.
(()=>{
'use strict'
const host=document.getElementById('om-sounding')
const one=s=>host.querySelector(s), all=s=>Array.from(host.querySelectorAll(s))
const iso=s=>one('.op-'+s)
const STYLE={sng:['Sing','singing'],ydl:['Yodel','yodeling'],rap:['Rap','rapping'],tlk:['Talk','talking']}  // each note's style, as the om sings it
const tones=Object.keys(OM.types), names=tones.map(t=>({smad:'Adapt',grat:'Mind',nndl:'Body',meta:'Soul'})[t]), letters='AUMN', manners=OUT.map(s=>STYLE[s.voices[0]][0]), ways=['Straight','Scale','Key','Both']
const VOC={nrm:'plain',opr:'operatic',mdl:'modal',fls:'falsetto'}, kind=t=>OM.types[t].map(w=>VOC[w]), cap=s=>s[0].toUpperCase()+s.slice(1)
const media=matchMedia('(prefers-reduced-motion: reduce)')
const btn=(where,label)=>{
  const b=document.createElement('button')
  b.type='button'
  b.setAttribute('aria-label',label)
  where.append(b)
  return b
}
const plain=(par,txt,tag='span')=>{const item=document.createElement(tag);item.textContent=txt;par.append(item);return item}
// An OM's words, its type once in its ink, then a span a digit, so a note can light its digit in each level that holds it
function spell(par,lv,ink){
  const rs=[],t=lv[0].t
  lv.forEach((l,d)=>{const w=l.c.join(''),r=rs.at(-1);if(r&&r.w===w)r.n++;else rs.push({w,d,n:1})})
  plain(par,t,'b').style.color=ink[t]
  rs.forEach(r=>{
    par.append('.',document.createElement('wbr'))
    for(let k=0;k<4;k++){
      const g=plain(par,r.w[k])
      g.style.setProperty('--op-type',ink===DYE.night?voxInk(ink[t],VOX(k).v,true):ink[t])  // on paper the type's own ink, the palest shades too faint there
      Object.assign(g.dataset,{k,from:r.d,to:r.d+r.n})
    }
    if(r.n>1)par.append('x'+r.n)
  })
  return rs.length
}
const clamp=(x,lo=0,hi=1)=>Math.max(lo,Math.min(hi,x))
const turn=Math.PI*2
let levels=omRead(OMD),scope=-1,focus=0,duration=6,silent=false,mode='listen',expanded=false
let ns=[],times=[],curve=null,draft=[],active=null,frame=0,phase=-1,completed=false
const performing=()=>!!active
const quiet=()=>silent
const current=()=>levels[Math.max(0,scope)], selected=()=>scope<0?levels:[current()]
const uniform=get=>selected().every(l=>get(l)===get(current()))?get(current()):null
const pickedType=()=>levels[0].t  // an OM keeps to one type
const speak=text=>{iso('quiet').textContent=text}
const pressed=(btn,yes)=>btn.setAttribute('aria-pressed',yes?'true':'false')
const editor=()=>mode==='compose'
const locationOM=()=>{
  try{return omRead(decodeURIComponent(location.hash.slice(1)))}catch{return null}
}
const search=new URLSearchParams(location.search)
if(search.get('mode')==='compose')mode='compose'
const seconds=Number(search.get('seconds'))
if([3,6,11,12,24].includes(seconds))duration=seconds
silent=search.get('silent')==='1'
let trace=null
const inks=()=>DYE[dark()?'night':'day']
function dress(night){
  shade(night)
  iso('look').value=night?'dark':'light'
}
function remember(){
  const url=new URL(location.href)
  if(duration===OM_DEFAULTS.duration)url.searchParams.delete('seconds')
  else url.searchParams.set('seconds',duration)
  if(silent)url.searchParams.set('silent','1')
  else url.searchParams.delete('silent')
  if(editor())url.searchParams.set('mode','compose')
  else url.searchParams.delete('mode')
  url.hash=omSpell(levels)
  if(location.href!==url.href)history.replaceState(null,'',url)
}
function replaceLevels(lv){
  levels=lv
  focus=0
  scope=new Set(lv.map(l=>l.t+l.c)).size>1?0:-1
}
function openOM(lv,play=false){
  if(!lv)return
  halt()
  revise(()=>replaceLevels(lv))
  if(play)toggle()
}
function revise(action){
  if(walking)release()
  const before={om:omSpell(levels),scope,focus}
  action()
  if(before.om!==omSpell(levels)){
    halt()
    draft.push(before)
    if(draft.length>36)draft.shift()
    completed=false
    speak(omSpell(levels))
  }
  refresh();remember()
}
iso('undo').onclick=()=>{
  if(!draft.length)return
  halt()
  const prev=draft.pop()
  levels=omRead(prev.om);scope=prev.scope;focus=prev.focus;completed=false
  refresh();remember()
}
function rebuild(){
  ns=omNotes(levels.map(l=>({type:l.t,picks:omPicks(l.c)})))
  const weight=ns.reduce((x,m)=>x+(m.len??1),0)
  let c=0
  times=[0,...ns.map(m=>(c+=m.len??1)/weight)]
  const bend=bendLine(ns)
  curve=f=>{let i=0;while(i<ns.length-1&&f>=times[i+1])i++
    return bend(i-.5+clamp((f-times[i])/(times[i+1]-times[i]),0,.999999))}
}
// The recorded/synthesized vowels, mixed by the original engine in a native
// Web Audio context. Only the optional synthesizer needs the Tone.js download.
let ctx,master,room,toneReady,session=null,serial=0
function voiceStart(){
  if(!ctx){
    ctx=new (window.AudioContext||window.webkitAudioContext)()
    master=ctx.createGain()
    master.connect(ctx.destination)
    room=voiceRoom(ctx)
    const wet=ctx.createGain()
    wet.gain.value=VOICE.room.wet
    room.connect(wet);wet.connect(master)
    volume()
  }
  return ctx.resume()
}
function volume(){
  const gain=Number(iso('vol').value)
  if(master)master.gain.setTargetAtTime(10**((gain+VOICE.db)/20),ctx.currentTime,.015)
  if(window.Tone)Tone.getDestination().volume.value=gain-OM_DEFAULTS.defaultVolume
}
function loadSynth(){
  if(!toneReady){
    toneReady=new Promise((resolve,reject)=>{
      const script=document.createElement('script')
      script.src='https://cdnjs.cloudflare.com/ajax/libs/tone/14.8.49/Tone.js'
      script.onload=()=>window.Tone?resolve():script.onerror()
      script.onerror=()=>{toneReady=null;script.remove();reject(Error('Unable to load Tone.js'))}
      document.head.append(script)
    })
  }
  return toneReady
}
function synthStart(){
  return window.Tone ? Tone.start() : loadSynth().then(()=>Tone.start())
}
function release(){
  serial++
  if(walking){cancelAnimationFrame(guideFrame);walking=null;drawWalk()}
  const old=session
  if(!old)return
  session=null
  if(old.out){
    const at=ctx.currentTime
    old.out.gain.setTargetAtTime(0,at,.016)
    for(const {src} of old.nodes){try{src.stop(at+.1)}catch{}}
    setTimeout(()=>old.out.disconnect(),140)
  }
  old.synth.forEach(s=>{try{s?.dispose()}catch{/* Already released by the engine. */}})
}
function halt(){
  release()
  cancelAnimationFrame(frame);frame=0
  const was=active||trace!=null||completed
  active=null;phase=-1;trace=null;completed=false
  if(was){displayPlay();paint();speak('Stopped')}
}
function warn(text){
  iso('message').textContent=text
  iso('message').hidden=false
}
async function sound(note=null,guide=null){
  release()
  const token=serial, notes=note?[note]:ns, seconds=guide?.length??(note ? .55 : duration)
  let buffers
  try{
    if(iso('voice').value==='voice'){
      try{
        await voiceStart()
        if(serial!==token)return
        buffers=await voices(notes,'voice',ctx)
      }catch(err){
        if(serial!==token)return
        warn('The voice is unavailable. Using the synth for this OM.')
      }
    }
    if(!buffers)await synthStart()
    if(serial!==token)return
    const cx=buffers?ctx:Tone.getContext().rawContext
    const t=session={start:cx.currentTime+(note ? .025 : .1),now:()=>cx.currentTime-(cx.outputLatency||0),nodes:[],synth:[]}
    if(buffers){
      t.out=ctx.createGain()
      t.out.connect(master)
      if(iso('room').value==='room')t.out.connect(room)
      const bend=guide?u=>note.trj+guide.pitch((u+.5)*seconds)/OM.tune:note?()=>note.trj:undefined
      t.nodes=scheduleVoice(ctx,t.out,null,buffers,seconds,t.start,bend)
    }else{
      volume()
      if(guide)guide.steps.forEach(step=>{
        const f=note.frequency*2**(step.pitch/12)
        t.synth.push(playNoteScheduled({...note,startFrequency:f,endFrequency:f},step.seconds,t.start+step.time,12))
      })
      else notes.forEach((m,i)=>{
        if(!m.silent)t.synth.push(playNoteScheduled(m,note?seconds:(times[i+1]-times[i])*seconds,t.start+(note?0:times[i]*seconds),12))
      })
    }
    if(guide)follow(guide,t)
    if(note)setTimeout(()=>{if(t===session)release()},(seconds+.56)*1000)
    return t
  }catch(err){
    if(serial!==token)return
    halt()
    warn('Sound couldn’t start. Try again or choose Silent to follow the seal.')
  }
}
function hear(k,d){
  if(active)return
  const note=ns[k*levels.length+Math.max(0,d)]
  if(quiet()||!note||note.silent){release();return}
  sound(note)
}
async function toggle(){
  if(active){halt();return}
  halt()
  iso('message').hidden=true
  const time={value:0,now:()=>performance.now()/1000}
  active=time
  displayPlay()
  if(!quiet()){
    const t=await sound()
    if(active!==time||!t)return
    time.start=t.start
    time.now=t.now
  }else time.start=time.now()
  advance()
}
function advance(){
  if(!active)return
  active.value=clamp((active.now()-active.start)/duration)
  const k=Math.floor(active.value*8)
  if(k===8){
    release()
    active=null;phase=-1;completed=true
    displayPlay();paint();speak('One OM complete')
    return
  }
  if(k!==phase){phase=k;displayPlay()}
  paint()
  frame=requestAnimationFrame(advance)
}
function displayPlay(){
  const run=performing()
  const part=phase<0?'':phase<3?letters[phase]:phase===3?'Silence':'Return'
  const label=run?'Stop':completed?'Play again':quiet()?'Follow OM':'Play one OM'
  host.classList.toggle('op-running',run)
  iso('surface').setAttribute('aria-label',editor()?'Choose a petal or play from the centre':label)
  iso('play').setAttribute('aria-label',label)
  iso('verb').textContent=label
  iso('style').textContent=run&&part?part:quiet()?'Silent':'Voiced'
  iso('sound').disabled=run
  iso('dur').textContent=duration+' sec'
  if(run) speak(quiet()?'Silent OM. '+part:part||'Playing')
  const at=phase<0?editor()?focus:-1:phase<4?phase:7-phase
  all('.op-quarter').forEach((q,j)=>q.classList.toggle('op-current',j===at))
  all('.op-words [data-k]').forEach(g=>g.classList.toggle('op-current',+g.dataset.k===at&&(phase>=0||scope<0||scope>=+g.dataset.from&&scope<+g.dataset.to)))
}
iso('play').onclick=toggle
iso('sound').onchange=e=>{halt();silent=e.target.value==='silent';completed=false;refresh();remember()}
iso('time').onchange=e=>{halt();duration=Number(e.target.value);completed=false;refresh();remember()}
all('[data-mode]').forEach(b=>b.onclick=()=>{
  if(mode===b.dataset.mode)return
  if(trace!=null||(completed&&silent))halt()
  if(walking)release()
  mode=b.dataset.mode;refresh();remember()
})
// A type is a quality and a register: the one the types pair by over its pair, the other under its name (the quality since the
// canonical order, smad grat nndl meta, Eugene 1-1; the register before). It sets every level.
const pairBy=+(OM.types[tones[0]][0]!==OM.types[tones[1]][0])
for(let i=0;i<tones.length;){
  const r=OM.types[tones[i]][pairBy];let n=0
  while(i<tones.length&&OM.types[tones[i]][pairBy]===r)i++,n++
  const p=plain(iso('families'),cap(VOC[r]));p.className='op-pair';p.setAttribute('aria-hidden','true');p.style.gridColumn='span '+n
}
const familyButtons=tones.map((t,i)=>{
  const w=kind(t),g=w[pairBy],u=w[1-pairBy]
  const b=btn(iso('families'),names[i]+', '+g+', '+u+' · '+t)
  plain(b,names[i])
  plain(b,cap(u),'em')
  plain(b,t,'small')
  b.style.setProperty('--op-ochre',mix(DYE.day[t],'#291e11',.28))
  b.onclick=()=>revise(()=>{for(const l of levels)l.t=t})
  return b
})
all('[data-step]').forEach(b=>b.onclick=()=>revise(()=>{
  if(b.dataset.step==='1'&&levels.length<8){
    const l=levels.at(-1)
    levels.push({t:l.t,c:l.c.slice()})
    if(scope>=0)scope=levels.length-1
  }else if(b.dataset.step==='-1'&&levels.length>1){
    levels.pop()
    scope=Math.min(scope,levels.length-1)
  }
}))
iso('scope').onchange=e=>{scope=Number(e.target.value);refresh();remember()}
iso('vibrato').onchange=e=>{
  revise(()=>selected().forEach(l=>l.c[focus]=(l.c[focus]&6)+Number(e.target.checked)))
  const path=uniform(l=>l.c[focus]>>1)
  if(path!=null)demonstrate(path)
  else hear(focus,scope)
}
iso('open').onclick=()=>{
  expanded=!expanded;refresh()
  if(expanded)one('#op-full').scrollIntoView({block:'nearest',behavior:media.matches?'auto':'smooth'})
}
const noteButtons=Array.from(letters,(l,i)=>{
  const b=btn(iso('notes'),l+' · '+manners[i]+(i===3?', silent':''))
  plain(b,l);plain(b,i===3?'Silent':manners[i],'small')
  b.onclick=()=>selectNote(i,scope)
  return b
})
// Each demonstration follows the essay's tempo. Only a single construction key
// uses these slowed steps. The OM itself is still one unmodified engine score.
let guideFrame=0,walking=null
const byWeight=[0,2,1,3]  // straight, key, scale, both, lightest to heaviest: the lower it sits, the heavier
function climbGuide(way){
  let length=0
  const steps=omClimb(way).map(([pitch,seconds,key])=>{
    const step={time:length,pitch,seconds,key}
    length+=seconds
    return step
  })
  function position(t){
    const i=Math.max(0,steps.findLastIndex(s=>s.time<=t)),s=steps[i]
    return [i,clamp((t-s.time)/(s.key?.05:.016))]
  }
  return {way,steps,length,position,pitch(t){
    const [i,q]=position(t),prev=steps[Math.max(0,i-1)].pitch
    return prev+(steps[i].pitch-prev)*q
  }}
}
function demonstrate(i){
  if(active)return
  const note=ns[focus*levels.length+Math.max(0,scope)]
  const guide=climbGuide(i)
  if(quiet()||note.silent){
    release()
    if(!media.matches)follow(guide,{start:performance.now()/1000,now:()=>performance.now()/1000})
  }else sound(note,guide)
}
function follow(guide,clock){
  walking={guide,clock}
  const update=()=>{
    if(!walking)return
    if(clock.now()-clock.start>=guide.length+.24)walking=null
    drawWalk()
    if(walking)guideFrame=requestAnimationFrame(update)
  }
  update()
}
function drawWalk(){
  if(!editor())return
  const [g,w,h]=surface(iso('walk'))
  if(!w)return
  const ink=DYE.day[current().t],selectedWay=uniform(l=>l.c[focus]>>1)
  const y=p=>10-(h-20)*p/24
  for(const semis of [0,-12,-24]){
    g.strokeStyle=semis?'#c9bba690':rgba(ink,.52);g.lineWidth=.75
    g.beginPath();g.moveTo(0,y(semis));g.lineTo(w,y(semis));g.stroke()
  }
  byWeight.forEach((i,place)=>{
    const p=walking?.guide.way===i?walking:null,guide=p?.guide||climbGuide(i)
    const steps=guide.steps,last=steps.length-1
    const x=j=>(place+(last?.13+.74*j/last:.5))*w/4
    const now=p?p.clock.now()-p.clock.start:0
    const [at,q]=guide.position(now)
    const tint=i===selectedWay?ink:'#514236'
    const line=(end,c,thickness)=>{
      g.strokeStyle=c;g.lineWidth=thickness;g.lineJoin='round';g.lineCap='round'
      g.beginPath();g.moveTo(x(0),y(steps[0].pitch))
      for(let j=1;j<=end;j++){
        const m=(x(j-1)+x(j))/2,v=y(steps[j].pitch)
        if(steps[j-1].key){g.lineTo(m,y(steps[j-1].pitch));g.lineTo(m,v);g.lineTo(x(j),v)}
        else g.quadraticCurveTo(m,v-5,x(j),v)
      }
      g.stroke()
    }
    // the floor under the voice is the key: it comes up with a climb of its own, and stays level under the scale
    const top=steps.findIndex(s=>!s.key),from=x(0)-w*(last?.012:.07),to=x(last)+w*(last?.02:.045),floor=()=>{
      g.beginPath();g.moveTo(from,y(steps[0].pitch))
      for(let j=1;j<=top;j++){const m=(x(j-1)+x(j))/2;g.lineTo(m,y(steps[j-1].pitch));g.lineTo(m,y(steps[j].pitch))}
      g.lineTo(to,y(steps[top].pitch))
    }
    g.save();floor();g.lineTo(to+40,y(steps[top].pitch));g.lineTo(to+40,h+60);g.lineTo(from-40,h+60);g.lineTo(from-40,y(steps[0].pitch));g.closePath();g.clip()
    const S=g.getTransform().a  // only the shadow of a broad line, its ends soft
    g.shadowColor=rgba(tint,.62);g.shadowBlur=23*S;g.shadowOffsetX=5000*S;g.lineWidth=17;g.lineJoin='round';g.strokeStyle='#000';g.translate(-5000,0);floor();g.stroke()
    g.restore()
    if(i%2){g.strokeStyle=rgba(tint,p?.3:.77);g.lineWidth=1.2;g.beginPath();g.moveTo(x(top),y(-12));g.lineTo(to,y(-12));g.stroke()}
    line(last,rgba(tint,p?.3:.77),1.2)
    for(let j=top;j<last;j++)bead(g,x(j),y(steps[j].pitch),1.6,tint)
    bead(g,x(last),y(0),3.4,tint)
    if(p){
      line(media.matches?last:at,ink,1.9)
      const j=Math.max(0,at-1)
      const dx=media.matches?x(last):x(j)+(x(at)-x(j))*q,dy=media.matches?y(0):y(guide.pitch(now))
      bead(g,dx,dy,5.3,ink,6);bead(g,dx,dy,2.7,'#ffebba')
    }
  })
}
const pathButtons=Array.from({length:8},(_,j)=>{
  const i=byWeight[j%4],vib=j>=4
  const b=btn(iso('ways'),ways[i]+(vib?' with vibrato':', steady'))
  const cv=plain(b,'','canvas')
  cv.setAttribute('aria-hidden','true')
  if(!vib)plain(b,ways[i])
  b.onclick=()=>{
    halt()
    revise(()=>selected().forEach(l=>l.c[focus]=2*i+Number(vib)))
    demonstrate(i)
  }
  return b
})
function selectNote(k,d){
  if(trace!=null||(completed&&silent))halt()
  focus=k;scope=d
  refresh();remember();hear(k,d)
  speak((d<0?'All levels':'Level '+(d+1))+', '+letters[k]+(k===3?', silent':''))
}
iso('surface').onclick=e=>{
  if(!editor()||!e.detail||active)return toggle()
  const r=iso('seal').getBoundingClientRect()
  const X=e.clientX-r.left-r.width/2,Y=e.clientY-r.top-r.width/2
  if(Math.hypot(X,Y)<19)return toggle()
  const cross=(a,b)=>a[0]*b[1]-a[1]*b[0]
  for(let d=0;d<levels.length;d++)for(let k=0;k<4;k++){
    const [c,a,b]=corner(0,0,sealSide(r.width),k,d)
    const u=[a[0]-c[0],a[1]-c[1]],v=[b[0]-c[0],b[1]-c[1]],p=[X-c[0],Y-c[1]]
    const x=cross(p,v)/cross(u,v),y=cross(u,p)/cross(u,v)
    if(x>=0&&y>=0&&x+y<=1.00001)return selectNote(k,d)
  }
  toggle()
}
function diagram(){
  const box=iso('matrix')
  const key=levels.length
  if(box.dataset.rows!=key){
    box.replaceChildren()
    box.dataset.rows=key
    for(const letter of ['Level','+A','−U','−M','+N'])plain(box,letter)
    levels.forEach((l,j)=>{
      const label=btn(box,'Edit level '+(j+1))
      label.onclick=()=>selectNote(focus,j)
      label.className+=' op-row'
      for(let i=0;i<4;i++){
        const b=btn(box,'Level '+(j+1)+' '+letters[i])
        b.className+=' op-cell'
        plain(b,'','canvas').setAttribute('aria-hidden','true')
        b.onclick=()=>selectNote(i,j)
      }
    })
  }
  all('.op-row').forEach((b,d)=>{b.textContent=(d+1)+' '+levels[d].t;pressed(b,scope===d)})
  all('.op-cell').forEach((b,i)=>{
    const d=Math.floor(i/4),k=i%4,l=levels[d],digit=l.c[k]
    b.setAttribute('aria-label','Level '+(d+1)+', '+letters[k]+', '+ways[digit>>1]+(digit&1?' with vibrato':''))
    pressed(b,focus===k&&(scope===d||scope===-1))
    glyph(b.firstChild,l.t,digit,k)
  })
  const note=ns[focus*levels.length+Math.max(0,scope)]
  iso('exact').textContent=scope<0&&uniform(l=>l.t+l.c[focus])==null?'Different paths across levels':note.words+' · '+(note.silent||quiet()?'silent':note.frequency.toFixed(2)+' Hz')
  one('.op-address output').textContent=omSpell(levels)
}
function refresh(){
  rebuild()
  host.classList.toggle('op-compose',editor())
  all('[data-mode]').forEach(b=>pressed(b,mode===b.dataset.mode))
  iso('edit').hidden=!editor()
  const labels=['+A','−U','−M','+N',editor()?'return':'breathe in']  // the yin-yang order's signs, in Listen too (Eugene 1-2)
  all('.op-score-leg>span').forEach((el,j)=>{el.textContent=labels[j];if(j<4)voxColor(el,j)})
  noteButtons.forEach((b,i)=>voxColor(b.firstChild,i,false))  // on the paper's side whatever the seal's
  if(!editor())one('.op-score-leg>span:last-child').prepend(Object.assign(document.createElement('span'),{className:'op-turn',textContent:'turn inside out, '}))
  one('#op-full').hidden=!(editor()&&expanded)
  iso('time').value=duration
  iso('sound').value=quiet()?'silent':'sung'
  iso('message').hidden=true
  dress(LOOK[Number(silent)])
  saveLabel()
  const box=iso('words')
  box.replaceChildren()
  box.classList.toggle('op-long',spell(box,levels,inks())>1)
  displayPlay()
  if(editor()){
    const ty=pickedType()
    familyButtons.forEach((b,i)=>pressed(b,tones[i]===ty))
    const field=iso('scope')
    if(field.options.length!==levels.length+1){
      field.replaceChildren(new Option('All levels','-1'),...levels.map((_,i)=>new Option('Level '+(i+1),i)))
    }
    field.value=scope
    one('.op-target span').textContent=field.selectedOptions[0].textContent
    all('[data-step]').forEach(b=>b.disabled=b.dataset.step==='1'?levels.length===8:levels.length===1)
    one('#op-layers').textContent=levels.length
    noteButtons.forEach((b,i)=>pressed(b,i===focus))
    const way=uniform(l=>l.c[focus]>>1),vib=uniform(l=>l.c[focus]&1)
    iso('way-label').textContent=focus===3?'N · silent '+STYLE[OUT[3].voices[0]][1]:'Path of '+letters[focus]
    iso('vibrato').checked=vib===1;iso('vibrato').indeterminate=vib==null
    pathButtons.forEach((b,j)=>{
      const i=byWeight[j%4],digit=i*2+Number(j>=4)
      pressed(b,i===way&&vib===Number(j>=4))
      glyph(b.firstChild,ty,digit,focus)
    })
    drawWalk()
    iso('undo').disabled=!draft.length
    iso('open').setAttribute('aria-expanded',String(expanded))
    one('.op-open span').textContent=expanded?'−':'+'
    if(expanded)diagram()
  }
  paint()
}
function surface(cv){
  const dpr=Math.min(Math.max(2,devicePixelRatio||1),3),w=cv.clientWidth,h=cv.clientHeight,W=Math.round(w*dpr),H=Math.round(h*dpr)
  if(W!==cv.width||H!==cv.height){cv.width=W;cv.height=H}
  const g=cv.getContext('2d')
  g.setTransform(dpr,0,0,dpr,0,0)
  g.clearRect(0,0,w,h)
  return [g,w,h,dpr]
}
function glyph(cv,t,c,k){
  const [g,w,h]=surface(cv)
  if(w<1)return
  petal(g,[w/2,h-w/2],[0,h],[w,h],c,t,{night:false,gap:0,...(k==null?{}:VOX(k))})
}
// A note's letter in its voice's shade, open if it's held back; on paper edged in the darkest shade, so the palest still reads
function voxColor(el,k,night=dark()){
  const vx=VOX(k),ink=DYE[night?'night':'day'][levels[0].t],c=voxInk(ink,vx.v,night)
  el.style.color=vx.hush?'transparent':c
  el.style.webkitTextStroke=vx.hush?'.75px '+c:night?'':'.6px '+voxInk(ink,3,false)
}
const rng=seed=>()=>((seed=Math.imul(seed,1664525)+1013904223>>>0)/4294967296)
function texture(){
  const cv=document.createElement('canvas'),n=180
  cv.width=cv.height=n
  const g=cv.getContext('2d'),im=g.createImageData(n,n),random=rng(27)
  for(let i=0;i<n*n;i++){
    const q=random()<.52?255:0
    im.data.set([q,q,q,Math.floor(44*random())],4*i)
  }
  g.putImageData(im,0,0);host.style.setProperty('--op-grain','url('+cv.toDataURL()+')')
}
function circle(g,x,y,r,color,thick=1,a=0,b=turn){
  g.beginPath();g.arc(x,y,r,a,b);g.lineWidth=thick;g.strokeStyle=color;g.stroke()
}
function bead(g,x,y,r,color,bloom=0){
  g.save();g.fillStyle=color
  if(bloom){g.shadowColor=color;g.shadowBlur=bloom*2}
  g.beginPath();g.arc(x,y,r,0,turn);g.fill();g.restore()
}
function glowAt(g,x,y,r,stops){
  const f=g.createRadialGradient(x,y,0,x,y,r)
  for(const [n,c] of stops)f.addColorStop(n,c)
  g.fillStyle=f;g.fillRect(x-r,y-r,r*2,r*2)
}
let brass='#eac084',sun='#ffd79a',ivory='#fff6de'
const etching=document.createElement('canvas')
let cacheKey=''
function plate(w,ratio,ink){
  brass=dark()?'#eac084':'#996437'
  sun=dark()?'#ffd79a':'#c4762b'
  ivory=dark()?'#fff6de':'#7c2e1c'
  const key=[w,ratio,ink,levels.length].join('-')
  if(cacheKey===key)return
  cacheKey=key
  etching.width=etching.height=Math.round(w*ratio)
  const g=etching.getContext('2d'),m=w/2,random=rng(722)
  g.setTransform(ratio,0,0,ratio,m*ratio,m*ratio)
  glowAt(g,0,0,m,[[0,rgba(ink,.2)],[.43,rgba(ink,.066)],[.82,rgba(ink,.015)],[1,rgba(ink,0)]])
  const ray=(radius,a)=>[radius*w*Math.cos(a),radius*w*Math.sin(a)]
  const segment=(a,b,col,wd)=>{
    g.beginPath();g.moveTo(...a);g.lineTo(...b);g.strokeStyle=col;g.lineWidth=wd;g.stroke()
  }
  for(const [r,light,s] of [[.471,.27,.5],[.462,.58,.55],[.44,.41,.5],[.429,.19,.5],[.31,.29,.4],[.22,.22,.5],[.155,.29,.45],[.11,.32,.4]]){
    circle(g,0,0,r*w,rgba(brass,light),s)
  }
  for(let i=0;i<8;i++){
    const a=turn*i/8
    segment(ray(.036,a),ray(.443,a),rgba(brass,.21),.5)
    const p=ray(.22,a)
    circle(g,...p,.22*w,rgba(brass,.14),.52)
    circle(g,...p,.219*w,rgba(ivory,.11),.37,a+1.6,a+3.9)
    if(i%2){
      const [x,y]=ray(.433,a)
      g.save();g.translate(x,y);g.rotate(a+Math.PI/4)
      g.strokeStyle=rgba(brass,.67);g.lineWidth=.8;g.strokeRect(-1.75,-1.75,3.5,3.5);g.restore()
    }
  }
  // Each outward note is met again in reverse. A mark sits at its exact onset.
  for(let i=0;i<ns.length/2;i++){
    const a=ringAngle(times[i]), sung=!ns[i].silent
    const d=i%levels.length
    const out=.485-d*.0021
    segment(ray(.452,a),ray(out,a),rgba(sung?sun:brass,sung?.92:.43),d<3?1.16:.88)
    bead(g,...ray(out,a),d<3?1.46:.72,rgba(sung?ivory:brass,sung?.95:.45))
  }
  for(let i=0;i<1650;i++){
    const r=Math.sqrt(random())*.479,a=random()*turn
    const light=random()**5
    bead(g,...ray(r,a),.19+light*.47,rgba(i%3===0?ink:brass,(.07+light*.42)*(r>.44?.4:1)))
  }
  for(let i=0;i<384;i++){
    const a=turn*i/384
    bead(g,...ray(.322,a),.43,rgba(brass,.34))
  }
}
// Start at nine. The first half draws clockwise, the other half retraces it.
const ringAngle=t=>Math.PI+turn*2*Math.min(t,1-t)
const sealSide=w=>Math.max(w*.69,Math.min(w*.896,412))
function drawMandala(){
  const [g,w,h,r]=surface(iso('seal'))
  if(w<1)return
  const m=w/2,t=active?.value??trace??(completed&&silent?1:-1),n=levels.length,ink=inks()[levels[0].t]
  plate(w,r,ink)
  g.drawImage(etching,0,0,w,w)
  const S=sealSide(w)
  const power=(ix,until)=>t<times[ix]?0:t<times[ix+1]?1:Math.exp((times[ix+1]-t)*until)
  for(let d=0;d<n;d++){
    const level=levels[d]
    for(let k=0;k<4;k++){
      const a=k*n+d,b=(8-k)*n-1-d
      if(t>=0&&t<times[a])continue
      const lit=t<0?0:completed&&silent ? .21 : Math.max(power(a,27),power(b,27)*.76)
      const hot=t<0&&editor()&&focus===k&&(scope===-1||scope===d)
      const c=level.c[k],chosen=corner(m,m,S,k,d),vx=VOX(k)
      const glow=hot?.73:clamp(lit+.08)
      const flip=t>=times[b],progress=clamp((t-times[b])/(times[b+1]-times[b]))
      const opening=t<0?1:clamp((t-times[a])/Math.min(.23/duration,.7*(times[a+1]-times[a])))
      const amount=media.matches?1:flip?.2+.8*Math.abs(Math.cos(progress*Math.PI)):Math.sin(opening*Math.PI/2)
      const digit=flip&&progress>.5?c^3:c
      const ph=media.matches||!active?0:clamp((t-times[flip?b:a])/(times[(flip?b:a)+1]-times[flip?b:a]))*Math.ceil(duration*VOICE.vbr.hz*(times[a+1]-times[a]))
      g.save()
      g.globalAlpha=completed&&silent?1:t>=0?(t>=times[b+1]?.44:1):editor()&&!hot&&scope>=0&&scope!==d ? .55 : 1
      petal(g,...chosen,digit,level.t,{night:dark(),open:amount,lit:glow,gap:w*.0021,ph,...vx})
      if(lit>.1||hot){
        g.globalAlpha=hot?.95:.8*lit
        g.shadowColor=hot?sun:voxInk(inks()[level.t],vx.v,dark());g.shadowBlur=10
        petal(g,...chosen,digit,level.t,{night:dark(),open:amount,lit:glow,gap:w*.0021,ph,...vx})
      }
      g.restore()
    }
  }
  if(t>=0){
    const a=ringAngle(t),R=w*.462,x=m+R*Math.cos(a),y=m+R*Math.sin(a)
    if(t>0&&t<1){
      circle(g,m,m,R,rgba(dark()?'#241912':'#fff7ef',.6),3,Math.PI,a)
      circle(g,m,m,R,rgba(t<.375?sun:ivory,.98),1.45,Math.PI,a)
    }
    bead(g,x,y,5.3,dark()?'#674327':'#ffebbf',12)
    bead(g,x,y,3.35,ivory,9)
  }
  const intensity=t<0||media.matches?1:.45+.58*Math.sin(Math.PI*t*1.5+.9)**2
  glowAt(g,m,m,w*.117,[[0,rgba(ivory,.37*intensity)],[.42,rgba(ink,.14*intensity)],[1,rgba(ink,0)]])
  const radius=clamp(w*.016,3.7,6.3)
  circle(g,m,m,w*.028,rgba(brass,.68),.72)
  bead(g,m,m,radius*intensity,t>.375?ivory:sun,8)
  bead(g,m,m,radius*.65*intensity,ivory)
}
function drawCurve(){
  const [g,w,h]=surface(line)
  if(!w)return
  const night=dark(),D=inks(),fg=night?'#ffdfaa':'#6f341f',home=night?'#d6af76':'#a65836'
  const place=active?.value??trace
  const at=s=>[6+s*(w-12),h*.5-curve(s)*h*.517]
  g.beginPath();g.moveTo(0,h/2);g.lineTo(w,h/2);g.strokeStyle=rgba(home,night?.39:.44);g.lineWidth=.75;g.stroke()
  const draw=(a,b,color,width)=>{
    g.beginPath()
    for(let i=0;i<=160;i++)g.lineTo(...at(a+(b-a)*i/160))
    g.lineWidth=width;g.strokeStyle=color;g.stroke()
  }
  g.lineCap='round'
  if(!editor()){
    // The light gathers along the sounded side of the same horizon as the essay.
    const [x,y]=at(5/16)
    glowAt(g,x,y,h*.74,[[0,rgba(sun,night?.126:.16)],[.58,rgba(sun,.035)],[1,rgba(sun,0)]])
  }else{
    ns.forEach((note,i)=>{
      const k=letters.indexOf(note.section),d=note.d||0,c=levels[d].c[k],b=note.back
      const [x]=at(times[i]),[x1]=at(times[i+1]),s=(times[i]+times[i+1])/2
      const [mx,my]=at(s),r=Math.min((x1-x)*.49,11,b?h-my:my)
      if(r<.75)return
      g.save();g.translate(mx,my)
      const rot=Math.atan2(at(s+.0007)[1]-at(s-.0007)[1],(w-12)*.0014)
      g.rotate(rot)
      g.globalAlpha=note.silent?.66:1
      const a=[-r,0],z=[r,0]
      petal(g,[0,b?r:-r],b?z:a,b?a:z,b?c^3:c,note.type,{night,gap:0,lit:night?.4:0,...VOX(k)})
      g.restore()
    })
  }
  draw(0,3/8,rgba(fg,.92),1.45)
  g.setLineDash([.48,4.16])
  draw(3/8,1,rgba(fg,night?.87:.8),1.54)
  g.setLineDash([])
  if(place!=null){
    g.save()
    if(night){g.shadowColor='#ffc688';g.shadowBlur=9}
    draw(0,Math.min(place,.375),ivory,1.88)
    if(place>.375){g.setLineDash([.48,4.16]);draw(.375,place,ivory,2.04)}
    g.restore()
  }
  for(let j=0;j<8;j++){
    const [x,y]=at((j+.5)/8)
    if(j<3)bead(g,x,y,2.55,ivory,night?4:0)
    else {bead(g,x,y,2.68,night?'#221c1c':'#faf5e9');circle(g,x,y,2.34,fg,1.02)}
  }
  if(place!=null){
    const [x,y]=at(place)
    glowAt(g,x,y,20,[[0,rgba(sun,.67)],[1,rgba(sun,0)]])
    bead(g,x,y,5,D[levels[0].t],9)
    bead(g,x,y,3.4,ivory)
  }
  const percent=String(Math.round((place??0)*100))
  if(line.getAttribute('aria-valuenow')!==percent)line.setAttribute('aria-valuenow',percent)
}

function paint(){
  if(!ns.length)return
  drawMandala()
  drawCurve()
}
// The library keeps the same local entry format as the original player.
function collection(){
  let list
  try{list=JSON.parse(localStorage.getItem('oms')||'[]')}catch{return null}
  return Array.isArray(list)?list:null
}
const words=w=>{const lv=typeof w==='string'&&omRead(w);return lv?omSpell(lv):null}  // as written now, whenever it was saved
const saved=()=>(collection()||[]).flatMap(o=>words(o?.om)?[{...o,om:words(o.om)}]:[])
const myEntry=()=>saved().find(o=>o.om===omSpell(levels))
function show(dialog){
  dialog.showModal()
  dialog.scrollTop=0
}
all('dialog').forEach(box=>{
  box.querySelector('.op-close').onclick=()=>box.close()
  box.onclick=e=>{
    const b=box.getBoundingClientRect()
    if(e.target===box&&(e.clientX<b.left||e.clientX>b.right||e.clientY<b.top||e.clientY>b.bottom))box.close()
  }
})
function saveLabel(){
  iso('save').textContent=myEntry()?'Edit notes':'Name & save'
}
iso('save').onclick=()=>{
  const o=myEntry()
  iso('error').hidden=true
  iso('spelling').textContent=omSpell(levels)
  iso('name').value=o?.name||''
  iso('note').value=o?.note||''
  iso('remove').hidden=!o
  iso('remove').textContent='Remove'
  iso('store').textContent=o?'Save changes':'Save to library'
  show(iso('notebook'))
}
function write(remove){
  const om=omSpell(levels),o=myEntry()
  const name=iso('name').value.trim(),note=iso('note').value.trim()
  if(!remove&&!name&&!note){iso('name').focus();return}
  const data=collection()
  if(data==null){
    iso('error').textContent='Your library could not be read. Existing entries have been left untouched.'
    iso('error').hidden=false;return
  }
  const next=data.filter(x=>words(x?.om)!==om)
  if(!remove)next.push({...o,om,name,note,on:o?.on||new Date().toLocaleDateString('en-CA')})
  try{localStorage.oms=JSON.stringify(next)}catch{
    iso('error').textContent='The browser could not store your OM. Copy its link to keep it.'
    iso('error').hidden=false;return
  }
  iso('notebook').close()
  saveLabel()
  speak(remove?'Removed from your library':'Saved to your library')
}
iso('write').onsubmit=e=>{e.preventDefault();write(false)}
iso('remove').onclick=e=>{
  if(e.target.textContent==='Remove')e.target.textContent='Confirm removal'
  else write(true)
}
async function copy(b,content){
  try{
    await navigator.clipboard.writeText(content)
    b.dataset.original||=b.textContent
    b.textContent='Copied'
    clearTimeout(b.timer)
    b.timer=setTimeout(()=>b.textContent=b.dataset.original,1400)
  }catch{
    const area=one('.op-clipboard textarea')
    area.value=content;show(iso('clipboard'));area.select()
  }
}
iso('copy').onclick=e=>{remember();copy(e.currentTarget,location.href)}
iso('export').onclick=e=>copy(e.currentTarget,saved().map(o=>JSON.stringify(o)).join('\n'))
function choose(lv,play){
  iso('library').close()
  openOM(lv,play)
}
function card(list,o,name,note,voc,how){
  const b=btn(list,'Play '+(name||o.om)+(voc?', '+voc:'')+(how?', '+how.toLowerCase():'')+(note?', '+note:'')+(name?', '+o.om:''))
  b.className='op-card'
  b.onclick=()=>choose(omRead(o.om),true)
  const cv=plain(b,'','canvas')
  cv.setAttribute('aria-hidden','true')
  const label=plain(b,name||'Untitled')
  if(voc)plain(label,cap(voc),'em')
  if(note)plain(label,note,'small')
  const line=plain(label,'','small')
  spell(plain(line,'','code'),omRead(o.om),DYE.night)
  if(how)line.append(' · '+how)
  cv.dataset.om=o.om
}
function drawShelf(){
  for(const cv of all('.op-card canvas')){
    const [g,w]=surface(cv)
    const lv=omRead(cv.dataset.om)
    glowAt(g,w/2,w/2,w*.54,[[0,rgba(DYE.night[lv[0].t],.19)],[1,rgba(DYE.night[lv[0].t],0)]])
    seal(g,w/2,w/2,w-2,lv,{night:true,gap:.55},k=>VOX(k))
    bead(g,w/2,w/2,2.2,'#ffe9ba',9)
  }
}
function shelf(){
  const mine=saved(),stock=iso('stock'),own=iso('saved'),index=iso('index')
  stock.replaceChildren();own.replaceChildren();index.replaceChildren()
  iso('count').textContent=OMS.length+' of '+(BigInt(tones.length)*BigInt(8**4)**BigInt(DEEP)).toLocaleString('en-US')
  iso('mine').hidden=!mine.length
  // Keep the eight in score order across all screen widths.
  for(const o of OMS.slice(0,8)){
    const first=omRead(o.om)[0]
    card(stock,o,names[tones.indexOf(first.t)],'',kind(first.t).reverse().join(', '),first.c[0]&1?'Vibrato':'Steady')
  }
  tones.forEach((t,i)=>{
    const line=plain(index,'','p')
    plain(line,names[i],'b')
    plain(line,' '+kind(t).reverse().join(', '),'em')
    line.append(' · ')
    FOR[t].forEach((purpose,j)=>{
      if(j)line.append(', ')
      const o=[...OMS,...mine].find(o=>String(o.name).toLowerCase()===purpose)
      if(!o)return line.append(purpose)
      const found=btn(line,'Play '+purpose)
      found.textContent=purpose
      found.onclick=()=>choose(omRead(o.om),true)
    })
  })
  for(const o of OMS.slice(8))card(stock,o,o.name,o.note)
  for(const o of mine)card(own,o,o.name,o.note)
  drawShelf()
}
iso('shelf').onclick=()=>{
  iso('invalid').hidden=true
  one('#op-word').value=omSpell(levels)
  show(iso('library'))
  shelf()
}
iso('import').onsubmit=e=>{
  e.preventDefault()
  let lv
  try{lv=omRead(decodeURIComponent(one('#op-word').value.split('#').at(-1)))}catch{}
  if(!lv){iso('invalid').hidden=false;return}
  choose(lv,false)
}
iso('any').onclick=()=>{
  const pick=n=>Math.floor(Math.random()*n),t=tones[pick(tones.length)]
  choose(Array.from({length:DEEP},()=>({t,c:[0,0,0,0].map(()=>pick(8))})),false)
}
iso('guide').onclick=()=>show(iso('info'))
iso('options').onclick=()=>show(iso('preferences'))
iso('look').onchange=e=>{
  const value=e.target.value
  LOOK[Number(silent)]=value==='dark'
  try{localStorage.setItem(silent?'silent':'sung',value)}catch{}
  refresh()
}
iso('voice').onchange=()=>{
  halt()
  if(iso('voice').value==='synth')loadSynth().catch(()=>warn('The synth couldn’t load. Try Voice.'))
}
iso('room').onchange=halt
iso('vol').oninput=volume
let testTune
iso('tune').oninput=e=>{
  halt()
  setTuning(Number(e.target.value))
  iso('semitones').textContent=getTuning()+' st'
  refresh()
  clearTimeout(testTune)
  testTune=setTimeout(()=>{if(iso('preferences').open)hear(1,0)},180)
}
iso('reset').onclick=()=>{
  halt()
  iso('vol').value=OM_DEFAULTS.defaultVolume
  volume()
  iso('voice').value='voice';iso('room').value='room'
  iso('tune').value=0;iso('semitones').textContent='0 st';setTuning(0)
  iso('look').value=silent?'light':'dark'
  iso('look').dispatchEvent(new Event('change'))
}

// Read along the same normalized clock that drives the sound.
const line=iso('curve')
function seek(x){
  if(active||session)halt()
  completed=false
  trace=clamp(x)
  phase=Math.min(7,Math.floor(trace*8))
  displayPlay();paint()
}
function tracePoint(e){
  const r=line.getBoundingClientRect()
  seek((e.clientX-r.left-4)/(r.width-8))
}
line.onpointerdown=e=>{line.setPointerCapture(e.pointerId);tracePoint(e)}
line.onpointermove=e=>{if(line.hasPointerCapture(e.pointerId))tracePoint(e)}
line.onkeydown=e=>{
  const delta={ArrowLeft:-1,ArrowRight:1,ArrowUp:1,ArrowDown:-1}[e.key]
  if(!delta&&e.key!=='Home'&&e.key!=='End')return
  e.preventDefault();e.stopPropagation()
  seek(delta?(active?.value??trace??0)+delta/64:e.key==='Home'?0:1)
}
window.addEventListener('keydown',e=>{
  if(e.defaultPrevented||e.ctrlKey||e.metaKey||e.altKey||e.target.closest?.('input,textarea,select,dialog,site-header')||one('dialog[open]'))return
  if(e.key==='Escape'){halt();return}
  if(e.key===' '&&!e.target.closest?.('button')){e.preventDefault();if(!e.repeat)toggle();return}
  if(!editor())return
  const delta={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]}[e.key]
  if(delta){
    e.preventDefault()
    selectNote(clamp(focus+delta[0],0,3),clamp(scope+delta[1],-1,levels.length-1))
  }else if(/^[0-7]$/.test(e.key)){
    revise(()=>selected().forEach(l=>l.c[focus]=Number(e.key)))
    hear(focus,scope)
  }
})
window.addEventListener('hashchange',()=>openOM(locationOM()))
window.addEventListener('storage',e=>{if(e.key==='oms'){saveLabel();if(iso('library').open)shelf()}})
window.addEventListener('pagehide',halt)

texture()
const asked=locationOM()
replaceLevels(asked||levels)
if(asked&&location.hash.slice(1)!==omSpell(asked))history.replaceState(null,'',location.pathname+location.search+'#'+omSpell(asked))  // old words, written as now
refresh()
new ResizeObserver(paint).observe(iso('sky'))
new ResizeObserver(drawCurve).observe(iso('curve'))
new ResizeObserver(()=>{if(editor())refresh()}).observe(iso('walk'))
window.addEventListener('resize',()=>{if(iso('library').open)drawShelf()})
})()
