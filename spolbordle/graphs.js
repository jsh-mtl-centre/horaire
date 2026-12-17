// Vue Graphiques. Les durées et les bornes des intervalles sont exprimées en minutes.
const graphModes = [
  'Heures cumulées par jour', 'Occupation des glaces par jour',
  'Heures par équipe par semaine', 'Durée par activité'
]
const graphHelp = [
  'Chaque ligne compte au complet. Deux équipes inscrites séparément sur la même glace pendant une heure donnent deux heures au total.',
  'Sur une même glace, les périodes qui se chevauchent comptent une seule fois. Les activités sans aréna sont exclues.',
  'Une heure partagée donne une heure à chaque équipe concernée. Pour comparer les pratiques, coche seulement Pratiques.',
  'Chaque ligne compte pour une activité, même si deux équipes partagent la glace.'
]
const graphColors = ['#2A2A5E','#00847D','#DB8531','#657DC5','#B74168','#7853A0','#A0ABC1']
let includeEmpty = false, formatUnit = 0
let graphSelections = []
const percentText = x => (100*x).toFixed(1).replace('.',',')+' %'
const minuteText = v => num(v)+' min'
const clockText = v => v>=1440?'minuit':Math.floor(v/60)+':'+String(v%60).padStart(2,'0')
const meanOf = values => sum(values,v=>v)/values.length
// Même arrondi que round() de Python pour les demi-minutes.
const rounded = v => v%1===0.5 ? 2*Math.round((v-0.5)/2) : Math.round(v)
function iceBlocks(acts){
  const lanes=new Map()
  for(const e of acts){
    const rink=e[1].toLowerCase().normalize('NFD').replace(/[^a-z0-9]/g,'')
    if(!rink)continue
    const key=e[0]+'|'+rink
    if(!lanes.has(key))lanes.set(key,[])
    lanes.get(key).push(e)
  }
  const blocks=[]
  for(const rows of lanes.values()){
    let block
    for(const [day,arena,start,end] of rows.sort((a,b)=>a[2]-b[2])){
      if(!block || start>block.end){
        block={day,arena,start,end,count:0,total:0}
        blocks.push(block)
      }
      block.end=Math.max(block.end,end)
      block.count++
      block.total+=end-start
    }
  }
  return blocks
}
function graphSamples(acts,lo,hi,mode,empty){
  const starts=[[],[]], durations=[[],[]], daily=new Map()
  if(empty && mode<2){
    for(let d=lo;d<=hi;d=plus(d,1))daily.set(d,0)
  }
  function add(day,m){daily.set(day,(daily.get(day)||0)+m)}
  for(const [day,,start,end] of acts){
    const weekend=Number(dow(day)>=5)
    starts[weekend].push(start)
    if(mode===3)durations[weekend].push(end-start)
    if(mode===0)add(day,end-start)
  }
  if(mode===1)for(const b of iceBlocks(acts))add(b.day,b.end-b.start)
  for(const [day,m] of daily)durations[Number(dow(day)>=5)].push(m)
  return {starts,durations}
}
function graphHistogram(samples,mode){
  const values=samples.flat()
  if(!values.length)return null
  const min=Math.min(...values), max=Math.max(...values)
  const step=mode===3?7.5:mode===4?30:[15,30,60,120,240].find(s=>max-min<=24*s)||480
  const low=Math.max(0,Math.floor(min/step)-1)
  const high=Math.max(low+5,Math.floor(max/step)+2)
  const series=samples.map(group=>{
    const counts=Array(high-low).fill(0)
    for(const m of group)counts[Math.floor(m/step)-low]++
    return counts
  })
  const peak=Math.max(...series.map((bins,i)=>Math.max(...bins)/(samples[i].length||1)))
  return {low:low*step,high:high*step,step,peak,series}
}
function distribution(samples,mode){
  const bins=graphHistogram(samples,mode)
  if(!bins)return '<p>Aucune glace identifiée pour cette sélection.</p>'
  const {low,high,step,peak,series}=bins
  const fmt=mode===3?minuteText:mode===4?clockText:hours
  const unit=mode>=3?'activité':'jour'
  const tick=mode===3?15:[15,30,60,120,180,240,360,480,720].find(v=>high-low<=7*v)||4*step
  const ticks=[]
  for(let m=Math.ceil(low/tick)*tick;m<high;m+=tick)ticks.push(m)
  const angle=ticks.length>12?90:ticks.length>5?55:0
  const coord=v=>100*(v-low)/(high-low)+'%'
  const axis=ticks.map(v=>{
    const text=mode===3?minuteText(v):mode===4?clockText(v):hours(v)
    return '<span class="xTick" style="left:'+coord(v)+'">'+text+'</span>'
  }).join('')
  const grid=[0,.5,1].map(f=>'<div class="yTick" style="bottom:'+f*100+'%"><span>'+Math.round(peak*f*100)+'%</span></div>').join('')
  return samples.map((group,i)=>{
    const label=i?'Samedi et dimanche':'Lundi au vendredi'
    if(!group.length)return '<div class="dist"><b>'+label+'</b><p>Aucune donnée pour cette sélection.</p></div>'
    const mean=meanOf(group)
    const bars=series[i].map((n,j)=>{
      if(!n)return ''
      const left=low+j*step
      const note=fmt(left)+' à '+fmt(left+step)+' (excl.) · '+n+' '+unit+(n>1?'s':'')+' · '+percentText(n/group.length)
      return '<div tabindex="0" role="img" aria-label="'+note+'" data-tip="'+note+'" class="histBar" style="left:'+coord(left)+';width:'+100/series[i].length+'%;height:'+100*n/group.length/peak+'%"></div>'
    }).join('')
    return '<div class="dist" style="--ink:'+graphColors[i]+'"><div class="row"><b>'+label+'</b><strong title="Moyenne">'+fmt(mode>=3?rounded(mean):mean)+'</strong></div>'+
      '<small>Min. '+fmt(Math.min(...group))+' · Max. '+fmt(Math.max(...group))+' · '+group.length+' '+unit+(group.length>1?'s':'')+'</small>'+
      '<div class="hist angle'+angle+'">'+grid+axis+bars+'<i class="avgLine" style="left:'+coord(mean)+'"></i></div></div>'
  }).join('')
}
function weeklyRows(acts,chosen,days){
  return Array.from(byTeam(acts,chosen),([team,list])=>[team,duration(list)*7/days]).sort((a,b)=>b[1]-a[1])
}
function weeklyGraph(acts,chosen,days){
  const values=weeklyRows(acts,chosen,days)
  if(!values.length)return '<p>Aucune équipe pour cette sélection.</p>'
  const mean=meanOf(values.map(x=>x[1])),max=Math.max(60,Math.ceil(values[0][1]/60)*60)
  const bars=values.map(([team,m])=>{
    const note=esc(team)+' · '+hours(m)+' par semaine'
    return '<div class="weekLine" tabindex="0" data-tip="'+note+'"><span>'+esc(team)+'</span><div><b style="width:'+m/max*100+'%"></b><i class="avgLine" style="left:'+mean/max*100+'%"></i></div></div>'
  }).join('')
  return '<p>Moyenne sur '+days+' jours, jours sans glace inclus. Une pratique de niveau compte pour chaque équipe concernée.</p>'+
    (days<7?'<p>Pour moins de sept jours, la moyenne est une projection sur une semaine.</p>':'')+
    '<div class="weekMean">Moyenne par équipe sur 7 jours<strong>'+hours(mean)+'</strong></div>'+
    '<div class="weekBars">'+bars+'</div><div class="weekScale"><span>'+hours(0)+'</span><span>'+hours(max/2)+'</span><span>'+hours(max)+'</span></div><p class="axisLabel">Heures par semaine</p>'
}
function graphRing(items,byHours){
  const measure=byHours?duration:rows=>rows.length
  const fmt=byHours?hours:String
  const total=sum(items,item=>measure(item.rows))
  let offset=0, arcs='', list=''
  for(const {label,rows,color} of items){
    const value=measure(rows), frac=value/total
    const hint=esc(label)+' · '+fmt(value)+' · '+percentText(frac)
    const attrs='data-tip="'+hint+'" aria-label="'+hint+'"'
    let action='disabled'
    if(value){
      const index=graphSelections.push({label,rows})-1
      action='onclick="showActivities('+index+')"'
      const len=frac*100
    // Le même index permet d’ouvrir le détail depuis l’anneau ou sa légende.
      arcs+='<circle cx="96" cy="96" r="74" fill="none" stroke="'+color+'" stroke-width="27" pathLength="100" stroke-dasharray="'+len+' 100" transform="rotate('+(360*offset-90)+' 96 96)" '+attrs+' '+action+'/>'
      offset+=frac
    }
    list+='<button class="ringLine" '+action+' '+attrs+'>'+key(esc(label),color)+'<span>'+fmt(value)+'</span><b>'+percentText(frac)+'</b></button>'
  }
  return '<svg class="ring" viewBox="0 0 192 192">'+arcs+'<text x="96" y="101" text-anchor="middle">'+fmt(total)+'</text></svg>'+list
}
function arenaGraph(acts){
  const home=data.home
  const others=acts.filter(e=>!home.includes(e[1]))
  const items=home.map((n,i)=>({label:n,rows:acts.filter(e=>e[1]===n),color:graphColors[i]}))
  items.push({label:'Autres',rows:others,color:graphColors.at(-1)})
  const detail=Object.entries(groups(others,e=>e[1]||'Sans aréna')).map(([n,rows])=>[n,duration(rows)]).sort((a,b)=>b[1]-a[1])
  const extra=!detail.length?'':'<details class="moreRinks"><summary>Détail des autres arénas ('+detail.length+')</summary>'+
    table(['Aréna','Durée'],detail.map(([n,m])=>[esc(n),hours(m)]))+'</details>'
  return card('Heures par aréna','<p>Heures cumulées des équipes dans nos cinq arénas. Les autres lieux sont regroupés sous « Autres ».</p>'+graphRing(items,true)+extra)
}
function formatGraph(acts){
  const items=formats.map((label,i)=>({label,rows:acts.filter(e=>format(e)===label),color:graphColors[i]})).filter(item=>item.rows.length)
  const control=segment('Répartition par',['Heures','Activités'],formatUnit,'formatUnit=@;render()')
  const help='La mention sur la pratique prime. Sinon le format est estimé avant filtrage à partir des partages simultanés. Un match interne occupe une place. À partir de cinq, le format devient « Autre partage ».'
  return card('Partage de la glace',control+graphRing(items,!formatUnit)+
    '<p>'+(formatUnit?'Chaque ligne compte pour une activité, quelle que soit sa durée.':'Une heure en demi-glace compte pour une heure par équipe inscrite.')+'</p>',
    '<span class="graphHelp" tabindex="0" data-tip="'+help+'" aria-label="'+help+'">?</span>')
}
function showActivities(index,tab=0){
  const {label,rows}=graphSelections[index]
  const blocks=iceBlocks(rows)
  const occupied=sum(blocks,b=>b.end-b.start)
  const showRink=!data.home.includes(label)
  const dialog=$('#graphDetail')
  const headers=['Jour','Date','Début','Fin','Durée']
  if(showRink)headers.push('Aréna')
  const hasOpponent=tab && rows.some(e=>e[8])
  if(tab){
    headers.push('Équipe','Activité','Format')
    if(hasOpponent)headers.push('Adversaire')
  }else headers.push('Activités','Heures cumulées')
  const detail=tab?rows.map(e=>({day:e[0],arena:e[1],start:e[2],end:e[3],e})):blocks
  detail.sort((a,b)=>a.day.localeCompare(b.day)||a.start-b.start||a.arena.localeCompare(b.arena)||a.end-b.end)
  const records=detail.map(({day,arena,start,end,e,count,total})=>{
    const parts=[['Lundi','Mardi','Mercredi','Jeudi','Vendredi','Samedi','Dimanche'][dow(day)],day,clock(start),clock(end),hours(end-start)]
    if(showRink)parts.push(esc(arena||'Sans aréna'))
    if(tab){
      parts.push(esc(e[4]),esc(activityName(e)),format(e))
      if(hasOpponent)parts.push(esc(e[8]||''))
    }else parts.push(count,hours(total))
    return parts
  })
  dialog.innerHTML='<div class="row"><h2 id="detailTitle">Détail des activités</h2><button aria-label="Fermer" onclick="this.closest(\'dialog\').close()">×</button></div>'+
    '<p><b>'+esc(label)+'</b> · Cumul des équipes <b>'+hours(duration(rows))+'</b> · Occupation <b>'+hours(occupied)+'</b></p>'+
    segment('Détail',['Blocs de glace ('+blocks.length+')','Activités par équipe ('+rows.length+')'],tab,'showActivities('+index+',@)')+
    (tab?'':'<p>Un bloc réunit les activités sans pause ou qui se chevauchent sur la même glace. La durée compte la glace une seule fois.</p>')+
    (!tab&&sum(blocks,b=>b.count)<rows.length?'<p>Les activités sans aréna figurent uniquement dans le détail par équipe.</p>':'')+
    (records.length?table(headers,records):'')
  if(!dialog.open)dialog.showModal()
  else dialog.querySelector('[aria-pressed=true]').focus()
}
function graphs(acts,chosen,lo,hi){
  graphSelections=[]
  const {starts,durations}=graphSamples(acts,lo,hi,graphMode,includeEmpty)
  const controls=segment('Indicateur des heures de glace',graphModes,graphMode,'graphMode=@;render()')
  const zeros=graphMode>1?'':'<label><input type="checkbox" '+(includeEmpty?'checked':'')+' onchange="includeEmpty=this.checked;render()">Inclure les jours sans glace</label>'
  const info=graphMode===3?'Chaque barre couvre 7 min 30 s. Les repères indiquent les quarts d’heure.':
    includeEmpty?'Tous les jours de la période, y compris les jours à zéro.':'Moyenne des jours avec glace seulement. Le total peut dépasser 24 heures sur plusieurs glaces.'
  const third=graphMode===2?weeklyGraph(acts,chosen,daysBetween(lo,hi)):'<p>'+info+'</p>'+distribution(durations,graphMode)
  return '<div class="tools graphControls">'+controls+zeros+'</div><p>'+graphHelp[graphMode]+'</p>'+
    '<p>Clique sur un anneau pour voir les blocs de glace et les activités par équipe. Le trait et le chiffre rouges indiquent la moyenne. Survole une barre pour voir le nombre et le pourcentage.</p>'+
    '<div class="graphWrap"><div class="graphGrid">'+arenaGraph(acts)+formatGraph(acts)+card(graphModes[graphMode],third)+
    card('Heure de début','<p>Chaque ligne compte pour un début. Les heures sont regroupées par tranches de 30 minutes.</p>'+distribution(starts,4))+
    '</div></div><dialog id="graphDetail" aria-labelledby="detailTitle"></dialog>'
}
// Même infobulle au survol, au clavier et au toucher.
function graphTip(event){
  const target=event.target.closest('[data-tip]')
  const tip=document.getElementById('graphTip')
  if(!tip)return
  if(!target){tip.hidden=true;return}
  const rect=target.getBoundingClientRect()
  tip.textContent=target.dataset.tip
  tip.hidden=false
  const x=event.clientX || rect.left+rect.width/2
  const y=event.clientY || rect.top
  tip.style.left=Math.max(8,Math.min(innerWidth-tip.offsetWidth-8,x-tip.offsetWidth/2))+'px'
  tip.style.top=(y>tip.offsetHeight+15?y-tip.offsetHeight-10:y+15)+'px'
}
document.addEventListener('pointermove',graphTip)
document.addEventListener('focusin',graphTip)
document.addEventListener('pointerdown',graphTip)
for(const event of ['scroll','pointerout','focusout','click']){
  document.addEventListener(event,()=>{
    const tip=document.getElementById('graphTip')
    if(tip)tip.hidden=true
  },true)
}
