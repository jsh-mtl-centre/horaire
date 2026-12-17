const $=s=>document.querySelector(s), esc=x=>String(x).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
const names=["Vue d’ensemble",null,"Heat map de la semaine","Graphiques","Carte","Grille","Arénas","Saison"]
const paths=[
'M3 3h7v7H3z M14 3h7v7h-7z M3 14h7v7H3z M14 14h7v7h-7z',
'M4 5h16v16H4z M4 10h16 M8 3v4 M16 3v4 M9 14h1 M14 14h1 M9 17h1',
'M3 3h18v18H3z M9 3v18 M15 3v18 M3 9h18 M3 15h18',
'M4 20V10 M11 20V3 M18 20V7 M2 21h20',
'M12 22Q-3 8 8 3Q12 1 16 3Q27 8 12 22 M15 10a3 3 0 1 1-6 0 3 3 0 1 1 6 0',
'M2 21v-2q0-5 7-5t7 5v2 M13 7a4 4 0 1 1-8 0 4 4 0 1 1 8 0 M17 4q6 4 0 7 M18 15q4 0 4 6',
'M2 21h20 M4 21V8l8-5 8 5v13 M9 21v-8h6v8 M9 9h6',
'M3 3v18h18 M6 15l5-6 4 3 6-8 M16 4h5v5',
'M14 2L4 14h7l-1 8 10-13h-7z',
'M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0 M12 6v6l4 2',
'M3 20h5L18 3 M21 20h-5L6 3 M3 17v3 M21 17v3',
'M3 5h18v14H3z M12 5v14 M16 12a4 4 0 1 1-8 0 4 4 0 1 1 8 0']
const icon=i=>'<svg width="19" height="19" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="'+paths[i]+'"/></svg>'
const blue='#4166dc',red='#ed3f64',teal='#099e92',gold='#ed9d33',grey='#bac7de',purple='#8965d8'
const kinds=['Pratique','Joute','Tournoi'], colors=[teal,blue,gold],labels=['Pratiques','Matchs réguliers','Matchs de tournoi']
const activityName=e=>e[5]==='Tournoi'?'Match de tournoi':e[5]==='Joute'?'Match régulier':e[5]
const dayNames=['Lun','Mar','Mer','Jeu','Ven','Sam','Dim']
const dt=d=>new Date(d+'T12:00:00Z'),plus=(d,n)=>new Date(+dt(d)+n*86400000).toISOString().slice(0,10)
const dow=d=>(dt(d).getUTCDay()+6)%7, monday=d=>plus(d,-dow(d))
const fmt=(d,year=false)=>dt(d).toLocaleDateString('fr-CA',{day:'numeric',month:'short',year:year?'numeric':undefined,timeZone:'UTC'})
const num=n=>n.toLocaleString('fr-CA',{maximumFractionDigits:1}),time=m=>String(Math.floor(m/60)).padStart(2,'0')+' h '+String(m%60).padStart(2,'0')
const title=s=>esc(s||'Sans aréna').toLowerCase().replace(/(^|[- ])([a-zéè])/g,(_,a,b)=>a+b.toUpperCase())
const unique=a=>[...new Set(a)].sort((a,b)=>a.localeCompare(b,'fr',{numeric:true})),sum=(a,f)=>a.reduce((n,x)=>n+f(x),0)
const count=(a,i)=>a.filter(e=>e[5]===kinds[i]).length,duration=a=>sum(a,e=>e[3]-e[2])
const periods=['La semaine choisie','Jusqu’à présent','Toute la saison','Entre deux dates']
const modes=['Sommaire','Arénas','Statistiques horaires','Lun–ven par heure','Sam–dim par heure']
const locations=['Tous','À domicile','À l’extérieur']
const formats=['Pleine glace','Demi-glace','Tiers de glace','Quart de glace','Autre partage']
const format=e=>formats[Math.min(e[6]||1,5)-1]
let data,seasonDates,seasonRinks,week,from,to
const weeks=[]
const participants=t=>data.members[t]||[t]
let page=0,gridMode=0,full=false,dayFilter=-1
let period={0:0,2:0,3:1,6:0},place=0,checked=new Set(kinds),graphMode=0
let heatMode=0
const filters={teams:new Set(),arenas:new Set(),home:new Set(),season:new Set(),formats:new Set()}
function activeTeams(){
 return new Set([...filters.teams].filter(t=>data.calendarTeams.includes(t)))
}
const analysis=()=>page>=3&&page<=5
const periodKey=()=>analysis()?3:page
function selected(){
 const teams=activeTeams()
 // Dans la grille, même une sélection vide reste limitée aux calendriers publiés.
 // Les pratiques de niveau sont réparties via participants() sur chaque activité.
 if(page===5)return teams.size?teams:new Set(data.calendarTeams)
 return new Set([...teams].flatMap(participants))
}
const matches=(e,chosen)=>!chosen.size||participants(e[4]).some(t=>chosen.has(t))
const groups=(rows,by)=>Object.groupBy(rows,by)
const inPeriod=(e,lo,hi)=>lo<=e[0]&&e[0]<=hi
const daysBetween=(lo,hi)=>Math.round((dt(hi)-dt(lo))/86400000)+1
const clock=m=>time(Math.round(m)).replace(' h ',':')
const spanText=(lo,hi)=>'Du '+fmt(lo)+' au '+fmt(hi,true)
function toggle(){document.body.classList.toggle('open')}
function go(i){
 page=i
 full=false
 document.body.classList.remove('open')
 render()
 window.scrollTo(0,0)
}
function reset(){
 if(page===7)filters.season.clear()
 else if(page===6)filters.home.clear()
 else{
  filters.teams.clear()
  filters.arenas.clear()
  checked=new Set(kinds);place=0;filters.formats.clear()
 }
 render()
}
function weekControl(){
 const options=weeks.map(w=>'<option value="'+w+'" '+(week===w?'selected':'')+'>'+fmt(w)+' – '+fmt(plus(w,6))+'</option>').join('')
 return '<div class="weekpick"><button aria-label="Semaine précédente" onclick="moveWeek(-1)" '+(week===weeks[0]?'disabled':'')+'>‹</button><select aria-label="Semaine" onchange="pickWeek(this.value)">'+options+'</select><button aria-label="Semaine suivante" onclick="moveWeek(1)" '+(week===weeks.at(-1)?'disabled':'')+'>›</button></div>'
}
function moveWeek(n){pickWeek(plus(week,n*7))}
function pickWeek(w){week=w;period[periodKey()]=0;render()}
function range(){
 const p=page===7?2:period[periodKey()]
 if(!p)return [week,plus(week,6)]
 if(p===3)return [from,to]
 const chosen=selected()
 let first=data.events.find(e=>matches(e,chosen))?.[0]
 const dates=seasonDates
 const last=dates.at(-1)
 return [p===1&&first&&first<=data.today?first:dates[0],p===1&&data.today<last?data.today:last]
}
function segment(label,items,current,action){
 return '<div class="field"><strong>'+label+'</strong><div class="seg">'+items.map((t,i)=>'<button aria-pressed="'+(current===i)+'" onclick="'+action.replace('@',i)+'">'+t+'</button>').join('')+'</div></div>'
}
function periodBar(){
 if(page===7)return ''
 const p=period[periodKey()]
 return segment('Période',periods,p,'period[periodKey()]=@;render()')+(p===3?'<div class="dates"><input type="date" aria-label="Du" value="'+from+'" onchange="if(this.value)from=this.value;render()"> au <input type="date" aria-label="Au" value="'+to+'" onchange="if(this.value)to=this.value;render()"></div>':'')
}
function closeMenus(except){document.querySelectorAll('.multi[open]').forEach(m=>{if(m!==except)m.open=false})}
document.addEventListener('click',ev=>closeMenus(ev.target.closest('.multi')))
document.addEventListener('keydown',ev=>{
 if(ev.key==='Escape'&&!document.querySelector('dialog[open]')){
  const m=$('.multi[open]')
  if(m){m.open=false;m.querySelector('summary').focus()}
  else if(full){full=false;render()}
  else document.body.classList.remove('open')
 }
})
function search(input){
 const normalized=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase()
 let count=0
 for(const label of input.parentNode.querySelectorAll('label')){
  label.hidden=!normalized(label.textContent).includes(normalized(input.value.trim()))
  if(!label.hidden)count++
 }
 input.parentNode.querySelector('small').hidden=!!count
}
function removePick(event,k,button){
 event.preventDefault()
 event.stopPropagation()
 filters[k].delete(button.value)
 render()
 $('#'+k+' summary').focus({preventScroll:true})
}
function changePick(k,input){
 const panel=input.closest('details'),text=panel.querySelector('input[type=search]').value
 const top=panel.querySelector('.list').scrollTop
 const set=filters[k]
 if(input.checked)set.add(input.value)
 else set.delete(input.value)
 render()
 const next=$('#'+k),field=next.querySelector('input[type=search]')
 next.open=true
 field.value=text
 search(field)
 next.querySelector('.list').scrollTop=top
 const target=[...next.querySelectorAll('input[type=checkbox]')].find(c=>c.value===input.value)
 ;(target||field).focus({preventScroll:true})
}
function multi(k,label,items,placeholder){
 const chosen=k==='teams'?activeTeams():filters[k],values=[...new Set([...items,...chosen])]
 const name=v=>['home','season','arenas'].includes(k)?title(v):esc(v)
 return '<div class="field multiField"><strong>'+label+'</strong><details id="'+k+'" class="multi" ontoggle="if(this.open&&this.isConnected){closeMenus(this);if(!this.contains(document.activeElement))this.querySelector(\'input\').focus({preventScroll:true})}"><summary aria-label="'+label+'">'+
 (chosen.size?[...chosen].map(v=>'<span>'+name(v)+'<button value="'+esc(v)+'" aria-label="Retirer '+name(v)+'" onclick="removePick(event,\''+k+'\',this)">×</button></span>').join(''):placeholder)+'</summary>'+
 '<div class="popup"><input type="search" placeholder="Rechercher…" aria-label="Rechercher dans '+label+'" oninput="search(this)"><div class="list">'+values.map(v=>'<label><input type="checkbox" value="'+esc(v)+'" '+(chosen.has(v)?'checked':'')+' onchange="changePick(\''+k+'\',this)">'+name(v)+'</label>').join('')+
 '<small hidden>Aucun résultat</small></div><div class="row"><button class="link" onclick="filters.'+k+'.clear();render()">Effacer</button><button onclick="this.closest(\'details\').open=false">Terminé</button></div></div></details></div>'
}
function toggleActivity(index,enabled){
 if(enabled)checked.add(kinds[index])
 else checked.delete(kinds[index])
 render()
}
function tools(rows){
 const local=page>=6
 let out=periodBar()
 if(!local){
  out+='<div class="checks">'+[1,0,2].map(i=>'<label><input type="checkbox" '+(checked.has(kinds[i])?'checked':'')+' onchange="toggleActivity('+i+',this.checked)">'+labels[i]+'</label>').join('')+'</div>'
  out+=segment('Lieu',locations,place,'place=@;render()')
 }
 if(!local)out+=multi('teams','Équipes',data.calendarTeams,'Toutes les équipes')
 const others=unique(rows.map(e=>e[1]).filter(n=>n&&!data.home.includes(n)))
 if(page===7)out+=multi('season','Arénas',seasonRinks,'Nos 4 arénas')
 else out+=multi(local?'home':'arenas','Arénas',local?data.home:data.home.concat(others),local?'Nos cinq arénas':'Tous les arénas')
 if(!local)out+=multi('formats','Format de glace',formats,'Tous les formats')
 return '<div class="tools">'+out+'<button class="link" onclick="reset()">Réinitialiser</button><button class="expand" onclick="full=!full;render()">'+(full?'Quitter le plein écran':'Plein écran')+'</button></div>'
}
function table(head,rows,cls=''){
 return '<div class="scroll"><table class="'+cls+'"><thead><tr>'+head.map(x=>'<th>'+x+'</th>').join('')+'</tr></thead><tbody>'+rows.map(row=>'<tr>'+row.map(x=>'<td>'+x+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>'
}
function card(name,body,action=''){return '<div class="card"><div class="row"><h2>'+name+'</h2>'+action+'</div>'+body+'</div>'}
const link=(i,label)=>'<button class="link" onclick="go('+i+')">'+label+' →</button>'
function stats(entries){return '<div class="stats">'+entries.map(([label,n,i,c])=>'<div class="stat"><div><span>'+label+'</span><b>'+n+'</b></div><i style="color:'+c+';background:'+c+'14">'+icon(i)+'</i></div>').join('')+'</div>'}
function kpi(a){return stats([['Heures de glace',hours(duration(a)),9,blue],['Matchs, dont '+count(a,2)+' en tournoi',a.length-count(a,0),11,blue],['Pratiques',count(a,0),10,teal],['Arénas',new Set(a.map(e=>e[1])).size,6,purple]])}
const key=(name,c)=>'<span class="key" style="--c:'+c+'">'+name+'</span>'
function plot(series,names,cols,unit=''){
 let max=Math.max(4,...series.map(x=>sum(x[1],v=>v))), step=Math.ceil(max/4)
 let html='<div class="legend">'+names.map((n,i)=>key(n,cols[i])).join('')+'</div><div class="plot'+(unit===' h'?' hourPlot':'')+'">'
 for(let i=0;i<5;i++)html+='<div class="tick" style="bottom:'+i*25+'%"><span>'+(unit===' h'?hours(i*step*60):i*step+unit)+'</span></div>'
 return html+series.map(([label,values],i)=>'<div class="col" title="'+label+' · '+values.map((v,j)=>names[j]+' '+(unit===' h'?hours(v*60):num(v)+unit)).join(' / ')+'">'+values.map((v,j)=>v?'<div style="background:'+cols[j]+';height:'+v*25/step+'%"></div>':'').reverse().join('')+'<em>'+(i%Math.ceil(series.length/(innerWidth<650?(series.length===7?7:5):12))?'':label)+'</em></div>').join('')+'</div>'
}
function donut(a){
 let offset=0,parts=kinds.map((k,i)=>count(a,i))
 let fill=parts.map((v,i)=>{let start=offset;offset+=v*100/a.length;return colors[i]+' '+start+'% '+offset+'%'}).join(',')
 return '<div class="donut" style="background:conic-gradient('+fill+')"><div class="hole"><b>'+a.length+'</b>activités</div></div>'+parts.map((v,i)=>'<div class="row slice">'+key(labels[i],colors[i])+'<b>'+v+' &nbsp; · &nbsp; '+num(v*100/a.length)+' %</b></div>').join('')
}
function charts(a){
 const series=dayNames.map((name,i)=>[name,kinds.map((k,j)=>count(a.filter(e=>dow(e[0])===i),j))])
 return '<div class="split">'+card('Activités par jour',plot(series,labels,colors),link(2,'Heat map'))+card('Répartition des activités',donut(a))+'</div>'
}
function breakdown(a){
 let r=unique(a.map(e=>e[1])).map(n=>{let b=a.filter(e=>e[1]===n);return [title(n),b.length,...kinds.map((_,i)=>count(b,i)),hours(duration(b))]}).sort((a,b)=>b[1]-a[1])
 return card('Activités par aréna',table(['Aréna','Total',...labels,'Heures-équipes'],r),page===4?'':link(4,'Carte'))
}
function iceStats(rows){
 let totals=Array.from({length:8},(_,i)=>sum(rows,r=>r[i+2]??0))
 let [wait,games,practice,other,free,back,off,power]=totals, used=games+practice+power+other,total=used+free+wait+back
 return {total,used,free,back,wait,off,games,practice,power,other,rate:total?Math.round(100*used/total):null}
}
function iceTable(ice,season=false){
 let keys=season?unique(ice.map(r=>monday(r[0]))):data.home.filter(n=>ice.some(r=>r[1]===n))
 return table([season?'Semaine du':'Aréna','Allouées','Utilisées','Libres','En attente','Retournées','Utilisation','Indisponibles'],keys.map(n=>{
 let v=iceStats(ice.filter(r=>season?monday(r[0])===n:r[1]===n))
 return [season?n:title(n),...[v.total,v.used,v.free,v.wait,v.back].map(hours),v.rate===null?'—':'<span class="usageValue"><span class="meter"><i style="width:'+v.rate+'%"></i></span><span>'+v.rate+' %</span></span>',hours(v.off)]
 }),'iceUsage')
}
function iceView(ice,season){
 let v=iceStats(ice),series=(season?unique(ice.map(e=>monday(e[0]))):data.home.filter(n=>ice.some(e=>e[1]===n))).map(n=>{
 let x=iceStats(ice.filter(e=>season?monday(e[0])===n:n===e[1]))
 return [season?n:n.split('-').map(s=>s[0]).join(''),[x.practice,x.games,x.power,x.other,x.free,x.wait,x.back].map(m=>m/60)]
 })
 return stats([['Heures allouées',hours(v.total),9,blue],['Utilisation',v.rate===null?'—':v.rate+' %',3,teal],['Glace libre',hours(v.free),6,purple],['Retournées',hours(v.back),1,red]])+card(season?'Heures de glace par semaine':'Répartition des heures de glace',plot(series,['Pratiques','Joutes','Powerskating','Autres','Libres','En attente','Retournées'],[blue,red,'#b74191',teal,gold,purple,grey],' h'))+card(season?'Bilan hebdomadaire':'Bilan des arénas',iceTable(ice,season))+'<p>Chaque minute de glace compte une seule fois. Le taux compare les heures attribuées aux heures allouées, y compris celles retournées. Les heures indisponibles sont exclues.</p>'
}

function members(e,chosen){return chosen.size?participants(e[4]).filter(t=>chosen.has(t)):[e[4]]}
function hours(minutes){
 return (minutes/60).toFixed(2)+' h'
}
function heatCells(a,chosen,lo,hi,mode){
 const byDate=daysBetween(lo,hi)<=7
 const cols=byDate?Array.from({length:daysBetween(lo,hi)},(_,i)=>plus(lo,i)):dayNames
 // La fusion se fait par date et par piste avant le découpage en tranches horaires.
 const blocks=mode?iceBlocks(a):[]
 const grid=[]
 let peak=1
 const first=Math.floor(Math.min(...a.map(e=>e[2]))/60)
 const end=Math.max(...a.map(e=>e[3]))
 for(let h=first;h*60<end;h++){
  const cells=cols.map((c,i)=>{
   const sameDay=d=>byDate?d===c:dow(d)===i
   const start=h*60,finish=start+60
   const acts=a.filter(e=>sameDay(e[0])&&e[2]<finish&&e[3]>start)
   const teams=new Set(acts.flatMap(e=>members(e,chosen).map(t=>e[0]+'|'+t)))
   const minutes=mode?sum(blocks,b=>sameDay(b.day)?Math.max(0,Math.min(finish,b.end)-Math.max(start,b.start)):0):0
   const n=mode?minutes:teams.size
   peak=Math.max(peak,n)
   const label=mode?hours(n):n+' équipe'+(n===1?'':'s')
   const lines=acts.map(e=>e[0]+' · '+clock(e[2])+'–'+clock(e[3])+' · '+e[4]+' · '+activityName(e)+' · '+e[1])
   const names=byDate&&chosen.size===1?acts.map(e=>esc(activityName(e))+' · '+title(e[1])).join('<br>'):''
   return {n,desc:[label,...lines].join('\n'),text:mode?hours(n):names||String(n)}
  })
  grid.push([h,cells])
 }
 return {byDate,cols,grid,peak}
}
function heat(a,chosen,lo,hi){
 const {byDate,cols,grid,peak}=heatCells(a,chosen,lo,hi,heatMode)
 const modeNames=['Équipes présentes','Temps de glace occupé']
 const detail=heatMode
   ?'Durées en heures décimales (0.50 h = 30 min). Sur une même glace, les minutes partagées comptent une seule fois. Les glaces utilisées en parallèle s’additionnent.'
   :'Chaque équipe compte une fois par date et par heure, même pour une présence de quelques minutes.'+
    (chosen.size?'':' Une activité inscrite pour un groupe compte pour une présence.')
 const note=byDate?'':' Les dates d’un même jour de la semaine sont additionnées.'
 const headers=cols.map(c=>byDate?dayNames[dow(c)]+'<br>'+c:c)
 const rows=grid.map(([h,cells])=>[clock(h*60)+' – '+clock((h+1)*60),...cells.map(c=>{
  const shade=c.n?.13+.87*c.n/peak:.035
  return '<div title="'+esc(c.desc)+'" style="background:rgba(42,42,94,'+shade+');color:'+(shade>.55?'white':c.n?'inherit':'#7b8197')+'">'+(heatMode||c.n?c.text:'')+'</div>'
 })])
 const controls=segment('Mesure',modeNames,heatMode,'heatMode=@;render()')
 return '<div class="heatPanel">'+card(heatMode?'Durée d’occupation':'Nombre d’équipes',
  '<p>'+detail+note+'</p>'+table(['Tranche horaire',...headers],rows,heatMode?'heat occupied':'heat'),controls)+'</div>'
}
function byTeam(a,chosen){
 const b=new Map([...chosen].map(t=>[t,[]]))
 for(const e of a)for(const t of participants(e[4])){
  if(chosen.size&&!chosen.has(t))continue
  if(!b.has(t))b.set(t,[])
  b.get(t).push(e)
 }
 return b
}
const pct=v=>num(100*v)+' %'
function tinted(value,fraction,color='64,105,194'){
 return '<span class="shade" style="background:rgba('+color+','+Math.max(0,Math.min(.67,.05+.6*fraction))+')">'+value+'</span>'
}
function comparison(a,chosen,days){
 const b=byTeam(a,chosen)
 const names=data.calendarTeams.filter(t=>b.has(t)&&(filters.teams.size||b.get(t).length))
 const headers=[['Début lun–ven','Début sam–dim',labels[1],labels[0],labels[2],'Glace','Par semaine','À domicile'],['Glace',...data.home.map(title),'Autres'],['Lun–ven','Début ≤ 17:30','Fin ≥ 21:00','Sam–dim','Début ≤ 08:30','Fin ≥ 22:00','Plus tôt','Plus tard','Jours multiples','Pause max.']]
 const avg=list=>list.length?sum(list,e=>e[2])/list.length:null
 const avgCell=(v,i)=>v==null?'—':tinted(clock(v),Math.abs(v-(i?720:1140))/350,v<(i?720:1140)?'74,190,184':'248,165,72')
 const share=(list,p)=>list.length?tinted(pct(list.filter(p).length/list.length),list.filter(p).length/list.length,'248,145,74'):'—'
 const max=Math.max(1,...names.map(t=>duration(b.get(t))))
 let rows=names.map(t=>{
  const list=b.get(t),total=duration(list),work=list.filter(e=>dow(e[0])<5),end=list.filter(e=>dow(e[0])>=5)
  const dates=unique(list.map(e=>e[0])),starts=list.map(e=>e[2]),home=duration(list.filter(e=>e[7]))
  if(!gridMode){
   const detail=[1,0,2].filter(i=>checked.has(kinds[i])).map(i=>
    labels[i]+' · '+hours(duration(list.filter(e=>e[5]===kinds[i])))).join(' / ')
   const ice='<span tabindex="0" data-tip="'+detail+'">'+hours(total)+'</span>'
   return [esc(t),avgCell(avg(work),0),avgCell(avg(end),1),count(list,1),count(list,0),count(list,2),
    ice,tinted(hours(total*7/days),total/max),total?tinted(pct(home/total),home/total):'—']
  }
  if(gridMode===1)return [esc(t),hours(total),...data.home.concat('Autres').map(n=>{
   const m=duration(list.filter(e=>n==='Autres'?!data.home.includes(e[1]):e[1]===n))
   return m?tinted(hours(m)+' · '+pct(m/total),m/total):hours(0)
  })]
  if(gridMode===2)return [esc(t),work.length,share(work,e=>e[2]<=1050),share(work,e=>e[3]>=1260),end.length,share(end,e=>e[2]<=510),share(end,e=>e[3]>=1320),starts.length?clock(Math.min(...starts)):'—',starts.length?clock(Math.max(...starts)):'—',Object.values(groups(list,e=>e[0])).filter(x=>x.length>1).length,dates.length<2?'—':Math.max(...dates.slice(1).map((d,i)=>daysBetween(dates[i],d)-2))+' j']
  const filtered=(gridMode===3?work:end).filter(e=>dayFilter<0||dow(e[0])===dayFilter)
  return [esc(t),hours(duration(filtered)),...Array.from({length:24},(_,h)=>sum(filtered,e=>Math.max(0,Math.min(e[3],h*60+60)-Math.max(e[2],h*60))))]
 })
 let controls=segment('Grille par équipe',modes,gridMode,'gridMode=@;dayFilter=-1;render()')
 let head=headers[gridMode]
 if(gridMode>=3){
  const hoursShown=Array.from({length:24},(_,i)=>i).filter(h=>rows.some(r=>r[h+2]))
  const peak=Math.max(1,...rows.flatMap(r=>r.slice(2)))
  rows=rows.map(r=>[r[0],r[1],...hoursShown.map(h=>r[h+2]?tinted(hours(r[h+2]),r[h+2]/peak):hours(0))])
  head=['Total',...hoursShown.map(h=>h+' h')]
  controls+='<select aria-label="Jour" onchange="dayFilter=+this.value;render()"><option value="-1">Tous les jours</option>'+dayNames.map((n,i)=>(gridMode===3)===(i<5)?'<option value="'+i+'" '+(dayFilter===i?'selected':'')+'>'+n+'</option>':'').join('')+'</select>'
 }
 const summary=names.length+(names.length===1?' équipe':' équipes')+' · '+days+' jours'
 const active=[1,0,2].filter(i=>checked.has(kinds[i])).map(i=>labels[i]).join(' + ')
 return '<div class="tools">'+controls+'</div>'+card(summary,table(['Équipe',...head],rows,'comparison'),'<span class="sub">'+active+'</span>')+'<p>Les pratiques communes comptent pour chaque équipe concernée. Les heures par semaine incluent les jours sans activité.</p>'
}
let mapLib
function mapSites(a){
 const bySite=groups(a,e=>data.addresses?.[e[1]]?'site:'+data.addresses[e[1]]:'rink:'+e[1])
 return Object.values(bySite).map(rows=>{
  const rinks=unique(rows.map(e=>e[1]))
  const point=rinks.map(n=>data.points[n]).find(Boolean)
  const home=rinks.some(n=>data.home.includes(n))
  const address=data.addresses?.[rinks[0]]
  const label=rinks.length===1?title(rinks[0]):rinks.map(title).join(' / ')
  return {rows,rinks,point,home,address,label}
 }).sort((a,b)=>b.rows.length-a.rows.length)
}
function mapView(a){
 const sites=mapSites(a)
 const list=sites.filter(site=>site.point)
 const totals=sites.map(({rows,label})=>[label,rows.length,...kinds.map((_,i)=>count(rows,i)),hours(duration(rows))])
 queueMicrotask(async()=>{
 if(page!==4)return
 let el=$('#map')
 if(!el||el.dataset.started)return
 el.dataset.started='1'
 if(!list.length){el.textContent='Aucune coordonnée pour cette sélection.';return}
 if(!mapLib)mapLib=new Promise((resolve,reject)=>{
 let css=document.createElement('link');css.rel='stylesheet';css.href='https://unpkg.com/leaflet@1.9.4/dist/leaflet.css';document.head.append(css)
 let js=document.createElement('script');js.src='https://unpkg.com/leaflet@1.9.4/dist/leaflet.js';js.onload=resolve;js.onerror=reject;document.head.append(js)
 })
 try{
 await mapLib
 if(!el.isConnected)return
 el.textContent=''
 let map=L.map(el,{minZoom:4,maxZoom:17}).fitBounds(list.map(site=>site.point),{padding:[32,32],maxZoom:13})
 const base='https://maps-cartes.services.geo.ca/server2_serveur2/rest/services/BaseMaps/'
 const credit='© <a href="https://open.canada.ca/data/fr/dataset/296de17c-001c-4435-8f9a-f5acab632e85">Ressources naturelles Canada</a>'
 const warning=document.createElement('p')
 warning.setAttribute('role','status')
 warning.hidden=true
 warning.textContent='Fond de carte incomplet. Les données des arénas restent disponibles dans le tableau.'
 el.after(warning)
 const failed=new Set()
 for(const layer of ['CBMT_CBCT_GEOM_3857','CBCT_TXT_3857']){
   const tiles=L.tileLayer(base+layer+'/MapServer/tile/{z}/{y}/{x}',{attribution:credit,noWrap:true})
   tiles.on('tileerror',({tile})=>{failed.add(tile);warning.hidden=false})
   tiles.on('tileunload',({tile})=>{failed.delete(tile);warning.hidden=!failed.size})
   tiles.addTo(map)
 }
 for(const {point,home,label,address,rows} of list){
 const tip='<strong>'+label+'</strong><br>'+(address?esc(address)+'<br>':'')+rows.length+(rows.length===1?' activité':' activités')
 L.circleMarker(point,{radius:Math.min(23,5+Math.sqrt(rows.length)*2),color:'white',weight:2,fillColor:home?blue:red,fillOpacity:.85}).bindTooltip(tip,{className:'siteTip'}).addTo(map)
 }
 }catch{el.textContent='Fond de carte indisponible. Consulte le tableau ci-dessous.';el.style.height='auto';mapLib=null}
 })
 return card('Lieux des activités','<div id="map">Chargement de la carte…</div><div class="legend">'+key('Arénas JSH',blue)+key('Autres arénas',red)+' · '+list.length+' sur '+sites.length+' sites localisés</div>')+card('Activités par adresse',table(['Arénas regroupés','Total',...labels,'Heures-équipes'],totals,'mapTotals'))
}
function seasonView(ice){
 const keys=unique(data.ice.filter(e=>seasonRinks.includes(e[1])).map(e=>monday(e[0])))
 const values=rows=>{
  const v=iceStats(rows)
  return [v.total,v.wait,v.games,v.practice,v.power,v.other,v.free,v.back]
 }
 const matrix=keys.map(k=>values(ice.filter(r=>monday(r[0])===k)))
 const scale=matrix[0].map((_,i)=>{
  const col=matrix.map(r=>r[i]).sort((a,b)=>a-b)
  const mid=(col[Math.floor((col.length-1)/2)]+col[Math.floor(col.length/2)])/2
  return [col[0],mid,col.at(-1)]
 })
 const rows=matrix.map((r,i)=>[keys[i],...r.map((v,j)=>{
  const [min,mid,max]=scale[j]
  if(v===mid)return hours(v)
  return tinted(hours(v),v<mid?(mid-v)/(mid-min):(v-mid)/(max-mid),v>mid?'101,197,142':'244,128,133')
 })])
 rows.push(['Total',...values(ice).map(hours)])
 const chart=plot(matrix.map((v,i)=>[keys[i],[2,3,4,5,6,1,7].map(j=>v[j]/60)]),['Joutes','Pratiques','Powerskating','Autres','Disponible','En attente','Retourné'],[blue,teal,'#b74191',purple,gold,red,grey],' h')
 return '<div class="seasonPanel">'+card('Glace de la saison','<p>Durées en heures décimales (0.25 h = 15 min). Dans chaque colonne, le blanc indique la médiane, le rouge les valeurs plus basses et le vert les plus élevées.</p>'+table(['Semaine du','Total disponible','En attente','Joutes','Pratiques','Powerskating','Autres','Disponible','Retourné'],rows,'comparison season'))+card('La glace semaine par semaine',chart)+'</div>'
}
function render(){
 const [lo,hi]=range(),chosen=selected(),local=page>=6
 const heading=page===7?'Heures par semaine':names[page]
 const periodLabel=page===7?'Saison 2026–2027':spanText(lo,hi)
 document.body.classList.toggle('full',full)
 const sections=[['Voir',[0,2,7]],['Analyse des activités',[3,4,5]],['Bilans',[6]]]
 $('nav').innerHTML=sections.map(([label,ids])=>'<small>'+label.toUpperCase()+'</small>'+
  ids.map(i=>'<button onclick="go('+i+')" '+(page===i?'class="active" aria-current="page"':'')+'>'+icon(i)+names[i]+'</button>').join('')
 ).join('')
 $('#weeks').innerHTML=page===7?'':'<strong>SEMAINE</strong>'+weekControl()+'<button class="today" onclick="pickWeek(monday(data.today))">Semaine en cours</button>'
 $('#mobileWeek').innerHTML=page===7?'':weekControl()
 const rows=(local?data.ice:data.events).filter(e=>inPeriod(e,lo,hi))
 const rinks=page===7?filters.season:local?filters.home:filters.arenas
 const allowed=e=>(page!==7||seasonRinks.includes(e[1]))&&(!rinks.size||rinks.has(e[1]))
 const ice=data.ice.filter(e=>inPeriod(e,lo,hi)&&allowed(e))
 const a=local?ice:rows.filter(e=>allowed(e)&&matches(e,chosen)&&checked.has(e[5])&&(!place||e[7]===(place===1))&&(!filters.formats.size||filters.formats.has(format(e))))
 const banner='<div class="banner"><h1>'+icon(page)+heading+'</h1><span>'+periodLabel+'</span></div>'
 let out=''
 if(lo>hi)out=card('Période invalide','<p>Choisis une date de fin après le début de la période.</p>')
 else if(!local&&!checked.size)out=card('Aucune activité sélectionnée','<p>Coche au moins un type d’activité pour afficher les résultats.</p>')
 else if(!a.length)out=card('Aucun résultat','<p>Change la période ou réinitialise les filtres.</p>')
 else if(page===7)out=seasonView(ice)
 else if(page===6)out=iceView(ice,false)
 else{
  if(!full&&page!==5){
   if(page===2){
    const minutes=sum(iceBlocks(a),b=>b.end-b.start)
    out+=stats([['Occupation des glaces',hours(minutes),9,blue],['Heures-équipes',hours(duration(a)),10,teal],['Activités',a.length,11,blue],['Arénas',new Set(a.map(e=>e[1])).size,6,purple]])
   }else out+=kpi(a)
  }
  if(page===0)out+=charts(a)+(activeTeams().size||filters.formats.size||place||checked.size!==3||!ice.length?breakdown(a):card('Utilisation des glaces JSH',iceTable(ice),link(6,'Voir les arénas')))
  if(page===2)out+=heat(a,chosen,lo,hi)
  if(page===3)out+=graphs(a,chosen,lo,hi)
  if(page===4)out+=mapView(a)
  if(page===5)out+=comparison(a,chosen,daysBetween(lo,hi))
 }
 // Garder les arénas du début de saison même si la première équipe choisie a commencé plus tard.
 const options=!local&&period[periodKey()]===1?data.events.filter(e=>e[0]<=hi):rows
 $('#page').innerHTML=banner+tools(options)+out
}
async function start(){
 try{
  const response=await fetch('stats.json',{cache:'no-cache'})
  if(!response.ok)throw Error('HTTP '+response.status)
  data=await response.json()
  const zone={timeZone:'America/Toronto'}
  data.today=new Date().toLocaleDateString('fr-CA',zone)
  seasonDates=unique([...data.events,...data.ice].map(e=>e[0]))
  seasonRinks=data.home.filter(n=>n!=='CLÉMENT-JETTÉ')
  for(let w=monday(seasonDates[0]);w<=seasonDates.at(-1);w=plus(w,7))weeks.push(w)
  week=monday(data.today)
  from=week
  to=plus(week,27)
  const updated=new Date(data.updatedAt)
  $('#snapshot').textContent='Dernière mise à jour · '+updated.toLocaleDateString('fr-CA',zone)+' '+updated.toLocaleTimeString('fr-CA',{...zone,hour:'2-digit',minute:'2-digit'})
  render()
 }catch(error){
  console.error(error)
  $('#page').innerHTML='<p>Impossible de charger les statistiques. <button onclick="location.reload()">Réessayer</button></p>'
 }
}
start()
