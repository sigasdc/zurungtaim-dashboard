import React, { useState, useCallback } from 'react'
import * as XLSX from 'xlsx'

/* ─── 유틸 ─── */
const N  = (v: number) => Math.round(v || 0).toLocaleString('ko-KR')
const PT = (v: number) => (v >= 0 ? '+' : '') + (v * 100).toFixed(1) + '%'
function daysInMonth(y: number, m: number) { return new Date(y, m, 0).getDate() }
function ds(y: number, m: number, d: number) {
  return `${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`
}
function nowYMD() { const d = new Date(); return { y: d.getFullYear(), m: d.getMonth()+1, d: d.getDate() } }
const DOW = ['일','월','화','수','목','금','토']

/* ─── 토큰 ─── */
interface Tok { access: string; refresh: string }
const TA='kl_access', TR='kl_refresh'
function saveTok(t: Tok) { localStorage.setItem(TA,t.access); localStorage.setItem(TR,t.refresh) }
function loadTok(): Tok|null { const a=localStorage.getItem(TA); return a?{access:a,refresh:localStorage.getItem(TR)||''}:null }
function clearTok() { localStorage.removeItem(TA); localStorage.removeItem(TR) }

/* ─── API ─── */
const API_BASE = 'https://api.kinderlabs.cloud'
async function apiCall(path: string, opts: RequestInit={}, tok?: Tok) {
  const h: Record<string,string> = { ...((opts.headers as Record<string,string>)||{}) }
  if (opts.method==='POST') h['Content-Type']='application/json'
  if (tok) {
    h['Authorization']=`Bearer ${tok.access}`
    if (tok.refresh) h['refreshToken']=`Bearer ${tok.refresh}`
    h['Enterprise-Hash']='7084676'
  }
  const res = await fetch(`${API_BASE}${path}`, { ...opts, headers: h })
  const json = await res.json().catch(()=>({}))
  if (!res.ok) throw new Error(json?.message || `HTTP ${res.status}`)
  return json
}
function extractTok(data: Record<string,unknown>): Tok {
  const body = data?.body as Record<string,unknown>
  return { access: String(body?.accessToken||''), refresh: String(body?.refreshToken||'') }
}

/* ─── 카테고리 계층 ─── */
interface CatNode { id: string; name: string; parentId: string|null }
type Hier = Map<string,{top:string;mid:string;sub:string}>
function buildHier(nodes: CatNode[]): Hier {
  const m = new Map<string,CatNode>(); nodes.forEach(n=>m.set(String(n.id),n))
  const r: Hier = new Map()
  nodes.forEach(n=>{
    const chain: string[]=[]
    let cur: CatNode|undefined = n
    while(cur){chain.unshift(cur.name);cur=cur.parentId?m.get(String(cur.parentId)):undefined}
    r.set(String(n.id),{top:chain[0]||'',mid:chain[1]||'',sub:chain[2]||n.name})
  })
  return r
}
function parseCatArr(data: unknown): CatNode[] {
  const body = (data as Record<string,unknown>)?.body
  const arr = Array.isArray(data)?data:Array.isArray(body)?body
    :Array.isArray((body as Record<string,unknown>)?.content)?(body as Record<string,unknown>).content as CatNode[]
    :Array.isArray((data as Record<string,unknown>)?.data)?(data as Record<string,unknown>).data as CatNode[]:[]
  return (arr as Record<string,unknown>[]).map(o=>({
    id:String(o.id||o.categoryId||''), name:String(o.name||o.categoryName||''),
    parentId:o.parentId!=null?String(o.parentId):null
  }))
}

/* ─── 상품행 ─── */
interface PRow {
  catId:string; catName:string; top:string; mid:string; sub:string; name:string
  cnt:number; baseAmt:number
  daily:{date:string;net:number;cnt:number}[]
}
function flattenRevenue(data: unknown, hier: Hier): PRow[] {
  const body = (data as Record<string,unknown>)?.body as Record<string,unknown>
  const infos = (body?.revenueInfos||[]) as Record<string,unknown>[]
  const rows: PRow[]=[]
  infos.forEach(g=>{
    const catId=String(g.categoryId||''), catName=String(g.category||'')
    const h = hier.get(catId)||{top:'',mid:catName,sub:catName}
    ;((g.productRevenueInfo as Record<string,unknown>[])||[]).forEach(p=>{
      const name=String(p.name||'')
      // 회계매출 = revenue + discount(음수) + optionPrice
      const daily=((p.timeInfos||[]) as Record<string,unknown>[]).map(t=>({
        date:String(t.dateValue||''),
        net:Number(t.revenue||0)+Number(t.discount||0)+Number(t.optionPrice||0),
        cnt:Number(t.quantity||0)
      }))
      // baseAmt = 회계매출 합계
      const baseAmt=daily.reduce((s,d)=>s+d.net,0)
      rows.push({catId,catName,top:h.top,mid:h.mid,sub:h.sub,name,cnt:Number(p.quantitySum||0),
        baseAmt,daily})
    })
  })
  return rows
}

/* ─── 카테고리 집계 ─── */
type CK='현장발권'|'무료입장'|'온라인발권'|'단체매출'|'식음료'|'상품샵'|'먹이판매'|'부대매출'
const CATS:{key:CK;label:string;grp:'입장권'|'MD'}[]=[
  {key:'현장발권', label:'현장발권',   grp:'입장권'},
  {key:'무료입장', label:'무료 입장객',grp:'입장권'},
  {key:'온라인발권',label:'온라인발권',grp:'입장권'},
  {key:'단체매출', label:'단체매출',   grp:'입장권'},
  {key:'식음료',   label:'식음료',     grp:'MD'},
  {key:'상품샵',   label:'상품샵',     grp:'MD'},
  {key:'먹이판매', label:'먹이판매',   grp:'MD'},
  {key:'부대매출', label:'부대매출',   grp:'MD'},
]

// ─── catId 완전 매핑 (42개 카테고리 전체, 2026-06 확인) ───────────────────
// 키워드 화이트리스트 방식 대신 ID 기반으로 → 소분류 추가돼도 자동 커버 불가
// (새 ID 추가 시 콘솔 경고 발생 → 수동으로 여기에 추가)
const CAT_ID_MAP: Record<string, CK|'_현장'|null> = {
  // ── 현장발권 ──
  '40': '_현장',      // 개인현장발권: baseAmt=0 → 무료입장 (아래에서 분기)
  '41': '단체매출',   // 단체현장발권
  // ── 온라인발권 ──
  '44': '온라인발권', // 스마트인피니
  '45': '온라인발권', // 자사 싸이트
  '46': '온라인발권', // 네이버
  '48': '온라인발권', // 행복드림(홈플러스)
  '49': '온라인발권', // (주)즐거운
  '50': '온라인발권', // 카카오톡예약
  '51': '온라인발권', // 야놀자
  '53': '온라인발권', // HK컴퍼니(기업특판)
  '54': '온라인발권', // 시그니처
  '55': '온라인발권', // 외국인FIT_야놀자
  '56': '온라인발권', // 외국인FIT_트래볼루션
  '57': '온라인발권', // 외국인FIT_기타
  // ── 식음료 ──
  '16': '식음료',     // 커피
  '17': '식음료',     // 제조음료
  '18': '식음료',     // 완음료
  '19': '식음료',     // 스낵
  '20': '식음료',     // 디저트
  '21': '식음료',     // 단체(식음료)
  '22': '식음료',     // 부가메뉴
  '23': '식음료',     // 식사
  '42': '식음료',     // 기타식음료
  // ── 상품샵 ──
  '24': '상품샵',     // 봉제인형
  '25': '상품샵',     // 완구
  '26': '상품샵',     // 문구
  '27': '상품샵',     // 서적
  '28': '상품샵',     // 인테리어
  '29': '상품샵',     // 의류
  '30': '상품샵',     // 패션잡화
  '31': '상품샵',     // 기타(캐릭터)
  '32': '상품샵',     // 기타(비캐릭터)
  // ── 먹이판매 ──
  '33': '먹이판매',   // 모이판매
  // ── 부대매출 ──
  '34': '부대매출',   // 자판기
  '35': '부대매출',   // 주차
  '36': '부대매출',   // 초대권판매
  '37': '부대매출',   // 보트
  '38': '부대매출',   // 콘텐츠북
  '39': '부대매출',   // 기타부대상품
  // ── 통계/띠지 → null ──
  '12': null,         // 타임성인
  '13': null,         // 타임소인
  '14': null,         // 입장통계
}

function getCK(r: PRow): CK|null {
  // 1. catId 기반 완전 매핑 (우선순위 최상)
  if(r.catId && Object.prototype.hasOwnProperty.call(CAT_ID_MAP, r.catId)) {
    const mapped = CAT_ID_MAP[r.catId]
    if(mapped === '_현장') return r.baseAmt === 0 ? '무료입장' : '현장발권'
    return mapped
  }

  // 2. 알 수 없는 catId → 경고 후 catName 폴백
  if(r.catId) console.warn(`[getCK] 미매핑 catId=${r.catId} catName=${r.catName} — CAT_ID_MAP에 추가 필요`)

  // 3. catName 폴백 (새 카테고리 대비)
  const c = r.catName
  if(c==='개인현장발권') return r.baseAmt===0 ? '무료입장' : '현장발권'
  if(c==='단체현장발권') return '단체매출'
  if(['자사 싸이트','네이버','야놀자','외국인FIT','스마트인피니','카카오','행복드림',
      '(주)즐거운','HK컴퍼니','시그니처','트래볼루션','온라인발권'].some(v=>c.includes(v))) return '온라인발권'
  if(['커피','제조음료','완음료','스낵','식사','디저트','부가메뉴','기타식음료'].some(v=>c.includes(v))) return '식음료'
  if(c==='단체') return '식음료'
  if(['봉제인형','완구','인테리어','패션잡화','기타 (비캐릭터)','기타 (캐릭터)','문구','서적','의류'].some(v=>c.includes(v))) return '상품샵'
  if(c.includes('모이판매')||c.includes('먹이')) return '먹이판매'
  if(['콘텐츠북','기타부대상품','자판기','주차','초대권','보트'].some(v=>c.includes(v))) return '부대매출'
  if(['입장통계','타임성인','타임소인','띠지입장'].some(v=>c.includes(v))) return null
  return null
}

interface DD{cnt:number;rev:number}
type DM=Record<string,Partial<Record<CK,DD>>>

function buildDM(rows:PRow[],dates:string[]):DM{
  const r:DM={}
  dates.forEach(dt=>{r[dt]={};CATS.forEach(({key})=>{r[dt]![key]={cnt:0,rev:0}})})
  rows.forEach(row=>{
    const cat=getCK(row); if(!cat)return
    row.daily.forEach(d=>{
      if(!r[d.date])return
      r[d.date]![cat]!.cnt+=d.cnt
      r[d.date]![cat]!.rev+=d.net
    })
  })
  return r
}
function dayRev(dm:DM,dt:string):number{
  return CATS.reduce((s,{key})=>s+(dm[dt]?.[key]?.rev||0),0)
}
function catSum(dm:DM,dates:string[],key:CK):DD{
  return dates.reduce((s,dt)=>({cnt:s.cnt+(dm[dt]?.[key]?.cnt||0),rev:s.rev+(dm[dt]?.[key]?.rev||0)}),{cnt:0,rev:0})
}
function grpSum(dm:DM,dates:string[],grp:'입장권'|'MD'):DD{
  return CATS.filter(c=>c.grp===grp).reduce((s,{key})=>{
    const d=catSum(dm,dates,key); return{cnt:s.cnt+d.cnt,rev:s.rev+d.rev}
  },{cnt:0,rev:0})
}
function tkCntDay(dm:DM,dt:string):number{
  const keys:CK[]=['현장발권','무료입장','온라인발권','단체매출']
  return keys.reduce((s,k)=>s+(dm[dt]?.[k]?.cnt||0),0)
}

/* ─── 날씨 ─── */
interface Wx{amText:string;pmText:string;tmin:number;tmax:number}
function wmoText(c:number):string{
  if(c===0)return'맑음'; if(c<=2)return'구름조금'; if(c<=3)return'구름많음'
  if(c<=48)return'흐림'; if(c<=57)return'이슬비'; if(c<=65)return'비'
  if(c<=75)return'눈'; if(c<=82)return'소나기'; return'뇌우'
}
async function fetchWx(date:string):Promise<Wx|null>{
  try{
    const today=new Date().toISOString().slice(0,10)
    const base=date<=today?'https://archive-api.open-meteo.com/v1/archive':'https://api.open-meteo.com/v1/forecast'
    const d=await(await fetch(`${base}?latitude=37.5665&longitude=126.9780&start_date=${date}&end_date=${date}&hourly=weathercode&daily=temperature_2m_max,temperature_2m_min&timezone=Asia%2FSeoul`)).json()
    const h=d.hourly?.weathercode||[]
    return{amText:wmoText(h[9]??0),pmText:wmoText(h[15]??0),
      tmin:Math.round(d.daily?.temperature_2m_min?.[0]??0),
      tmax:Math.round(d.daily?.temperature_2m_max?.[0]??0)}
  }catch{return null}
}

/* ─── 전년 동일 요일 ─── */
function sameWdPrevYear(dateStr:string):string{
  const d=new Date(dateStr), dow=d.getDay()
  const py=new Date(d.getFullYear()-1,d.getMonth(),d.getDate())
  let diff=dow-py.getDay(); if(diff>3)diff-=7; if(diff<-3)diff+=7
  py.setDate(py.getDate()+diff); return py.toISOString().slice(0,10)
}

/* ─── 비교표 ─── */
interface CE{date:string;dow:string;cnt:number;rev:number;perCap:number}
interface CD{prevWeek:CE;prevYear:CE;today:CE;prevYearPeriod:CE}
function mkCE(date:string,cnt:number,rev:number):CE{
  const d=new Date(date)
  return{date,dow:DOW[d.getDay()]+'요일',cnt,rev,perCap:cnt>0?Math.round(rev/cnt):0}
}

/* ─── Revenue fetch ─── */
async function fetchRevenue(from:string,to:string,tok:Tok,hier:Hier):Promise<PRow[]>{
  const data=await apiCall(
    `/statistics/product/product/revenue/lambda/date?from=${from}&to=${to}&storeIdList=1&isWithTargetCartLine=true`,
    {},tok)
  return flattenRevenue(data,hier)
}
function daySummary(rows:PRow[],date:string):{cnt:number;rev:number}{
  const dm=buildDM(rows,[date])
  return{cnt:tkCntDay(dm,date),rev:dayRev(dm,date)}
}
function periodSummary(rows:PRow[],from:string,to:string):{cnt:number;rev:number}{
  const dates:string[]=[]
  for(const d=new Date(from);d<=new Date(to);d.setDate(d.getDate()+1))dates.push(d.toISOString().slice(0,10))
  const dm=buildDM(rows,dates)
  return{cnt:dates.reduce((s,dt)=>s+tkCntDay(dm,dt),0),rev:dates.reduce((s,dt)=>s+dayRev(dm,dt),0)}
}

/* ─── 스타일 ─── */
const BG='#0f172a',CARD='#16213e',BORDER='#1e293b',MUTED='#475569',DIM='#64748b',TEXT='#e2e8f0'
const GREEN='#4ade80',RED='#f87171',AMB='#f59e0b',CYAN='#22d3ee'
function cs(right=true,bold=false,color?:string,bg?:string):React.CSSProperties{
  return{padding:'4px 8px',fontSize:11,textAlign:right?'right':'left',
    borderBottom:`1px solid ${BORDER}`,whiteSpace:'nowrap',
    fontWeight:bold?700:400,color:color||TEXT,background:bg||'transparent',
    fontVariantNumeric:'tabular-nums'}
}

/* ══════════════════════════════════════ */
export default function App(){
  const [tok,setTok]=useState<Tok|null>(loadTok)
  const [email,setEmail]=useState(''); const [pw,setPw]=useState('')
  const [loginErr,setLoginErr]=useState(''); const [loginLoading,setLoginLoading]=useState(false)

  const {y:iy,m:im,d:id}=nowYMD()
  const [year,setYear]=useState(iy); const [month,setMonth]=useState(im); const [endDay,setEndDay]=useState(id)

  const [rows,setRows]=useState<PRow[]>([])
  const [dates,setDates]=useState<string[]>([])       // 1일~endDay 전체 (누계 계산용)
  const [dm,setDm]=useState<DM>({})
  const [compare,setCompare]=useState<CD|null>(null)
  const [wx,setWx]=useState<Wx|null>(null)
  const [couple,setCouple]=useState(0); const [foreign,setForeign]=useState(0)
  const [fetching,setFetching]=useState(false)
  const [fetchErr,setFetchErr]=useState('')
  const [showCatDebug,setShowCatDebug]=useState(false)
  const [rawSnippet,setRawSnippet]=useState('')
  // 카테고리 디버그용: {catId, catName, top, mid, sub, mappedTo, sampleProducts}[]
  const [catDebugInfo,setCatDebugInfo]=useState<{catId:string;catName:string;top:string;mid:string;sub:string;mappedTo:string;products:string[]}[]>([])

  /* ── 로그인 ── */
  const login=async(e:React.FormEvent)=>{
    e.preventDefault(); setLoginErr(''); setLoginLoading(true)
    try{
      const data=await apiCall('/authenticate/auth/login',{method:'POST',
        body:JSON.stringify({email,password:pw,enterpriseHash:'7084676'})})
      const t=extractTok(data as Record<string,unknown>)
      if(!t.access)throw new Error('토큰 없음. 응답: '+JSON.stringify(data).slice(0,300))
      saveTok(t); setTok(t)
    }catch(err){setLoginErr(String(err instanceof Error?err.message:err))}
    finally{setLoginLoading(false)}
  }

  /* ── 전체 조회 ── */
  const fetchAll=useCallback(async(y:number,m:number,ed:number,t:Tok)=>{
    setFetchErr(''); setFetching(true)
    setRows([]); setDates([]); setDm({}); setCompare(null); setWx(null)
    const from=ds(y,m,1), to=ds(y,m,ed)
    try{
      const catData=await apiCall('/product/category/all',{},t).catch(()=>({}))
      const hier=buildHier(parseCatArr(catData))

      const mainRows=await fetchRevenue(from,to,t,hier)
      setRawSnippet(`rows:${mainRows.length}, from:${from}, to:${to}`)
      if(mainRows.length===0){setFetchErr('데이터 없음');return}

      const dsArr:string[]=[]
      for(let d=1;d<=ed;d++)dsArr.push(ds(y,m,d))
      const dailyMap=buildDM(mainRows,dsArr)
      setRows(mainRows); setDates(dsArr); setDm(dailyMap)

      /* 2030·외국인 (당일) - 입장통계 카테고리 기준 */
      const todayStr=to
      const cntOnDay=(rows:PRow[],dt:string)=>rows.reduce((s,r)=>s+(r.daily.find(d=>d.date===dt)?.cnt||0),0)
      const statRows=mainRows.filter(r=>r.catName==='입장통계')
      setCouple(cntOnDay(statRows.filter(r=>r.name.includes('커플')||r.name.includes('친구')||r.name.includes('2030')),todayStr))
      setForeign(cntOnDay(statRows.filter(r=>r.name.toLowerCase().includes('nice to meet')||r.name.includes('외국인 방문객')),todayStr))

      /* 비교표 */
      const pwDate=new Date(todayStr); pwDate.setDate(pwDate.getDate()-7)
      const pwStr=pwDate.toISOString().slice(0,10)
      const pyWdStr=sameWdPrevYear(todayStr)
      const pyFrom=`${y-1}-${String(m).padStart(2,'0')}-01`
      const pyTo=`${y-1}-${String(m).padStart(2,'0')}-${String(ed).padStart(2,'0')}`

      const pwInRange=pwStr>=from&&pwStr<=to
      const [pyWdRows,pyPRows,pwExtra]=await Promise.all([
        fetchRevenue(pyWdStr,pyWdStr,t,hier).catch(()=>[] as PRow[]),
        fetchRevenue(pyFrom,pyTo,t,hier).catch(()=>[] as PRow[]),
        pwInRange?Promise.resolve(null as PRow[]|null):fetchRevenue(pwStr,pwStr,t,hier).catch(()=>[] as PRow[]),
      ])
      const pwSrc=pwInRange?mainRows:(pwExtra||[])
      const pw=daySummary(pwSrc,pwStr)
      const td=daySummary(mainRows,todayStr)
      const py=daySummary(pyWdRows,pyWdStr)
      const pyP=periodSummary(pyPRows,pyFrom,pyTo)
      setCompare({
        prevWeek:mkCE(pwStr,pw.cnt,pw.rev),prevYear:mkCE(pyWdStr,py.cnt,py.rev),
        today:mkCE(todayStr,td.cnt,td.rev),prevYearPeriod:mkCE(pyTo,pyP.cnt,pyP.rev),
      })

      fetchWx(todayStr).then(setWx)
    }catch(err){
      const msg=String(err instanceof Error?err.message:err)
      if(msg.includes('401')&&t.refresh){
        try{
          const nd=await apiCall('/authenticate/auth/token/reissue',{method:'POST',body:JSON.stringify({refreshToken:t.refresh})},t)
          const nt=extractTok(nd as Record<string,unknown>); saveTok(nt); setTok(nt)
          await fetchAll(y,m,ed,nt)
        }catch{clearTok();setTok(null)}
      }else setFetchErr(msg)
    }finally{setFetching(false)}
  },[])

  /* ── 집계 (렌더) ── */
  const todayStr = ds(year,month,endDay)
  const todayD   = (key:CK)=>dm[todayStr]?.[key]||{cnt:0,rev:0}
  const cumD     = (key:CK)=>catSum(dm,dates,key)
  const todayTkCnt = tkCntDay(dm,todayStr)
  const cumTkCnt   = dates.reduce((s,dt)=>s+tkCntDay(dm,dt),0)
  const todayTotal = dayRev(dm,todayStr)
  const cumTotal   = dates.reduce((s,dt)=>s+dayRev(dm,dt),0)
  const dataReady  = rows.length>0&&dates.length>0

  /* 객단가 */
  const perCap=(rev:number,cnt:number)=>cnt>0?Math.round(rev/cnt):0
  const PC_ITEMS=[
    {label:'입장매출',  todayRev:grpSum(dm,[todayStr],'입장권').rev, cumRev:grpSum(dm,dates,'입장권').rev},
    {label:'식음료',    todayRev:todayD('식음료').rev, cumRev:cumD('식음료').rev},
    {label:'상품샵',    todayRev:todayD('상품샵').rev, cumRev:cumD('상품샵').rev},
    {label:'먹이판매',  todayRev:todayD('먹이판매').rev, cumRev:cumD('먹이판매').rev},
    {label:'부대매출',  todayRev:todayD('부대매출').rev, cumRev:cumD('부대매출').rev},
    {label:'TOTAL',    todayRev:todayTotal, cumRev:cumTotal},
  ]

  /* ── 엑셀 ── */
  const dlXlsx=()=>{
    if(!rows.length)return
    const wb=XLSX.utils.book_new()
    type C=string|number|null
    const aoa:C[][]=[]
    const row=(...c:C[])=>aoa.push(c)
    const dowStr=(dateStr:string)=>{const d=new Date(dateStr);return`${dateStr.slice(5).replace('-','/')}(${DOW[d.getDay()]})`}

    row(`■${year}년 ${month}월 주렁주렁 영등포점 일일 매출`); row(null)
    row('주렁주렁 영등포 타임스퀘어점',null,'당일',null,'월누계',null)
    row('구분','소분류',dowStr(todayStr),'',`${month}/1~${month}/${endDay}`,'')
    row('','','방문객수','매출액(원)','방문객수','매출액(원)')

    const addDataRow=(c1:C,c2:C,key:CK|null,grp?:'입장권'|'MD')=>{
      const td:DD=key?todayD(key):grp?
        CATS.filter(c=>c.grp===grp).reduce((s,{key:k})=>({cnt:s.cnt+todayD(k).cnt,rev:s.rev+todayD(k).rev}),{cnt:0,rev:0})
        :{cnt:0,rev:0}
      const cd:DD=key?cumD(key):grp?
        CATS.filter(c=>c.grp===grp).reduce((s,{key:k})=>({cnt:s.cnt+cumD(k).cnt,rev:s.rev+cumD(k).rev}),{cnt:0,rev:0})
        :{cnt:0,rev:0}
      row(c1,c2,td.cnt||null,td.rev||null,cd.cnt||null,cd.rev||null)
    }
    row('입장권',null)
    addDataRow('','현장발권','현장발권'); addDataRow('','무료 입장객','무료입장')
    addDataRow('','온라인발권','온라인발권'); addDataRow('','단체매출','단체매출')
    addDataRow('','TOTAL',null,'입장권'); row(null)
    row('MD매출',null)
    addDataRow('','식음료','식음료'); addDataRow('','상품샵','상품샵')
    addDataRow('','먹이판매','먹이판매'); addDataRow('','부대매출','부대매출')
    addDataRow('','TOTAL',null,'MD'); row(null)
    row('TOTAL',null,todayTkCnt||null,todayTotal||null,cumTkCnt||null,cumTotal||null); row(null)

    // 객단가
    row('객단가','',`${month}/${endDay} 당일`,'','월누계','')
    row('','','객단가(원)','비율(%)','객단가(원)','비율(%)')
    PC_ITEMS.forEach(item=>{
      const tdPC=perCap(item.todayRev,todayTkCnt)
      const cdPC=perCap(item.cumRev,cumTkCnt)
      const tdPct=todayTotal>0?item.todayRev/todayTotal:0
      const cdPct=cumTotal>0?item.cumRev/cumTotal:0
      row('',item.label,tdPC||null,tdPct||null,cdPC||null,cdPct||null)
    }); row(null)

    // 날씨
    if(wx){
      row('날씨'); row('',`${month}/${endDay}`,wx.amText,wx.pmText,`${wx.tmin}°~${wx.tmax}°C`)
      row(null)
    }
    // 방문객 비중
    if(couple>0||foreign>0){
      row('방문객 비중','',`${month}/${endDay} 당일`)
      if(couple>0)row('','2030(커플)',couple)
      if(foreign>0)row('','외국인',foreign); row(null)
    }
    // 비교표
    if(compare){
      row('전주比 및 전년比 입장객수/매출액 비교 (동기간)')
      row('구분','전주','','전년','','당일','','전년 동기간 누계','','전주비','전년비','전년동기간')
      row('',compare.prevWeek.date,'',compare.prevYear.date,'',compare.today.date,'',compare.prevYearPeriod.date)
      row('',compare.prevWeek.dow,'',compare.prevYear.dow,'',compare.today.dow,'','입객/매출')
      const pct=(a:number,b:number)=>b>0?(a-b)/b:null
      const{prevWeek:pw,prevYear:py,today:td,prevYearPeriod:pyp}=compare
      row('입장객수',pw.cnt||null,'',py.cnt||null,'',td.cnt||null,'',pyp.cnt||null,'',pct(td.cnt,pw.cnt),pct(td.cnt,py.cnt),pct(td.cnt,pyp.cnt))
      row('매출액(원)',pw.rev||null,'',py.rev||null,'',td.rev||null,'',pyp.rev||null,'',pct(td.rev,pw.rev),pct(td.rev,py.rev),pct(td.rev,pyp.rev))
      row('객단가(원)',pw.perCap||null,'',py.perCap||null,'',td.perCap||null,'',pyp.perCap||null,'',pct(td.perCap,pw.perCap),pct(td.perCap,py.perCap),pct(td.perCap,pyp.perCap))
    }

    const ws=XLSX.utils.aoa_to_sheet(aoa)
    ws['!cols']=[{wch:8},{wch:10},{wch:8},{wch:12},{wch:8},{wch:12}]
    XLSX.utils.book_append_sheet(wb,ws,`${year}년 ${month}월`)
    const yy=String(year).slice(-2),mm=String(month).padStart(2,'0'),dd=String(endDay).padStart(2,'0')
    XLSX.writeFile(wb,`영등포_일일매출공유_${yy}${mm}${dd}.xlsx`)
  }

  /* ── 로그인 화면 ── */
  if(!tok)return(
    <div style={{minHeight:'100vh',background:BG,display:'flex',alignItems:'center',justifyContent:'center',fontFamily:"'맑은 고딕','Malgun Gothic',sans-serif"}}>
      <div style={{background:CARD,borderRadius:16,padding:'44px 40px',width:360,boxShadow:'0 24px 64px rgba(0,0,0,.6)'}}>
        <div style={{textAlign:'center',marginBottom:28}}>
          <div style={{fontSize:36,marginBottom:8}}>🐾</div>
          <div style={{fontSize:10,color:GREEN,letterSpacing:2,marginBottom:4}}>주렁주렁 영등포 타임스퀘어점</div>
          <div style={{fontSize:18,fontWeight:700}}>일일매출 대시보드</div>
          <div style={{fontSize:11,color:DIM,marginTop:4}}>KinderLabs 계정으로 로그인</div>
        </div>
        <form onSubmit={login}>
          {([['이메일',email,setEmail,'email','admin@example.com'],['비밀번호',pw,setPw,'password','••••••••']] as [string,string,(v:string)=>void,string,string][]).map(([lb,val,set,type,ph])=>(
            <div key={lb} style={{marginBottom:14}}>
              <label style={{fontSize:11,color:DIM,display:'block',marginBottom:5}}>{lb}</label>
              <input type={type} value={val} onChange={e=>set(e.target.value)} placeholder={ph} required
                style={{width:'100%',background:BG,border:`1px solid ${BORDER}`,borderRadius:8,padding:'10px 12px',color:TEXT,fontSize:13,outline:'none',boxSizing:'border-box'}}/>
            </div>
          ))}
          {loginErr&&<div style={{background:'#2d1515',color:RED,fontSize:11,padding:'9px 12px',borderRadius:7,marginBottom:14,whiteSpace:'pre-wrap'}}>{loginErr}</div>}
          <button type="submit" disabled={loginLoading}
            style={{width:'100%',background:loginLoading?MUTED:GREEN,color:BG,fontWeight:700,fontSize:14,border:'none',borderRadius:8,padding:'12px 0',cursor:'pointer'}}>
            {loginLoading?'로그인 중...':'로그인'}
          </button>
        </form>
      </div>
    </div>
  )

  /* ── 대시보드 ── */
  return(
    <div style={{minHeight:'100vh',background:BG,color:TEXT,fontFamily:"'맑은 고딕','Malgun Gothic',sans-serif"}}>
      {/* 헤더 */}
      <div style={{background:'linear-gradient(135deg,#1a3a5c,#0f172a)',padding:'10px 16px',borderBottom:`1px solid ${BORDER}`,display:'flex',alignItems:'center',justifyContent:'space-between',flexWrap:'wrap',gap:8}}>
        <div>
          <div style={{fontSize:10,color:GREEN,letterSpacing:2}}>주렁주렁 영등포 타임스퀘어점</div>
          <div style={{fontSize:15,fontWeight:700,marginTop:2}}>🐾 일일매출 대시보드</div>
        </div>
        <div style={{display:'flex',alignItems:'center',gap:6,flexWrap:'wrap'}}>
          <select value={year} onChange={e=>setYear(+e.target.value)}
            style={{background:CARD,color:TEXT,border:`1px solid ${BORDER}`,borderRadius:6,padding:'5px 8px',fontSize:12}}>
            {[2024,2025,2026,2027].map(y=><option key={y} value={y}>{y}년</option>)}
          </select>
          <select value={month} onChange={e=>setMonth(+e.target.value)}
            style={{background:CARD,color:TEXT,border:`1px solid ${BORDER}`,borderRadius:6,padding:'5px 8px',fontSize:12}}>
            {Array.from({length:12},(_,i)=>i+1).map(m=><option key={m} value={m}>{m}월</option>)}
          </select>
          <select value={endDay} onChange={e=>setEndDay(+e.target.value)}
            style={{background:CARD,color:TEXT,border:`1px solid ${BORDER}`,borderRadius:6,padding:'5px 8px',fontSize:12}}>
            {Array.from({length:daysInMonth(year,month)},(_,i)=>i+1).map(d=><option key={d} value={d}>{d}일</option>)}
          </select>
          <button onClick={()=>tok&&fetchAll(year,month,endDay,tok)} disabled={fetching}
            style={{background:fetching?MUTED:GREEN,color:BG,fontWeight:700,fontSize:12,border:'none',borderRadius:6,padding:'7px 14px',cursor:'pointer'}}>
            {fetching?'⏳ 조회중':'🔍 조회'}
          </button>
          {dataReady&&(
            <button onClick={dlXlsx}
              style={{background:'#1e3a5f',color:GREEN,fontSize:12,border:`1px solid ${GREEN}44`,borderRadius:6,padding:'7px 12px',cursor:'pointer'}}>
              📥 엑셀
            </button>
          )}
          <button onClick={()=>{clearTok();setTok(null)}}
            style={{background:'transparent',color:DIM,fontSize:11,border:`1px solid ${BORDER}`,borderRadius:6,padding:'6px 10px',cursor:'pointer'}}>
            로그아웃
          </button>
        </div>
      </div>

      <div style={{maxWidth:900,margin:'0 auto',padding:'12px 14px 60px'}}>
        {fetchErr&&<div style={{background:'#2d1515',color:RED,fontSize:12,padding:'10px 14px',borderRadius:8,marginBottom:10,whiteSpace:'pre-wrap'}}>⚠️ {fetchErr}</div>}

        {/* 요약 카드 */}
        {dataReady&&(
          <div style={{display:'grid',gridTemplateColumns:'repeat(4,1fr)',gap:8,marginBottom:12}}>
            {[
              {e:'🎟',lb:'입장객',val:N(todayTkCnt)+'명',sub:'누계 '+N(cumTkCnt)+'명'},
              {e:'💵',lb:'당일 매출',val:N(todayTotal)+'원',sub:'누계 '+N(cumTotal)+'원'},
              {e:'☕',lb:'식음료',val:N(todayD('식음료').rev)+'원',sub:'누계 '+N(cumD('식음료').rev)+'원'},
              {e:'🛍',lb:'상품샵',val:N(todayD('상품샵').rev)+'원',sub:'누계 '+N(cumD('상품샵').rev)+'원'},
            ].map((c,i)=>(
              <div key={i} style={{background:CARD,borderRadius:10,padding:'10px 14px'}}>
                <div style={{fontSize:10,color:DIM,marginBottom:4}}>{c.e} {c.lb}</div>
                <div style={{fontSize:15,fontWeight:700,marginBottom:2}}>{c.val}</div>
                <div style={{fontSize:10,color:'#94a3b8'}}>{c.sub}</div>
              </div>
            ))}
          </div>
        )}

        {/* 메인 테이블: 당일 + 월누계 */}
        {dataReady&&(()=>{
          const dow=new Date(todayStr).getDay()
          const isWE=dow===0||dow===6
          const tHeader=(label:string,color:string,bg:string)=>(
            <th colSpan={2} style={{padding:'6px 10px',textAlign:'center',
              borderBottom:`1px solid ${BORDER}`,borderLeft:`1px solid ${BORDER}33`,
              color,background:bg,fontSize:11,fontWeight:700}}>{label}</th>
          )
          const subH=(label:string,color:string)=>(
            <th style={{...cs(),color,fontSize:10,borderLeft:`1px solid ${BORDER}22`}}>{label}</th>
          )
          const dataCell=(cnt:number,rev:number,cntColor=DIM,revColor=TEXT)=>(
            <>
              <td style={{...cs(),color:cntColor,borderLeft:`1px solid ${BORDER}22`}}>{cnt>0?N(cnt):'-'}</td>
              <td style={{...cs(),color:revColor}}>{rev>0?N(rev):'-'}</td>
            </>
          )
          const totalCell=(cnt:number,rev:number,revColor=GREEN)=>(
            <>
              <td style={{...cs(),color:DIM,fontWeight:700,borderLeft:`1px solid ${BORDER}22`}}>{cnt>0?N(cnt):'-'}</td>
              <td style={{...cs(),color:revColor,fontWeight:700}}>{rev>0?N(rev):'-'}</td>
            </>
          )
          const tkKeys:CK[]=['현장발권','무료입장','온라인발권','단체매출']
          const mdKeys:CK[]=['식음료','상품샵','먹이판매','부대매출']
          const tkDay=tkKeys.reduce((s,k)=>({cnt:s.cnt+todayD(k).cnt,rev:s.rev+todayD(k).rev}),{cnt:0,rev:0})
          const mdDay=mdKeys.reduce((s,k)=>({cnt:s.cnt+todayD(k).cnt,rev:s.rev+todayD(k).rev}),{cnt:0,rev:0})
          const tkCum=tkKeys.reduce((s,k)=>({cnt:s.cnt+cumD(k).cnt,rev:s.rev+cumD(k).rev}),{cnt:0,rev:0})
          const mdCum=mdKeys.reduce((s,k)=>({cnt:s.cnt+cumD(k).cnt,rev:s.rev+cumD(k).rev}),{cnt:0,rev:0})
          return(
            <div style={{background:CARD,borderRadius:10,overflow:'hidden',marginBottom:10}}>
              <div style={{padding:'8px 14px',borderBottom:`1px solid ${BORDER}`,fontSize:12,fontWeight:700,color:GREEN}}>
                📋 {year}년 {month}월 {endDay}일 ({DOW[dow]}요일) 매출
                <span style={{fontSize:10,color:DIM,fontWeight:400,marginLeft:8}}>당일 + {month}/1~{month}/{endDay} 누계</span>
              </div>
              <div style={{overflowX:'auto'}}>
                <table style={{borderCollapse:'collapse',fontSize:11,width:'100%'}}>
                  <thead>
                    <tr>
                      <th rowSpan={2} style={{...cs(false),padding:'5px 8px',color:DIM,minWidth:55,background:'#1a3a5c',position:'sticky',left:0,zIndex:3,verticalAlign:'middle'}}>구분</th>
                      <th rowSpan={2} style={{...cs(false),color:DIM,minWidth:70,background:'#1a3a5c',verticalAlign:'middle'}}>소분류</th>
                      {tHeader(`당일 ${month}/${endDay} (${isWE?'🔵':''}${DOW[dow]}요일)`,isWE?'#93c5fd':'#e2e8f0','#1a3a5c')}
                      {tHeader(`월누계 ${month}/1~${month}/${endDay}`,GREEN,'#162a20')}
                    </tr>
                    <tr style={{background:'#162032'}}>
                      {subH('방문객',DIM)}<th style={{...cs(),color:DIM,fontSize:10}}>매출액</th>
                      {subH('방문객',GREEN)}<th style={{...cs(),color:GREEN,fontSize:10}}>매출액</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr style={{background:'#1a2d40'}}>
                      <td colSpan={6} style={{...cs(false),color:CYAN,fontWeight:700,padding:'4px 10px',position:'sticky',left:0,background:'#1a2d40'}}>▶ 입장권</td>
                    </tr>
                    {CATS.filter(c=>c.grp==='입장권').map(({key,label})=>(
                      <tr key={key}>
                        <td style={{...cs(false),position:'sticky',left:0,background:CARD,zIndex:1}}></td>
                        <td style={{...cs(false),color:CYAN}}>{label}</td>
                        {dataCell(todayD(key).cnt,todayD(key).rev)}
                        {dataCell(cumD(key).cnt,cumD(key).rev,DIM,TEXT)}
                      </tr>
                    ))}
                    <tr style={{background:'#1a2a3a'}}>
                      <td style={{...cs(false),position:'sticky',left:0,background:'#1a2a3a',zIndex:1,fontWeight:700,color:GREEN}}>입장권 계</td>
                      <td style={{...cs(false)}}></td>
                      {totalCell(tkDay.cnt,tkDay.rev)}
                      {totalCell(tkCum.cnt,tkCum.rev)}
                    </tr>
                    <tr style={{background:'#1a2d20'}}>
                      <td colSpan={6} style={{...cs(false),color:AMB,fontWeight:700,padding:'4px 10px',position:'sticky',left:0,background:'#1a2d20'}}>▶ MD 매출</td>
                    </tr>
                    {CATS.filter(c=>c.grp==='MD').map(({key,label})=>(
                      <tr key={key}>
                        <td style={{...cs(false),position:'sticky',left:0,background:CARD,zIndex:1}}></td>
                        <td style={{...cs(false),color:AMB}}>{label}</td>
                        {dataCell(todayD(key).cnt,todayD(key).rev)}
                        {dataCell(cumD(key).cnt,cumD(key).rev,DIM,TEXT)}
                      </tr>
                    ))}
                    <tr style={{background:'#1a2a1a'}}>
                      <td style={{...cs(false),position:'sticky',left:0,background:'#1a2a1a',zIndex:1,fontWeight:700,color:AMB}}>MD 계</td>
                      <td style={{...cs(false)}}></td>
                      {totalCell(mdDay.cnt,mdDay.rev,AMB)}
                      {totalCell(mdCum.cnt,mdCum.rev,AMB)}
                    </tr>
                    <tr style={{background:'#1a1a2a'}}>
                      <td style={{...cs(false),position:'sticky',left:0,background:'#1a1a2a',zIndex:1,fontWeight:700,color:GREEN}}>TOTAL</td>
                      <td style={{...cs(false)}}></td>
                      <td style={{...cs(),borderLeft:`1px solid ${BORDER}22`,color:DIM}}>-</td>
                      <td style={{...cs(),fontWeight:700,color:GREEN}}>{N(todayTotal)}</td>
                      <td style={{...cs(),borderLeft:`1px solid ${BORDER}22`,color:DIM}}>-</td>
                      <td style={{...cs(),fontWeight:700,color:GREEN}}>{N(cumTotal)}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          )
        })()}

        {/* 객단가 섹션 */}
        {dataReady&&(
          <div style={{background:CARD,borderRadius:10,overflow:'hidden',marginBottom:10}}>
            <div style={{padding:'8px 14px',borderBottom:`1px solid ${BORDER}`,fontSize:12,fontWeight:700,color:'#94a3b8'}}>
              💰 객단가 (입장객 1인당 평균 소비)
            </div>
            <table style={{borderCollapse:'collapse',fontSize:11,width:'100%'}}>
              <thead>
                <tr style={{background:'#1a2d40'}}>
                  <th style={{...cs(false),color:DIM,minWidth:80}}>구분</th>
                  <th style={{...cs(),color:DIM}}>당일 객단가</th>
                  <th style={{...cs(),color:DIM}}>당일 비율</th>
                  <th style={{...cs(),color:GREEN}}>누계 객단가</th>
                  <th style={{...cs(),color:GREEN}}>누계 비율</th>
                </tr>
              </thead>
              <tbody>
                {PC_ITEMS.map((item,i)=>{
                  const tdPC=perCap(item.todayRev,todayTkCnt)
                  const cdPC=perCap(item.cumRev,cumTkCnt)
                  const tdPct=todayTotal>0?(item.todayRev/todayTotal*100):0
                  const cdPct=cumTotal>0?(item.cumRev/cumTotal*100):0
                  const isTotal=item.label==='TOTAL'
                  return(
                    <tr key={i} style={{background:isTotal?'#1a1a2a':'transparent',borderBottom:`1px solid ${BORDER}`}}>
                      <td style={{...cs(false),fontWeight:isTotal?700:400,color:isTotal?GREEN:TEXT}}>{item.label}</td>
                      <td style={{...cs(),fontWeight:isTotal?700:400,color:isTotal?GREEN:TEXT}}>{tdPC>0?N(tdPC)+'원':'-'}</td>
                      <td style={{...cs(),color:DIM}}>{tdPct>0?tdPct.toFixed(1)+'%':'-'}</td>
                      <td style={{...cs(),fontWeight:isTotal?700:400,color:isTotal?GREEN:TEXT}}>{cdPC>0?N(cdPC)+'원':'-'}</td>
                      <td style={{...cs(),color:DIM}}>{cdPct>0?cdPct.toFixed(1)+'%':'-'}</td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* 방문객 비중 + 날씨 */}
        {dataReady&&(couple>0||foreign>0||wx)&&(
          <div style={{display:'grid',gridTemplateColumns:(couple>0||foreign>0)&&wx?'1fr 1fr':'1fr',gap:8,marginBottom:10}}>
            {(couple>0||foreign>0)&&(
              <div style={{background:CARD,borderRadius:10,padding:'10px 14px'}}>
                <div style={{fontSize:11,fontWeight:700,color:'#94a3b8',marginBottom:8}}>👥 방문객 비중 (당일)</div>
                <div style={{display:'flex',gap:20}}>
                  {couple>0&&<div><div style={{fontSize:10,color:DIM}}>2030 (커플)</div><div style={{fontSize:18,fontWeight:700}}>{N(couple)}명</div><div style={{fontSize:10,color:DIM}}>{todayTkCnt>0?((couple/todayTkCnt)*100).toFixed(1)+'%':''}</div></div>}
                  {foreign>0&&<div><div style={{fontSize:10,color:DIM}}>외국인</div><div style={{fontSize:18,fontWeight:700}}>{N(foreign)}명</div><div style={{fontSize:10,color:DIM}}>{todayTkCnt>0?((foreign/todayTkCnt)*100).toFixed(1)+'%':''}</div></div>}
                </div>
              </div>
            )}
            {wx&&(
              <div style={{background:CARD,borderRadius:10,padding:'10px 14px'}}>
                <div style={{fontSize:11,fontWeight:700,color:'#94a3b8',marginBottom:8}}>🌤 날씨 ({month}/{endDay})</div>
                <div style={{display:'flex',gap:20}}>
                  <div><div style={{fontSize:10,color:DIM}}>오전</div><div style={{fontSize:16,fontWeight:700}}>{wx.amText}</div></div>
                  <div><div style={{fontSize:10,color:DIM}}>오후</div><div style={{fontSize:16,fontWeight:700}}>{wx.pmText}</div></div>
                  <div><div style={{fontSize:10,color:DIM}}>기온</div><div style={{fontSize:16,fontWeight:700}}>{wx.tmin}°~{wx.tmax}°C</div></div>
                </div>
              </div>
            )}
          </div>
        )}

        {/* 비교표 */}
        {compare&&(
          <div style={{background:CARD,borderRadius:10,padding:'12px 14px',marginBottom:10}}>
            <div style={{fontSize:12,fontWeight:700,color:GREEN,marginBottom:10}}>
              📊 전주比 전년比 – {month}/{endDay} ({DOW[new Date(compare.today.date).getDay()]}요일) 기준
            </div>
            <table style={{borderCollapse:'collapse',fontSize:11,width:'100%'}}>
              <thead>
                <tr style={{background:'#1a2d40'}}>
                  {['구분','전주','전년','당일','전년 동기간 누계','전주비','전년비','전년동기간'].map((h,i)=>(
                    <th key={i} style={{padding:'6px 10px',textAlign:i===0?'left':'right',color:DIM,borderBottom:`1px solid ${BORDER}`,fontSize:10,whiteSpace:'nowrap'}}>{h}</th>
                  ))}
                </tr>
                <tr style={{background:'#162032'}}>
                  <td style={{padding:'2px 10px',fontSize:9,color:DIM}}></td>
                  {[compare.prevWeek,compare.prevYear,compare.today,compare.prevYearPeriod].map((e,i)=>(
                    <td key={i} style={{padding:'2px 10px',textAlign:'right',fontSize:9,color:DIM}}>{e.date} {e.dow}</td>
                  ))}
                  <td colSpan={3}></td>
                </tr>
              </thead>
              <tbody>
                {(['cnt','rev','perCap'] as const).map(k=>{
                  const labels:{cnt:string;rev:string;perCap:string}={cnt:'입장객수',rev:'매출액(원)',perCap:'객단가(원)'}
                  const{prevWeek:pw,prevYear:py,today:td,prevYearPeriod:pyp}=compare
                  const pct=(a:number,b:number)=>b>0?PT((a-b)/b):'-'
                  const pcol=(a:number,b:number):string=>b>0?(a>=b?GREEN:RED):TEXT
                  return(
                    <tr key={k} style={{borderBottom:`1px solid ${BORDER}`}}>
                      <td style={{padding:'6px 10px',fontWeight:600}}>{labels[k]}</td>
                      <td style={{padding:'6px 10px',textAlign:'right'}}>{N(pw[k])}</td>
                      <td style={{padding:'6px 10px',textAlign:'right'}}>{N(py[k])}</td>
                      <td style={{padding:'6px 10px',textAlign:'right',fontWeight:700,color:GREEN}}>{N(td[k])}</td>
                      <td style={{padding:'6px 10px',textAlign:'right'}}>{N(pyp[k])}</td>
                      <td style={{padding:'6px 10px',textAlign:'right',color:pcol(td[k],pw[k])}}>{pct(td[k],pw[k])}</td>
                      <td style={{padding:'6px 10px',textAlign:'right',color:pcol(td[k],py[k])}}>{pct(td[k],py[k])}</td>
                      <td style={{padding:'6px 10px',textAlign:'right',color:pcol(td[k],pyp[k])}}>{pct(td[k],pyp[k])}</td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* 카테고리 매핑 디버그 (상품샵 오분류 확인용) */}
        {dataReady&&(
          <div style={{marginBottom:10}}>
            <button onClick={()=>setShowCatDebug(v=>!v)}
              style={{background:'transparent',color:MUTED,fontSize:10,border:`1px solid ${BORDER}`,borderRadius:5,padding:'3px 10px',cursor:'pointer'}}>
              {showCatDebug?'🔼 카테고리 매핑 숨기기':'🔽 카테고리 매핑 확인 (상품샵 오분류 체크)'}
            </button>
            {showCatDebug&&(()=>{
              const catMap: Record<string, {name:string;cnt:number}[]> = {}
              CATS.forEach(({key})=>{catMap[key]=[]})
              catMap['미분류']=[]
              rows.forEach(r=>{
                const ck=getCK(r)
                const bucket=ck||'미분류'
                if(!catMap[bucket])catMap[bucket]=[]
                if(catMap[bucket].length<10)catMap[bucket].push({name:`[${r.mid}] ${r.name}`,cnt:r.cnt})
              })
              return(
                <div style={{marginTop:6,background:'#111827',borderRadius:8,padding:10,fontSize:10}}>
                  <div style={{color:GREEN,fontWeight:700,marginBottom:8}}>📌 상품 → 카테고리 매핑 현황 (상위 10개씩)</div>
                  <div style={{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:8}}>
                    {Object.entries(catMap).map(([cat,items])=>(
                      <div key={cat} style={{background:'#1a2535',borderRadius:6,padding:'6px 8px'}}>
                        <div style={{color:cat==='미분류'?RED:AMB,fontWeight:700,marginBottom:4}}>{cat} ({items.length}+)</div>
                        {items.map((it,i)=>(
                          <div key={i} style={{color:'#94a3b8',fontSize:9,marginBottom:2,overflow:'hidden',textOverflow:'ellipsis',whiteSpace:'nowrap'}} title={it.name}>
                            {it.name}
                          </div>
                        ))}
                      </div>
                    ))}
                  </div>
                </div>
              )
            })()}
          </div>
        )}

        {/* 로딩 */}
        {fetching&&(
          <div style={{textAlign:'center',padding:48,color:DIM}}>
            <div style={{fontSize:32,marginBottom:10}}>⏳</div>
            {year}년 {month}월 {endDay}일 데이터를 불러오는 중...
          </div>
        )}

        {/* 빈 상태 */}
        {!fetching&&rows.length===0&&!fetchErr&&(
          <div style={{textAlign:'center',padding:48,color:MUTED}}>
            <div style={{fontSize:36,marginBottom:10}}>📊</div>
            날짜(년/월/일)를 선택하고 조회 버튼을 눌러주세요
          </div>
        )}

        {rawSnippet&&(
          <div style={{marginTop:4,fontSize:9,color:MUTED}}>{rawSnippet}</div>
        )}
      </div>
    </div>
  )
}
