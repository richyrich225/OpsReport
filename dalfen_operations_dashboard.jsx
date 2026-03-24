import { useState, useMemo, useRef, useCallback } from "react";

// ─── Embedded Data (extracted from your .xlsm) ───
const MEETING_SUMMARY = [
  {r:"West",props:75,leased:8339687,vacant:2071850,occ:0.801,opOcc:0.825,rolling:1458779,carry:92732,nonIos:0.363,ios:0.991,total:0.459},
  {r:"South Central",props:47,leased:6856032,vacant:2253127,occ:0.753,opOcc:0.819,rolling:606083,carry:0,nonIos:0.811,ios:"N/A",total:0.811},
  {r:"Northeast",props:19,leased:2198891,vacant:1605899,occ:0.578,opOcc:0.597,rolling:407342,carry:0,nonIos:"N/A",ios:0,total:0},
  {r:"Midwest",props:18,leased:1590282,vacant:333751,occ:0.827,opOcc:0.831,rolling:372255,carry:0,nonIos:0.920,ios:"N/A",total:0.920},
  {r:"Southeast",props:68,leased:7343387,vacant:4081346,occ:0.643,opOcc:0.723,rolling:1251056,carry:0,nonIos:0.591,ios:"N/A",total:0.591},
];
const MEETING_TOTAL = {r:"Total",props:229,leased:26328279,vacant:10345973,occ:0.718,opOcc:0.769,rolling:4095515,carry:92732,nonIos:0.679,ios:0.315,total:0.635};

const FUND_SUMMARIES = {
  "Fund V":[{r:"West",l:3861662,v:1667598,o:0.698,op:0.698,sr:376269,c:92732},{r:"South Central",l:688055,v:779291,o:0.469,op:0.560,sr:45247,c:0},{r:"Northeast",l:756485,v:364923,o:0.675,op:0.675,sr:184371,c:0},{r:"Midwest",l:606508,v:148578,o:0.803,op:0.811,sr:126370,c:0},{r:"Southeast",l:1347835,v:1888163,o:0.417,op:0.423,sr:156004,c:0}],
  "Fund IV":[{r:"West",l:1816608,v:104560,o:0.946,op:0.946,sr:416733,c:0},{r:"South Central",l:3254654,v:895564,o:0.784,op:0.784,sr:125150,c:0},{r:"Northeast",l:1051294,v:700000,o:0.600,op:0.600,sr:0,c:0},{r:"Midwest",l:153600,v:0,o:1,op:1,sr:0,c:0},{r:"Southeast",l:2639776,v:733837,o:0.782,op:0.782,sr:479019,c:0}],
  "IOS":[{r:"West",l:812530,v:299692,o:0.731,op:1,sr:279516,c:0},{r:"South Central",l:1516862,v:552019,o:0.733,op:1,sr:358311,c:0},{r:"Northeast",l:391112,v:350976,o:0.527,op:0.635,sr:222971,c:0},{r:"Midwest",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Southeast",l:1343783,v:784080,o:0.632,op:1,sr:98010,c:0}],
  "Starwood":[{r:"West",l:418494,v:0,o:1,op:1,sr:0,c:0},{r:"South Central",l:1396461,v:26253,o:0.982,op:0.982,sr:77375,c:0},{r:"Northeast",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Midwest",l:830174,v:185173,o:0.818,op:0.818,sr:245885,c:0},{r:"Southeast",l:1779482,v:365845,o:0.829,op:0.989,sr:470812,c:0}],
  "Ashrei 3.1":[{r:"West",l:109510,v:0,o:1,op:1,sr:0,c:0},{r:"South Central",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Northeast",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Midwest",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Southeast",l:111599,v:304228,o:0.268,op:0.268,sr:33930,c:0}],
  "Non Fund":[{r:"West",l:1320883,v:0,o:1,op:1,sr:386261,c:0},{r:"South Central",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Northeast",l:0,v:190000,o:0,op:0,sr:0,c:0},{r:"Midwest",l:0,v:0,o:0,op:0,sr:0,c:0},{r:"Southeast",l:120912,v:5193,o:0.959,op:0.959,sr:13281,c:0}],
};

// Key highlighted properties per fund (for Meeting Sheet detail)
const MEETING_DETAILS = [
  {fund:"Fund V",region:"Southeast",asset:"Lake Park",property:"1425 Watertower Rd",suite:"200",tenant:"VACANT",market:"Miami",officer:"Tyler McElroy",propSF:184758,tenSF:114364,occ:0.382,mv:28.5,carry:4.93,incentive:254167},
  {fund:"Fund V",region:"Southeast",asset:"Midpoint Miami Logistics Center",property:"11250 W 36 Ave",suite:"200",tenant:"VACANT",market:"Miami",officer:"Tyler McElroy",propSF:298445,tenSF:100516,occ:0.661,mv:21.5,carry:4.93,incentive:254167},
  {fund:"Fund V",region:"Southeast",asset:"Palmetto Commerce Logistics Center",property:"8100 Palmetto Commerce Pkwy",suite:"1",tenant:"VACANT",market:"Charleston",officer:"Tyler McElroy",propSF:1321840,tenSF:1323322,occ:0,mv:23.0,carry:5.92,incentive:344211,proposed:"Davis Brothers",pRent:7.5,status:"Negotiations"},
  {fund:"Fund V",region:"South Central",asset:"Frisco Logistics Center",property:"15691 FM 423",suite:"400",tenant:"VACANT",market:"Dallas",officer:"John Lettieri",propSF:159451,tenSF:32198,occ:0.176,mv:25.6,carry:6.08,incentive:336491},
  {fund:"Fund V",region:"South Central",asset:"Frisco Logistics Center",property:"16091 FM 423",suite:"100",tenant:"VACANT",market:"Dallas",officer:"John Lettieri",propSF:262354,tenSF:131177,occ:0.18,mv:26,carry:4.93,incentive:254167},
  {fund:"Fund V",region:"West",asset:"LV Logistics One",property:"Marion Dr Building 2",suite:"200",tenant:"VACANT",market:"Las Vegas",officer:"John Endres",propSF:236496,tenSF:152256,occ:0.405,mv:16.0,carry:4.93,incentive:254167},
  {fund:"Fund V",region:"West",asset:"Murphy Parkway",property:"17995 Murphy Parkway",suite:"A",tenant:"VACANT",market:"Stockton",officer:"Jeremy Hamaoui",propSF:119024,tenSF:119025,occ:0,mv:34.6,carry:8.87,incentive:59898},
  {fund:"Fund V",region:"West",asset:"Superstition Commerce Park",property:"4012 S Signal Butte Rd",suite:"300",tenant:"VACANT",market:"Phoenix",officer:"Matthew Anderson",propSF:115831,tenSF:38611,occ:0.167,mv:0,carry:2.65,incentive:5294,proposed:"Gift Health",pRent:11.76,status:"Lease Signed"},
  {fund:"Fund IV",region:"Southeast",asset:"CLT Fulfillment Center",property:"4325 Beam Road",suite:"1",tenant:"VACANT",market:"Charlotte",officer:"Tyler McElroy",propSF:58160,tenSF:58160,occ:0,mv:1.4,carry:5.92,incentive:344211},
  {fund:"Fund IV",region:"Southeast",asset:"Midpoint Florida Logistics Center",property:"640 C Fred Jones Blvd",suite:"100",tenant:"VACANT",market:"Lakeland",officer:"Tyler McElroy",propSF:474600,tenSF:474600,occ:0,mv:32.9,carry:4.93,incentive:314156},
  {fund:"Fund IV",region:"Northeast",asset:"Central Logistics Park",property:"200 Fort Motel Drive",suite:"100",tenant:"VACANT",market:"Reading",officer:"Tony Ewing",propSF:700213,tenSF:350000,occ:0.406,mv:39.1,carry:4.93,incentive:314156},
  {fund:"Fund IV",region:"South Central",asset:"Mesquite Airport II & III",property:"1305 Airport Blvd",suite:"1000",tenant:"VACANT",market:"Dallas",officer:"John Lettieri",propSF:342196,tenSF:342196,occ:0.576,mv:2.5,carry:2.40,incentive:273630},
  {fund:"Fund IV",region:"West",asset:"Markham Distribution Center",property:"212 West Markham Street",suite:"100",tenant:"VACANT",market:"Riverside",officer:"John Endres",propSF:80527,tenSF:80527,occ:0,mv:50.5,carry:4.93,incentive:314156},
  {fund:"Fund IV",region:"West",asset:"Tacoma Supply Chain Center",property:"17612 Gravel Road E",suite:"100",tenant:"World Distribution Services",market:"Seattle",officer:"Jeremy Hamaoui",propSF:303866,tenSF:303866,occ:1,mv:null,carry:3.65,incentive:800208},
];

const MAJOR_VACANCIES = {
  "Fund IV":[
    {region:"Southeast",asset:"CLT Fulfillment Center",property:"4325 Beam Road",suite:"1",tenant:"VACANT",market:"Charlotte",propSF:58160,tenSF:58160,carryPSF:7.89,carryTenant:458948,monthly:38246,downtime:9,renewal:0,expCost:344211,expPSF:5.92,highlight:false},
    {region:"Southeast",asset:"Midpoint Florida Logistics Center",property:"640 C Fred Jones Blvd",suite:"100",tenant:"VACANT",market:"Lakeland",propSF:474600,tenSF:474600,carryPSF:2.08,carryTenant:987785,monthly:82315,downtime:9,renewal:0.75,expCost:740839,expPSF:1.56,highlight:true},
    {region:"Northeast",asset:"Central Logistics Park",property:"200 Fort Motel Drive",suite:"100",tenant:"VACANT",market:"Reading",propSF:700213,tenSF:350000,carryPSF:7.41,carryTenant:2593484,monthly:216124,downtime:9,renewal:0.75,expCost:1945113,expPSF:5.56,highlight:false},
    {region:"South Central",asset:"Bergstrom Logistics Center",property:"6106 Ross Rd",suite:"200",tenant:"Four Hands, LLC",market:"Austin",propSF:234000,tenSF:117870,carryPSF:7.36,carryTenant:867185,monthly:72265,downtime:6,renewal:0.75,expCost:325194,expPSF:2.76,highlight:false},
    {region:"South Central",asset:"Mesquite Airport II & III",property:"1305 Airport Blvd",suite:"1000",tenant:"VACANT",market:"Dallas",propSF:342196,tenSF:342196,carryPSF:6.40,carryTenant:2189036,monthly:182420,downtime:6,renewal:0.75,expCost:820889,expPSF:2.40,highlight:false},
    {region:"West",asset:"Markham Distribution Center",property:"212 West Markham St",suite:"100",tenant:"VACANT",market:"Riverside",propSF:80527,tenSF:80527,carryPSF:15.72,carryTenant:1265830,monthly:105486,downtime:9,renewal:0,expCost:949372,expPSF:11.79,highlight:true},
    {region:"West",asset:"Tacoma Supply Chain Center",property:"17612 Gravel Road E",suite:"100",tenant:"World Distribution Services",market:"Seattle",propSF:303866,tenSF:303866,carryPSF:10.53,carryTenant:1478426,monthly:123202,downtime:12,renewal:0.75,expCost:1108820,expPSF:3.65,highlight:false},
  ],
  "Fund V":[
    {region:"Southeast",asset:"Palmetto Commerce Logistics Center",property:"8100 Palmetto Commerce Pkwy",suite:"1",tenant:"VACANT",market:"Charleston",propSF:1321840,tenSF:1323322,carryPSF:6.46,carryTenant:8552514,monthly:712709,downtime:12,renewal:0,expCost:8552514,expPSF:6.46,highlight:true},
    {region:"Southeast",asset:"Lake Park",property:"1425 Watertower Rd",suite:"200",tenant:"VACANT",market:"Miami",propSF:184758,tenSF:114364,carryPSF:15.38,carryTenant:1532848,monthly:127737,downtime:6,renewal:0.75,expCost:766424,expPSF:6.70,highlight:false},
    {region:"Northeast",asset:"Lumberton",property:"1800 Route 38",suite:"100",tenant:"VACANT",market:"Philadelphia",propSF:219123,tenSF:219123,carryPSF:11.74,carryTenant:2573495,monthly:214458,downtime:9,renewal:0,expCost:1930121,expPSF:8.81,highlight:true},
    {region:"South Central",asset:"Frisco Logistics Center",property:"15691 FM 423",suite:"400",tenant:"VACANT",market:"Dallas",propSF:159451,tenSF:32198,carryPSF:9.28,carryTenant:298830,monthly:24903,downtime:5,renewal:0,expCost:124513,expPSF:3.87,highlight:true},
    {region:"South Central",asset:"Frisco Logistics Center",property:"16091 FM 423",suite:"100",tenant:"VACANT",market:"Dallas",propSF:262354,tenSF:131177,carryPSF:9.03,carryTenant:1184371,monthly:98698,downtime:6,renewal:0.75,expCost:592186,expPSF:4.51,highlight:true},
    {region:"West",asset:"LV Logistics One",property:"Marion Dr Building 2",suite:"200",tenant:"VACANT",market:"Las Vegas",propSF:236496,tenSF:152256,carryPSF:8.54,carryTenant:1300917,monthly:108410,downtime:6,renewal:0,expCost:650459,expPSF:4.27,highlight:true},
    {region:"West",asset:"Murphy Parkway",property:"17995 Murphy Parkway",suite:"A",tenant:"VACANT",market:"Stockton",propSF:119024,tenSF:119025,carryPSF:10.81,carryTenant:1286565,monthly:107214,downtime:5,renewal:0.75,expCost:536069,expPSF:4.50,highlight:true},
    {region:"West",asset:"Superstition Commerce Park",property:"4021 S Binary",suite:"100",tenant:"VACANT",market:"Phoenix",propSF:188697,tenSF:188619,carryPSF:10.46,carryTenant:1972861,monthly:164405,downtime:6,renewal:0.75,expCost:986431,expPSF:5.23,highlight:false},
    {region:"West",asset:"West Jordan Logistics Center",property:"6081 West 9000 South",suite:"200",tenant:"VACANT",market:"Salt Lake City",propSF:187727,tenSF:93864,carryPSF:8.96,carryTenant:841131,monthly:70094,downtime:6,renewal:0.75,expCost:420565,expPSF:4.48,highlight:false},
  ],
};

const FUNDS = ["Fund V","Fund IV","IOS","Starwood","Ashrei 3.1","Non Fund"];
const REGIONS = ["West","South Central","Northeast","Midwest","Southeast"];

// ─── Formatters ───
const fmtN = (v,d=0) => v==null||v===""||v==="N/A"?"—":typeof v==="number"?v.toLocaleString("en-US",{maximumFractionDigits:d}):""+v;
const fmtPct = v => v==null||v===""||v==="N/A"?"—":typeof v==="number"?(v*100).toFixed(1)+"%":""+v;
const fmtDol = v => v==null||v===""?"—":typeof v==="number"?"$"+v.toLocaleString("en-US",{maximumFractionDigits:0}):""+v;
const fmtSF = v => v==null||v===""?"—":typeof v==="number"?v.toLocaleString("en-US"):""+v;

// ─── Styles ───
const colors = {
  bg: "#0f1117", card: "#181b24", cardAlt: "#1e2230", border: "#2a2f3d",
  accent: "#3b82f6", accentDim: "#1e3a5f", text: "#e2e8f0", textDim: "#8892a7",
  green: "#22c55e", red: "#ef4444", yellow: "#eab308", orange: "#f97316",
  highlight: "rgba(234,179,8,0.08)", headerBg: "#141720",
};

const baseFont = "'DM Sans', 'Segoe UI', system-ui, sans-serif";

// ─── Components ───
function SummaryTable({ data, total, title, fundLevel }) {
  const cols = fundLevel
    ? [{k:"r",l:"Region"},{k:"l",l:"Leased SF",f:fmtSF},{k:"v",l:"Vacant SF",f:fmtSF},{k:"o",l:"Occupancy",f:fmtPct},{k:"op",l:"Op Pool Occ",f:fmtPct},{k:"sr",l:"SF Rolling",f:fmtSF},{k:"c",l:"Carry Cost $/Mo",f:fmtDol}]
    : [{k:"r",l:"Region"},{k:"props",l:"Properties",f:v=>fmtN(v)},{k:"leased",l:"Leased SF",f:fmtSF},{k:"vacant",l:"Vacant SF",f:fmtSF},{k:"occ",l:"Occupancy",f:fmtPct},{k:"opOcc",l:"Op Pool Occ",f:fmtPct},{k:"rolling",l:"SF Rolling",f:fmtSF},{k:"carry",l:"Carry $/Mo",f:fmtDol},{k:"nonIos",l:"Non-IOS Ret.",f:fmtPct},{k:"ios",l:"IOS Ret.",f:fmtPct},{k:"total",l:"Total Ret.",f:fmtPct}];

  const totalRow = fundLevel ? {r:"Total",...data.reduce((a,x)=>({l:(a.l||0)+x.l,v:(a.v||0)+x.v,sr:(a.sr||0)+x.sr,c:(a.c||0)+x.c}),{})} : total;
  if (totalRow && fundLevel) {
    totalRow.o = totalRow.l / (totalRow.l + totalRow.v);
    totalRow.op = null;
  }

  return (
    <div style={{marginBottom:28}}>
      {title && <div style={{fontSize:13,fontWeight:600,color:colors.accent,marginBottom:8,textTransform:"uppercase",letterSpacing:"0.08em"}}>{title}</div>}
      <div style={{overflowX:"auto",borderRadius:8,border:`1px solid ${colors.border}`}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12.5,fontFamily:baseFont}}>
          <thead>
            <tr>{cols.map((c,i)=><th key={i} style={{padding:"10px 14px",textAlign:i===0?"left":"right",background:colors.headerBg,color:colors.textDim,fontWeight:500,fontSize:11,textTransform:"uppercase",letterSpacing:"0.06em",borderBottom:`1px solid ${colors.border}`,whiteSpace:"nowrap"}}>{c.l}</th>)}</tr>
          </thead>
          <tbody>
            {data.map((row,ri)=>(
              <tr key={ri} style={{background:ri%2===0?colors.card:colors.cardAlt}}>
                {cols.map((c,ci)=>{
                  const v = row[c.k];
                  const isOcc = c.k==="o"||c.k==="occ"||c.k==="op"||c.k==="opOcc";
                  let cl = colors.text;
                  if(isOcc && typeof v==="number") cl = v>=0.9?colors.green:v>=0.7?colors.yellow:colors.red;
                  return <td key={ci} style={{padding:"9px 14px",textAlign:ci===0?"left":"right",color:cl,borderBottom:`1px solid ${colors.border}`,whiteSpace:"nowrap"}}>{c.f?c.f(v):v}</td>;
                })}
              </tr>
            ))}
            {totalRow && (
              <tr style={{background:colors.accentDim,fontWeight:600}}>
                {cols.map((c,ci)=>{
                  const v = totalRow[c.k];
                  return <td key={ci} style={{padding:"10px 14px",textAlign:ci===0?"left":"right",color:colors.text,borderTop:`2px solid ${colors.accent}`}}>{c.f?c.f(v):v}</td>;
                })}
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function DetailTable({ data, title }) {
  const [visibleCols, setVisibleCols] = useState(["fund","asset","property","suite","tenant","market","officer","propSF","tenSF","occ","mv","carry","incentive","proposed","pRent","status"]);
  const [showConfig, setShowConfig] = useState(false);

  const allCols = [
    {k:"fund",l:"Fund"},{k:"region",l:"Region"},{k:"asset",l:"Asset"},{k:"property",l:"Property"},
    {k:"suite",l:"Suite"},{k:"tenant",l:"Tenant"},{k:"market",l:"Market"},{k:"officer",l:"Market Officer"},
    {k:"propSF",l:"Property SF",f:fmtSF},{k:"tenSF",l:"Tenant SF",f:fmtSF},{k:"occ",l:"Occupancy",f:fmtPct},
    {k:"mv",l:"Mo. Vacant",f:v=>fmtN(v,1)},{k:"carry",l:"Carry Cost",f:v=>fmtN(v,2)},{k:"incentive",l:"Incentive $",f:fmtDol},
    {k:"proposed",l:"Proposed Tenant"},{k:"pRent",l:"Prop. Rent",f:v=>fmtN(v,2)},{k:"status",l:"Status"},
  ];

  const activeCols = allCols.filter(c => visibleCols.includes(c.k));

  return (
    <div style={{marginBottom:28}}>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
        {title && <div style={{fontSize:13,fontWeight:600,color:colors.accent,textTransform:"uppercase",letterSpacing:"0.08em"}}>{title}</div>}
        <button onClick={()=>setShowConfig(!showConfig)} style={{background:colors.cardAlt,border:`1px solid ${colors.border}`,color:colors.textDim,padding:"5px 12px",borderRadius:6,cursor:"pointer",fontSize:11,fontFamily:baseFont}}>
          ⚙ Columns ({visibleCols.length}/{allCols.length})
        </button>
      </div>
      {showConfig && (
        <div style={{display:"flex",flexWrap:"wrap",gap:6,marginBottom:12,padding:12,background:colors.cardAlt,borderRadius:8,border:`1px solid ${colors.border}`}}>
          {allCols.map(c=>(
            <label key={c.k} style={{display:"flex",alignItems:"center",gap:4,fontSize:11,color:visibleCols.includes(c.k)?colors.text:colors.textDim,cursor:"pointer",padding:"3px 8px",borderRadius:4,background:visibleCols.includes(c.k)?colors.accentDim:"transparent",border:`1px solid ${visibleCols.includes(c.k)?colors.accent:colors.border}`}}>
              <input type="checkbox" checked={visibleCols.includes(c.k)} onChange={()=>setVisibleCols(prev=>prev.includes(c.k)?prev.filter(x=>x!==c.k):[...prev,c.k])} style={{display:"none"}} />
              {c.l}
            </label>
          ))}
        </div>
      )}
      <div style={{overflowX:"auto",borderRadius:8,border:`1px solid ${colors.border}`}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,fontFamily:baseFont}}>
          <thead>
            <tr>{activeCols.map((c,i)=><th key={i} style={{padding:"9px 12px",textAlign:["propSF","tenSF","occ","mv","carry","incentive","pRent"].includes(c.k)?"right":"left",background:colors.headerBg,color:colors.textDim,fontWeight:500,fontSize:10.5,textTransform:"uppercase",letterSpacing:"0.05em",borderBottom:`1px solid ${colors.border}`,whiteSpace:"nowrap",position:"sticky",top:0}}>{c.l}</th>)}</tr>
          </thead>
          <tbody>
            {data.map((row,ri)=>(
              <tr key={ri} style={{background:ri%2===0?colors.card:colors.cardAlt}}>
                {activeCols.map((c,ci)=>{
                  const v = row[c.k];
                  let cl = colors.text;
                  if(c.k==="tenant"&&v==="VACANT") cl=colors.red;
                  if(c.k==="status") cl = v==="Lease Signed"?colors.green:v==="Negotiations"?colors.yellow:v?colors.orange:colors.textDim;
                  if(c.k==="occ"&&typeof v==="number") cl=v>=0.9?colors.green:v>=0.7?colors.yellow:colors.red;
                  return <td key={ci} style={{padding:"8px 12px",textAlign:["propSF","tenSF","occ","mv","carry","incentive","pRent"].includes(c.k)?"right":"left",color:cl,borderBottom:`1px solid ${colors.border}`,whiteSpace:"nowrap",maxWidth:200,overflow:"hidden",textOverflow:"ellipsis"}}>{c.f?c.f(v):(v==null||v===""?"—":v)}</td>;
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={{fontSize:11,color:colors.textDim,marginTop:6}}>{data.length} properties</div>
    </div>
  );
}

function MajorVacancyTable({ data, fund }) {
  if (!data || data.length === 0) return <div style={{color:colors.textDim,fontSize:13,padding:20}}>No major vacancies for {fund}</div>;

  return (
    <div style={{marginBottom:28}}>
      <div style={{overflowX:"auto",borderRadius:8,border:`1px solid ${colors.border}`}}>
        <table style={{width:"100%",borderCollapse:"collapse",fontSize:12,fontFamily:baseFont}}>
          <thead>
            <tr>
              {["Region","Asset","Property","Suite","Tenant","Market","Prop SF","Tenant SF","Carry/PSF","Carry/Tenant","Monthly","Downtime","Renew%","Exp. Carry","Exp. PSF"].map((h,i)=>
                <th key={i} style={{padding:"9px 12px",textAlign:i>=6?"right":"left",background:colors.headerBg,color:colors.textDim,fontWeight:500,fontSize:10.5,textTransform:"uppercase",letterSpacing:"0.05em",borderBottom:`1px solid ${colors.border}`,whiteSpace:"nowrap"}}>{h}</th>
              )}
            </tr>
          </thead>
          <tbody>
            {data.map((row,ri)=>(
              <tr key={ri} style={{background:row.highlight?colors.highlight:ri%2===0?colors.card:colors.cardAlt}}>
                <td style={{padding:"8px 12px",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{row.region}</td>
                <td style={{padding:"8px 12px",color:colors.text,borderBottom:`1px solid ${colors.border}`,maxWidth:180,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{row.asset}</td>
                <td style={{padding:"8px 12px",color:colors.text,borderBottom:`1px solid ${colors.border}`,maxWidth:180,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{row.property}</td>
                <td style={{padding:"8px 12px",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{row.suite}</td>
                <td style={{padding:"8px 12px",color:row.tenant==="VACANT"?colors.red:colors.text,borderBottom:`1px solid ${colors.border}`,maxWidth:200,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{row.tenant}</td>
                <td style={{padding:"8px 12px",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{row.market}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{fmtSF(row.propSF)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{fmtSF(row.tenSF)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{fmtN(row.carryPSF,2)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{fmtDol(row.carryTenant)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{fmtDol(row.monthly)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{row.downtime}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.text,borderBottom:`1px solid ${colors.border}`}}>{fmtPct(row.renewal)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.orange,fontWeight:600,borderBottom:`1px solid ${colors.border}`}}>{fmtDol(row.expCost)}</td>
                <td style={{padding:"8px 12px",textAlign:"right",color:colors.orange,fontWeight:600,borderBottom:`1px solid ${colors.border}`}}>{fmtN(row.expPSF,2)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ─── Main App ───
export default function App() {
  const [tab, setTab] = useState("meeting");
  const [fundFilter, setFundFilter] = useState("All");
  const [regionFilter, setRegionFilter] = useState("All");
  const printRef = useRef();

  const tabs = [
    {id:"meeting",label:"Meeting Sheet"},
    {id:"funds",label:"Fund Sheets"},
    {id:"vacancies",label:"Major Vacancies"},
  ];

  const filteredDetails = useMemo(() => {
    let d = MEETING_DETAILS;
    if (fundFilter !== "All") d = d.filter(x => x.fund === fundFilter);
    if (regionFilter !== "All") d = d.filter(x => x.region === regionFilter);
    return d;
  }, [fundFilter, regionFilter]);

  const handlePrint = useCallback(() => {
    window.print();
  }, []);

  return (
    <div style={{minHeight:"100vh",background:colors.bg,color:colors.text,fontFamily:baseFont}}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&display=swap');
        * { box-sizing: border-box; }
        ::-webkit-scrollbar { height: 6px; width: 6px; }
        ::-webkit-scrollbar-track { background: ${colors.bg}; }
        ::-webkit-scrollbar-thumb { background: ${colors.border}; border-radius: 3px; }
        @media print {
          body { background: white !important; color: black !important; }
          table { font-size: 9px !important; }
          th, td { padding: 4px 6px !important; color: black !important; border-color: #ccc !important; }
          th { background: #f0f0f0 !important; }
        }
      `}</style>

      {/* Header */}
      <div style={{padding:"20px 28px",borderBottom:`1px solid ${colors.border}`,display:"flex",justifyContent:"space-between",alignItems:"center",flexWrap:"wrap",gap:12}}>
        <div>
          <div style={{fontSize:20,fontWeight:700,letterSpacing:"-0.02em"}}>Dalfen Industrial</div>
          <div style={{fontSize:13,color:colors.textDim}}>Bi-Weekly Operations Meeting · As of Mar-26</div>
        </div>
        <div style={{display:"flex",gap:8,alignItems:"center"}}>
          <button onClick={handlePrint} style={{background:colors.accent,color:"white",border:"none",padding:"8px 18px",borderRadius:6,cursor:"pointer",fontSize:12,fontWeight:600,fontFamily:baseFont}}>
            📄 Print / PDF
          </button>
        </div>
      </div>

      {/* Tab Bar */}
      <div style={{display:"flex",gap:2,padding:"0 28px",borderBottom:`1px solid ${colors.border}`,background:colors.headerBg}}>
        {tabs.map(t=>(
          <button key={t.id} onClick={()=>setTab(t.id)} style={{padding:"12px 20px",background:tab===t.id?colors.bg:"transparent",color:tab===t.id?colors.accent:colors.textDim,border:"none",borderBottom:tab===t.id?`2px solid ${colors.accent}`:"2px solid transparent",cursor:"pointer",fontSize:13,fontWeight:tab===t.id?600:400,fontFamily:baseFont,transition:"all 0.15s"}}>
            {t.label}
          </button>
        ))}
      </div>

      {/* Content */}
      <div ref={printRef} style={{padding:"24px 28px",maxWidth:1400,margin:"0 auto"}}>

        {tab === "meeting" && (
          <>
            <SummaryTable data={MEETING_SUMMARY} total={MEETING_TOTAL} title="All Funds Summary" />

            <div style={{display:"flex",gap:12,marginBottom:16,flexWrap:"wrap",alignItems:"center"}}>
              <div style={{fontSize:11,color:colors.textDim,textTransform:"uppercase",fontWeight:500}}>Filter:</div>
              <select value={fundFilter} onChange={e=>setFundFilter(e.target.value)} style={{background:colors.cardAlt,color:colors.text,border:`1px solid ${colors.border}`,padding:"6px 10px",borderRadius:6,fontSize:12,fontFamily:baseFont}}>
                <option value="All">All Funds</option>
                {FUNDS.map(f=><option key={f} value={f}>{f}</option>)}
              </select>
              <select value={regionFilter} onChange={e=>setRegionFilter(e.target.value)} style={{background:colors.cardAlt,color:colors.text,border:`1px solid ${colors.border}`,padding:"6px 10px",borderRadius:6,fontSize:12,fontFamily:baseFont}}>
                <option value="All">All Regions</option>
                {REGIONS.map(r=><option key={r} value={r}>{r}</option>)}
              </select>
            </div>

            <DetailTable data={filteredDetails} title="Highlighted Properties — Discussion Items" />

            <div style={{marginTop:24,padding:16,background:colors.cardAlt,borderRadius:8,border:`1px solid ${colors.border}`}}>
              <div style={{fontSize:12,color:colors.textDim,lineHeight:1.6}}>
                <span style={{color:colors.yellow}}>★</span> Yellow-highlighted rows in Major Vacancies are flagged for discussion.
                &nbsp;·&nbsp; <span style={{color:colors.red}}>VACANT</span> = currently unoccupied.
                &nbsp;·&nbsp; Column visibility can be toggled via ⚙ button above tables.
              </div>
            </div>
          </>
        )}

        {tab === "funds" && (
          <>
            {FUNDS.map(fund => (
              <div key={fund} style={{marginBottom:36}}>
                <div style={{fontSize:16,fontWeight:700,color:colors.text,marginBottom:14,paddingBottom:8,borderBottom:`2px solid ${colors.accent}`}}>{fund}</div>
                <SummaryTable data={FUND_SUMMARIES[fund]} title={`${fund} by Region`} fundLevel />
              </div>
            ))}
          </>
        )}

        {tab === "vacancies" && (
          <>
            {Object.entries(MAJOR_VACANCIES).map(([fund, data]) => (
              <div key={fund} style={{marginBottom:36}}>
                <div style={{fontSize:16,fontWeight:700,color:colors.text,marginBottom:14,paddingBottom:8,borderBottom:`2px solid ${colors.accent}`}}>
                  {fund}
                  <span style={{fontSize:12,color:colors.textDim,fontWeight:400,marginLeft:12}}>{data.length} vacancies</span>
                </div>
                <MajorVacancyTable data={data} fund={fund} />
              </div>
            ))}

            <div style={{marginTop:24,padding:16,background:colors.cardAlt,borderRadius:8,border:`1px solid ${colors.border}`}}>
              <div style={{fontSize:12,color:colors.textDim,lineHeight:1.8}}>
                <strong style={{color:colors.text}}>Downtime Cost Calc Notes:</strong><br/>
                Carry cost = Total OpEx from 2026 budget + annualized Y1 interest from Q4 2025 models.<br/>
                "Expected Total Carry Cost PSF" = the incentive amount offered to sign a lease today.<br/>
                Utilizes Pereview MLA downtime and renewal probability.
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
