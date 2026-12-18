(function(){
  const SOURCES={
    leftover:"https://docs.google.com/spreadsheets/d/e/2PACX-1vSWZJ_Cdf4_3Ckx-ej3r0y5fpSmZhps5rntujgak8RUHbhaeM5827QWczB5SChFVJ7aYdQnj-kiUHR8/pub?single=true&output=csv",
    southKp:"https://docs.google.com/spreadsheets/d/e/2PACX-1vS9YKOlcfGB2J7dd4Q1UzncP0UU-gOdeBOkmtPa3kiKslcQzDMgdBxnE3vRWk6JVQ/pub?output=xlsx",
    influencer:"https://docs.google.com/spreadsheets/d/e/2PACX-1vQ20ReitLDEfHdBdElE9rZ_2-ZscPcCsyZ9uZj5S_sXA5uX_UJ7jdJIOZ4T5E5ekizH_Vsua9-xYiL-/pub?output=csv&gid=0"
  };
  /* Colors pulled straight from SBC-Dashboard-Template.pptx's theme (ppt/theme/theme1.xml)
     so the exported PPTX matches the template's palette exactly. */
  const COLORS={
    navy:"17483F",     // dk2 — titles, KPI values, navy chart series
    teal:"278579",     // accent1 — eyebrow labels, primary series
    gold:"E0A526",     // accent2 — cover accents
    green:"2E9E4F",     // accent3 — positive / resolved series
    orange:"F28C28",    // accent4 — secondary series
    maroon:"7A1F2B",    // accent5 — negative / pending series
    blue:"118DFF",      // accent6 — extra series
    muted:"5C6B68",     // body / caption text
    border:"DCE5E2",    // card borders / gridlines
    bg:"EEF4F2",        // light card fill (badges, alt table rows)
    dark:"1B2A27",      // body text
    coverLight:"CFE3DE",// light text on navy cover/closing
    white:"FFFFFF"
  };
  const MONTHS=["january","february","march","april","may","june","july","august","september","october","november","december"];
  // PPTX XML mein control chars (e.g. \u000B, \u0000) aur lone surrogates illegal hain -> "PowerPoint found a problem with content"
  const clean=value=>String(value??"").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,"").replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g,"");
  // Negative/NaN width-height (ya position) PPTX ko invalid bana deti hai -> hamesha safe values
  const fixBox=o=>{if(!o)return o;const r={...o};["x","y"].forEach(k=>{if(typeof r[k]==="number"&&!Number.isFinite(r[k]))r[k]=0});["w","h"].forEach(k=>{if(typeof r[k]==="number"&&!(r[k]>=.05))r[k]=.05});return r};
  const $=selector=>document.querySelector(selector);
  const norm=value=>String(value??"").trim().toLowerCase().replace(/[^a-z0-9]/g,"");
  const number=value=>{const parsed=Number(String(value??"").replace(/,/g,"").trim());return Number.isFinite(parsed)?parsed:0};
  const sum=(rows,key)=>rows.reduce((total,row)=>total+number(row[key]),0);
  const display=value=>Math.round(number(value)).toLocaleString("en-US");
  const pctOf=(num,den)=>den?Math.round(number(num)/number(den)*100):0;

  /* ---------- FILTER SUPPORT ----------
     Export ab dashboard ke selected filters follow karta hai.
     Agar aapke dashboard ke filter ids/classes alag hain to FILTER_SELECTORS badal dein,
     ya page par window.getDashboardFilters=()=>({campaign:[...],district:[...]}) define kar dein. */
  const FILTER_SELECTORS={
    campaign:'#campaignFilter,#campaign,select[data-filter="campaign"],select[id*="campaign" i],select[name*="campaign" i]',
    district:'#districtFilter,#district,select[data-filter="district"],select[id*="district" i],select[name*="district" i]',
    tehsil:'#tehsilFilter,#tehsil,select[data-filter="tehsil"],select[id*="tehsil" i],select[name*="tehsil" i]',
    uc:'#ucFilter,#uc,select[data-filter="uc"],select[id^="uc" i],select[name^="uc" i]'
  };
  // Jab koi campaign select na ho to district slides: "latest" (sirf latest campaign) ya "all" (cumulative)
  const NO_CAMPAIGN_DISTRICT_MODE="latest";
  let ACTIVE={campaign:[],district:[],tehsil:[],uc:[]};
  const inOpt=(row,key,list)=>!list.length||row[key]===undefined||inList(row[key],list);
  const isAllValue=value=>{const t=String(value??"").trim().toLowerCase();return !t||t==="all"||/^(all|any)\b/.test(t)||/^(select|choose|--)/.test(t)};
  const inList=(value,list)=>!list.length||list.some(item=>norm(item)===norm(value));
  const campaignKey=text=>{const t=String(text??"");const type=t.match(/\b(snid|nid)\b/i);return {n:norm(t),ord:campaignOrder(t),type:type?type[1].toLowerCase():""}};
  // "NID Dec 26" == "NID Dec 2026" == "nid dec-2026" (same type, month and year)
  const campaignMatch=(a,b)=>{const x=campaignKey(a),y=campaignKey(b);return x.n===y.n||(x.ord<Number.MAX_SAFE_INTEGER&&x.ord===y.ord&&(!x.type||!y.type||x.type===y.type))};
  const inCampaigns=(value,list)=>!list.length||list.some(item=>campaignMatch(item,value));
  // Visible check: fixed/sticky toolbars mein offsetParent null hota hai, isliye getClientRects use karte hain
  const isVisible=el=>el.getClientRects().length>0&&getComputedStyle(el).visibility!=="hidden"&&!el.closest("[data-full-report-scope]");
  // Fallback: page par jo select / checked / active / custom-dropdown values hain unka text jama karo
  function collectActiveTexts(accept){
    const out=new Set();
    const ok=text=>{text=String(text||"").replace(/\s+/g," ").trim();return text.length>0&&text.length<=40&&!isAllValue(text)&&accept(text)};
    const add=text=>{if(ok(text))out.add(String(text).replace(/\s+/g," ").trim())};
    document.querySelectorAll("select").forEach(el=>{
      if(el.hasAttribute("data-full-report-scope")||!isVisible(el))return;
      [...el.selectedOptions].forEach(o=>{if(ok(o.textContent))add(o.textContent);else add(o.value)});
    });
    document.querySelectorAll("input[type=radio]:checked,input[type=checkbox]:checked").forEach(el=>{
      add((el.labels&&el.labels[0]?el.labels[0].textContent:"")||el.value);
    });
    document.querySelectorAll('.active,.selected,.is-active,.is-selected,[aria-pressed="true"],[aria-selected="true"],[aria-checked="true"]').forEach(el=>{
      if(el.children.length>2||!isVisible(el))return;
      add(el.textContent);
    });
    // custom dropdowns: select2 / choices.js / tom-select / combobox / dropdown buttons / text-month-date inputs
    document.querySelectorAll('.select2-selection__rendered,.choices__list--single .choices__item,.ts-control .item,[role="combobox"],[aria-haspopup="listbox"],[aria-haspopup="true"],.dropdown-toggle,summary,input[type=text],input[type=search],input[type=month],input[type=date]').forEach(el=>{
      if(!isVisible(el))return;
      add(el.tagName==="INPUT"?el.value:el.textContent);
    });
    return [...out];
  }
  const isCampaignText=text=>campaignOrder(text)<Number.MAX_SAFE_INTEGER;
  // Page se mile candidates tabhi filter banenge jab unka naam data ke asli district / campaign names se match kare
  function resolveDistricts(districts){
    if(ACTIVE.district.length||ACTIVE.lockDistrict||ACTIVE.districtDone)return;
    ACTIVE.districtDone=true;
    const known=new Set(districts.map(name=>norm(name)));
    ACTIVE.district=(ACTIVE.pool||[]).filter(name=>!isCampaignText(name)&&known.has(norm(name)));
  }
  function resolveCampaigns(campaigns){
    if(ACTIVE.campaign.length||ACTIVE.lockCampaign||ACTIVE.campaignDone)return;
    ACTIVE.campaignDone=true;
    const names=[...new Set(campaigns.map(name=>String(name??"").trim()).filter(Boolean))];
    ACTIVE.campaign=(ACTIVE.pool||[]).filter(text=>names.some(name=>campaignMatch(text,name)));
  }
  function readFilters(){
    const custom=typeof window.getDashboardFilters==="function"?window.getDashboardFilters():null;
    const pick=kind=>{
      let raw;
      if(custom&&custom[kind]!=null)raw=custom[kind];
      else{
        const els=[...document.querySelectorAll(FILTER_SELECTORS[kind])].filter(el=>!el.hasAttribute("data-full-report-scope"));
        const el=els.find(isVisible)||els[0];
        if(!el)return [];
        raw=[...el.selectedOptions].flatMap(option=>[option.value,option.textContent]);
      }
      return [...new Set((Array.isArray(raw)?raw:[raw]).map(value=>String(value??"").trim()).filter(value=>value&&!isAllValue(value)))];
    };
    const found={campaign:pick("campaign"),district:pick("district"),tehsil:pick("tehsil"),uc:pick("uc")};
    found.lockCampaign=!!(custom&&custom.campaign!=null);
    found.lockDistrict=!!(custom&&custom.district!=null);
    if(!found.campaign.length&&!found.lockCampaign)found.campaign=collectActiveTexts(isCampaignText);
    found.pool=collectActiveTexts(()=>true);
    console.info("[SBC export] filters detected:",found);
    if(!found.campaign.length&&!found.district.length&&!found.pool.length)console.warn("[SBC export] No filter detected. Selects on page:",[...document.querySelectorAll("select")].map(el=>({id:el.id,name:el.name,visible:isVisible(el),value:el.value})));
    return found;
  }
  const filterNote=()=>[ACTIVE.campaign.length?`Campaign: ${ACTIVE.campaign.join(", ")}`:"",ACTIVE.district.length?`District: ${ACTIVE.district.join(", ")}`:"",ACTIVE.tehsil.length?`Tehsil: ${ACTIVE.tehsil.join(", ")}`:"",ACTIVE.uc.length?`UC: ${ACTIVE.uc.join(", ")}`:""].filter(Boolean).join("  |  ");
  const filterTag=()=>{const t=[...ACTIVE.campaign,...ACTIVE.district,...ACTIVE.tehsil,...ACTIVE.uc].join("_").replace(/[^A-Za-z0-9]+/g,"_").replace(/^_|_$/g,"").slice(0,60);return t?`_${t}`:""};

  function loadScript(src,globalNames){
    const found=globalNames.map(name=>window[name]).find(Boolean);
    if(found)return Promise.resolve(found);
    return new Promise((resolve,reject)=>{
      const script=document.createElement("script");
      script.src=src;
      script.onload=()=>{
        const library=globalNames.map(name=>window[name]).find(Boolean);
        if(library)resolve(library);
        else reject(new Error(`Loaded ${src}, but its expected API was not found.`));
      };
      script.onerror=()=>reject(new Error(`Could not load required library ${src}.`));
      document.head.appendChild(script);
    });
  }

  async function fetchText(url,name){
    const response=await fetch(url,{cache:"no-store"});
    if(!response.ok)throw new Error(`${name} data source returned HTTP ${response.status}.`);
    return response.text();
  }

  async function parseCsv(url,name,options){
    const Papa=await loadScript("https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js",["Papa"]);
    const parsed=Papa.parse(await fetchText(url,name),options||{header:true,skipEmptyLines:"greedy",transformHeader:header=>header.trim()});
    if(parsed.errors.length)throw new Error(`Could not parse ${name} data: ${parsed.errors[0].message}`);
    return parsed;
  }

  function campaignOrder(label){
    const text=String(label);
    const month=MONTHS.findIndex(name=>new RegExp(`\\b(?:${name}|${name.slice(0,3)})\\b`,"i").test(text));
    const yearMatch=text.match(/\b(\d{2}|\d{4})\b/);
    if(month<0||!yearMatch)return Number.MAX_SAFE_INTEGER;
    const year=Number(yearMatch[1])+(yearMatch[1].length===2?2000:0);
    return Date.UTC(year,month,1);
  }

  const FONT="Calibri";

  /* ============================================================
     TEMPLATE-MATCHING RENDER HELPERS
     Mirrors SBC-Dashboard-Template.pptx: white rounded "cards" with a
     thin border + soft shadow, a teal uppercase eyebrow label, a bold
     navy page title, and a page-number footer on every content slide.
     ============================================================ */

  function card(slide,pptx,x,y,w,h,radius){
    slide.addShape(pptx.ShapeType.roundRect,{
      x,y,w,h,rectRadius:radius||.08,
      fill:{color:COLORS.white},line:{color:COLORS.border,width:.75},
      shadow:{type:"outer",color:"000000",opacity:.12,blur:4,offset:2,angle:90}
    });
  }

  function addPageChrome(slide,pptx,eyebrow,title,page,total){
    slide.background={color:COLORS.white};
    slide.addText(eyebrow.toUpperCase(),{x:.5,y:.3,w:9.5,h:.28,fontFace:FONT,fontSize:12,bold:true,color:COLORS.teal,charSpacing:2,margin:0});
    slide.addText(title,{x:.5,y:.58,w:11.8,h:.72,fontFace:FONT,fontSize:26,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    const note=filterNote();
    if(note)slide.addText(`Filters → ${note}`,{x:.5,y:1.28,w:11.8,h:.26,fontFace:FONT,fontSize:11,color:COLORS.muted,margin:0,fit:"shrink"});
    slide.addText(`${page} / ${total}`,{x:12.0,y:7.02,w:.83,h:.3,fontFace:FONT,fontSize:10,color:COLORS.muted,align:"right",margin:0});
  }

  function addFooter(slide,text){
    slide.addText(text,{x:.5,y:7.02,w:11,h:.3,fontFace:FONT,fontSize:10,color:COLORS.muted,margin:0,fit:"shrink"});
  }

  function addKpiRow(slide,pptx,cards,y){
    const gap=.22,w=(12.3-gap*(cards.length-1))/cards.length,h=1.4;
    cards.forEach((c,index)=>{
      const x=.5+index*(w+gap);
      card(slide,pptx,x,y,w,h,.09);
      slide.addShape(pptx.ShapeType.ellipse,{x:x+.25,y:y+.26,w:.2,h:.2,fill:{color:c.color||COLORS.teal},line:{color:c.color||COLORS.teal}});
      slide.addText(c.label,{x:x+.55,y:y+.16,w:w-.75,h:.4,fontFace:FONT,fontSize:12,color:COLORS.muted,margin:0,fit:"shrink"});
      slide.addText(String(c.value),{x:x+.25,y:y+.52,w:w-.5,h:.55,fontFace:FONT,fontSize:32,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
      slide.addText(c.note||"",{x:x+.25,y:y+1.07,w:w-.5,h:.28,fontFace:FONT,fontSize:11,color:COLORS.muted,margin:0,fit:"shrink"});
    });
  }

  function addChartCard(slide,pptx,type,title,labels,series,box,options){
    const {horizontal,stacked,colors:customColors,...chartOptions}=options||{};
    const isBar=type===pptx.ChartType.bar,isDonut=type===pptx.ChartType.doughnut;
    card(slide,pptx,box.x,box.y,box.w,box.h,.07);
    slide.addText(title,{x:box.x+.25,y:box.y+.16,w:box.w-.5,h:.34,fontFace:FONT,fontSize:15,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    const safeLabels=(labels||[]).map(l=>clean(l)||"-");
    const palette=[COLORS.teal,COLORS.orange,COLORS.green,COLORS.maroon,COLORS.navy,COLORS.gold,COLORS.blue,COLORS.border];
    const safeSeries=(series||[]).map((item,i)=>({
      name:clean(item.name)||`Series ${i+1}`,
      values:safeLabels.map((_,k)=>number(item.values&&item.values[k])),
      color:/^[0-9A-Fa-f]{6}$/.test(item.color||"")?item.color:palette[i%palette.length]
    }));
    const hasData=safeLabels.length>0&&safeSeries.length>0;
    if(!hasData||(isDonut&&safeSeries[0].values.every(v=>v===0))){
      slide.addText("No data available for the selected filters",{x:box.x+.25,y:box.y+box.h/2-.2,w:box.w-.5,h:.4,fontFace:FONT,fontSize:12,color:COLORS.muted,align:"center",margin:0});
      return;
    }
    const chartData=safeSeries.map(item=>({name:item.name,labels:safeLabels,values:item.values}));
    const safeColors=isDonut?(customColors||safeLabels.map((_,i)=>palette[i%palette.length])):safeSeries.map(item=>item.color);
    slide.addChart(type,chartData,{
      x:box.x+.15,y:box.y+.6,w:box.w-.3,h:box.h-.78,
      chartColors:safeColors,
      showLegend:series.length>1||isDonut,legendPos:isDonut?"r":"b",legendFontFace:FONT,legendFontSize:10,legendColor:COLORS.muted,
      catAxisLabelFontFace:FONT,catAxisLabelFontSize:9,catAxisLabelColor:COLORS.muted,
      catAxisLineColor:COLORS.border,catAxisMajorTickMark:"none",
      valAxisLabelFontFace:FONT,valAxisLabelFontSize:9,valAxisLabelColor:COLORS.muted,
      valAxisMinVal:0,valAxisLineColor:COLORS.border,valAxisMajorTickMark:"none",
      valGridLine:{color:COLORS.border,size:.5,style:"solid"},catGridLine:{style:"none"},
      showTitle:false,showValue:!isDonut,dataLabelFontFace:FONT,dataLabelFontSize:9,
      dataLabelColor:stacked?"FFFFFF":COLORS.muted,dataLabelFormatCode:"#,##0;-#,##0;;",
      ...(isBar?{barDir:horizontal?"bar":"col",barGrouping:stacked?"stacked":"clustered",barGapWidthPct:55,dataLabelPosition:stacked?"ctr":"outEnd"}:{}),
      ...(isDonut?{holeSize:55,showPercent:true,dataLabelFormatCode:"0%",dataLabelColor:"FFFFFF",dataLabelFontSize:11}:{}),
      ...(type===pptx.ChartType.line?{dataLabelPosition:"t",lineDataSymbolSize:7}:{}),
      ...chartOptions
    });
  }

  function addTableCard(slide,pptx,title,headers,rows,box){
    card(slide,pptx,box.x,box.y,box.w,box.h,.07);
    if(title)slide.addText(title,{x:box.x+.25,y:box.y+.14,w:box.w-.5,h:.32,fontFace:FONT,fontSize:15,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    const top=box.y+(title?.55:.2);
    const headRow=headers.map(h=>({text:clean(h),options:{bold:true,color:"FFFFFF",fill:{color:COLORS.navy},fontFace:FONT,fontSize:10,align:"center",valign:"middle"}}));
    const bodyRows=rows.map((r,ri)=>{
      const isTotal=ri===rows.length-1&&/^total$/i.test(String(r[0]));
      return r.map((cell,ci)=>({text:clean(cell),options:{
        fontFace:FONT,fontSize:10,bold:isTotal,
        color:isTotal?COLORS.navy:COLORS.dark,
        fill:{color:isTotal?COLORS.bg:(ri%2?COLORS.white:COLORS.bg)},
        align:ci===0?"left":"center",valign:"middle"
      }}));
    });
    slide.addTable([headRow,...bodyRows],{
      x:box.x+.2,y:top,w:box.w-.4,h:box.h-(title?.75:.4),
      fontFace:FONT,fontSize:10,border:{type:"solid",color:COLORS.border,pt:.5},
      autoPage:false,valign:"middle"
    });
  }

  function addInsightCard(slide,pptx,x,y,w,h,label,value,note,color){
    card(slide,pptx,x,y,w,h,.09);
    const compact=h<1.4; // chhote cards (h=1.1) mein layout tight rakho, height kabhi negative na ho
    const dotY=compact?.17:.24,labelY=compact?.1:.16,labelH=compact?.28:.4;
    const valY=compact?.38:.56,valH=compact?.38:.5,valSize=compact?20:22;
    const noteY=compact?.78:1.06,noteH=Math.max(.2,h-noteY-.08);
    slide.addShape(pptx.ShapeType.ellipse,{x:x+.25,y:y+dotY,w:.2,h:.2,fill:{color:color||COLORS.orange},line:{color:color||COLORS.orange}});
    slide.addText(label,{x:x+.55,y:y+labelY,w:w-.75,h:labelH,fontFace:FONT,fontSize:compact?11:12,bold:true,color:COLORS.dark,margin:0,fit:"shrink"});
    slide.addText(String(value),{x:x+.25,y:y+valY,w:w-.5,h:valH,fontFace:FONT,fontSize:valSize,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    slide.addText(note||"",{x:x+.25,y:y+noteY,w:w-.5,h:noteH,fontFace:FONT,fontSize:compact?10:11,color:COLORS.muted,margin:0,fit:"shrink"});
  }

  /* ============================================================
     DATA READERS (unchanged logic — same filters, same source parsing)
     ============================================================ */

  function readDashboard(rows){
    resolveDistricts(rows.map(row=>row.district));resolveCampaigns(rows.map(row=>row.campaign));
    rows=rows.filter(row=>inCampaigns(row.campaign,ACTIVE.campaign)&&inList(row.district,ACTIVE.district)&&inOpt(row,"tehsil",ACTIVE.tehsil)&&inOpt(row,"uc",ACTIVE.uc));
    if(!rows.some(row=>row.campaign&&row.district))throw new Error(`PMC / Refusal data: no records for the selected filters (${filterNote()||"none"}).`);
    const campaigns=new Map();
    rows.filter(row=>row.campaign&&row.district).forEach(row=>{
      const key=String(row.campaign).trim();
      if(!campaigns.has(key))campaigns.set(key,{campaign:key,pmcRep:0,pmcCov:0,refRep:0,refCov:0,children:0,childrenCov:0});
      const item=campaigns.get(key);
      item.pmcRep+=number(row.pmc_reported);
      item.pmcCov+=number(row.pmc_covered);
      item.refRep+=number(row.refusal_clusters_reported);
      item.refCov+=number(row.refusal_clusters_covered);
      item.children+=number(row.reported_children);
      item.childrenCov+=number(row.covered_children);
    });
    const series=[...campaigns.values()].sort((a,b)=>campaignOrder(a.campaign)-campaignOrder(b.campaign)||a.campaign.localeCompare(b.campaign));
    return {rows,series,totals:series.reduce((out,item)=>{
      Object.keys(out).forEach(key=>out[key]+=item[key]);
      return out;
    },{pmcRep:0,pmcCov:0,refRep:0,refCov:0,children:0,childrenCov:0})};
  }

  function findField(fields,aliases){
    const names=fields.map(field=>({field,normalized:norm(field)}));
    for(const alias of aliases){const exact=names.find(item=>item.normalized===alias);if(exact)return exact.field}
    for(const alias of aliases){const found=names.find(item=>item.normalized.includes(alias));if(found)return found.field}
    return "";
  }

  function summarizeLeftover(data){
    const reasons=["Boycott","Security","HR","Other"];
    const statuses=["Pending","Partial","Resolved","Other"];
    const groups=reasons.map(reason=>({reason,target:0,coverage:0,missed:0,...Object.fromEntries(statuses.map(status=>[status,0]))}));
    data.forEach(row=>{
      const group=groups.find(item=>item.reason===row.reason);
      group.target+=row.target;group.coverage+=row.coverage;group.missed+=row.missed;group[row.status]++;
    });
    return {rows:data,groups,statuses,totals:data.reduce((out,row)=>{
      out.target+=row.target;out.coverage+=row.coverage;out.missed+=row.missed;out[row.status]++;
      return out;
    },{target:0,coverage:0,missed:0,Pending:0,Partial:0,Resolved:0,Other:0})};
  }

  // Leftover cases grouped by campaign, broken down by resolution status — feeds the
  // "Campaign-wise status trend" slide.
  function campaignStatusTrend(rows){
    const map=new Map();
    rows.forEach(row=>{
      const key=String(row.campaign||"Unknown").trim()||"Unknown";
      if(!map.has(key))map.set(key,{campaign:key,Pending:0,Partial:0,Resolved:0,Other:0});
      map.get(key)[row.status]++;
    });
    return [...map.values()].sort((a,b)=>campaignOrder(a.campaign)-campaignOrder(b.campaign)||a.campaign.localeCompare(b.campaign));
  }

  function readLeftover(rows,fields,defaultCampaign){
    const field={
      campaign:findField(fields,["campaign","round","activity"]),
      district:findField(fields,["district","districtname"]),
      reason:findField(fields,["reasonforleftover","leftoverreason","reasoncategory"]),
      status:findField(fields,["status","resolutionstatus"]),
      target:findField(fields,["5target","target"]),
      coverage:findField(fields,["coverage","covered"]),
      missed:findField(fields,["finalstillmissed","stillmissed"])
    };
    const missing=["district","reason","status","coverage"].filter(key=>!field[key]);
    if(missing.length)throw new Error(`Leftover source is missing required analysis columns: ${missing.join(", ")}.`);
    const data=rows.filter(row=>String(row[field.district]||"").trim()).map(row=>{
      const rawReason=String(row[field.reason]||"").trim();
      const reason=/boycott/i.test(rawReason)?"Boycott":/secur/i.test(rawReason)?"Security":/\bHR\b/i.test(rawReason)?"HR":"Other";
      const rawStatus=String(row[field.status]||"").trim().toLowerCase();
      const status=/partial/i.test(rawStatus)?"Partial":/not|unresolv|pending/i.test(rawStatus)?"Pending":/resolv/i.test(rawStatus)?"Resolved":"Other";
      const target=field.target?number(row[field.target]):0,coverage=number(row[field.coverage]);
      const missedValue=field.missed?String(row[field.missed]??"").trim():"";
      return {campaign:String(row[field.campaign]||defaultCampaign||"").trim(),district:String(row[field.district]).trim(),reason,status,target,coverage,missed:missedValue?number(missedValue):Math.max(0,target-coverage)};
    });
    return summarizeLeftover(data);
  }

  async function readSouthKp(){
    const XLSX=await loadScript("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",["XLSX"]);
    const response=await fetch(SOURCES.southKp,{cache:"no-store"});
    if(!response.ok)throw new Error(`SKP UC categorization source returned HTTP ${response.status}.`);
    const workbook=XLSX.read(await response.arrayBuffer(),{type:"array"});
    let matrix;
    for(const sheetName of workbook.SheetNames){
      const candidate=XLSX.utils.sheet_to_json(workbook.Sheets[sheetName],{header:1,raw:true,defval:""});
      if((candidate[0]||[]).slice(0,4).map(norm).join("|")==="district|tehsil|uc|uccode"){matrix=candidate;break}
    }
    if(!matrix)throw new Error("Could not find the South KP UC categorization table.");
    const categories=["Green","Black","ComVI","CIBO/CIM","Unassigned"];
    resolveCampaigns(matrix[0].slice(4).map(value=>String(value??"")));
    const campaigns=matrix[0].slice(4).map((label,index)=>({label:String(label??"").trim(),index:index+4,sort:campaignOrder(label)}))
      .filter(item=>item.label&&inCampaigns(item.label,ACTIVE.campaign)).sort((a,b)=>a.sort-b.sort||a.index-b.index);
    if(!campaigns.length)throw new Error(`SKP UC Categorization: no campaign column matches the selected filter (${filterNote()||"none"}).`);
    resolveDistricts(matrix.slice(1).map(row=>String(row[0]??"")));
    const rows=matrix.slice(1).filter(row=>String(row[0]??"").trim()&&String(row[2]??"").trim()&&inList(row[0],ACTIVE.district)&&inList(row[1],ACTIVE.tehsil)&&inList(row[2],ACTIVE.uc));
    if(!rows.length)throw new Error(`SKP UC Categorization: no union councils for the selected filters (${filterNote()||"none"}).`);
    const series=campaigns.map(campaign=>{
      const counts=Object.fromEntries(categories.map(category=>[category,0]));
      rows.forEach(row=>{
        const value=String(row[campaign.index]??"").trim();
        const category=categories.find(item=>norm(item)===norm(value))||"Unassigned";
        counts[category]++;
      });
      return {campaign:campaign.label,...counts};
    });
    // campaignCols is kept alongside the existing fields so slide/table builders can look up
    // which matrix column holds "the latest campaign" without re-deriving it.
    return {rows,series,categories,headers:matrix[0].map(value=>String(value??"").trim()),campaignCols:campaigns};
  }

  function readInfluencer(parsed){
    const rows=parsed.data;
    const headerIndex=rows.findIndex(row=>{
      const headers=row.map(norm);
      return headers.includes("districtname")&&headers.includes("influencername")&&headers.includes("genderofkeyinfluencer");
    });
    if(headerIndex<0)throw new Error("Could not find the Influencer Orientation header row.");
    const headers=rows[headerIndex].map(value=>String(value??"").trim());
    const getIndex=predicate=>headers.findIndex(header=>predicate(norm(header)));
    const columns={
      district:getIndex(name=>name==="districtname"),gender:getIndex(name=>name==="genderofkeyinfluencer"),
      occupation:getIndex(name=>name==="typeoccupation"),refusal:getIndex(name=>name==="supportedinrefusalcoverages"),
      refusals:getIndex(name=>name.includes("refusalscovered")),boycott:getIndex(name=>name==="supportprovidedinboycottresolution"),
      cross:getIndex(name=>name.includes("crossborderinfluence")),videos:getIndex(name=>name.includes("videomessagesrecorded"))
    };
    resolveCampaigns(headers);
    const campaigns=headers.map((label,index)=>({label,index,sort:campaignOrder(label)}))
      .filter(item=>/^(SNID|NID)\b/i.test(item.label)&&item.sort<Number.MAX_SAFE_INTEGER&&inCampaigns(item.label,ACTIVE.campaign))
      .sort((a,b)=>a.sort-b.sort||a.index-b.index);
    if(campaigns.length===0&&ACTIVE.campaign.length)throw new Error(`Influencer Orientation: no campaign column matches "${ACTIVE.campaign.join(", ")}".`);
    if(columns.district<0||columns.gender<0||columns.occupation<0||campaigns.length===0)throw new Error("The Influencer Orientation sheet is missing analysis columns.");
    const value=(row,index)=>index<0?"":String(row[index]??"").trim();
    resolveDistricts(rows.slice(headerIndex+1).map(row=>String(row[columns.district]??"")));
    const data=rows.slice(headerIndex+1).filter(row=>String(row[columns.district]??"").trim()&&inList(row[columns.district],ACTIVE.district)).map(row=>({
      district:value(row,columns.district),gender:value(row,columns.gender)||"Not stated",occupation:value(row,columns.occupation)||"Not stated",
      refusal:value(row,columns.refusal),refusals:number(value(row,columns.refusals)),boycott:value(row,columns.boycott),
      cross:value(row,columns.cross),videos:number(value(row,columns.videos)),
      orientations:Object.fromEntries(campaigns.map(campaign=>[campaign.label,value(row,campaign.index)]))
    }));
    const yes=value=>/^yes$/i.test(String(value||"").trim());
    const gender=new Map(),occupations=new Map();
    data.forEach(row=>{
      gender.set(row.gender,(gender.get(row.gender)||0)+1);
      occupations.set(row.occupation,(occupations.get(row.occupation)||0)+1);
    });
    const support=[
      {label:"Refusal coverage",field:"refusal"},
      {label:"Boycott resolution",field:"boycott"},
      {label:"Cross-border influence",field:"cross"}
    ].map(item=>({
      label:item.label,
      yes:data.filter(row=>yes(row[item.field])).length,
      no:data.filter(row=>/^no$/i.test(String(row[item.field]||"").trim())).length,
      other:data.filter(row=>!/^yes$|^no$/i.test(String(row[item.field]||"").trim())).length
    }));
    return {
      rows:data,campaigns:campaigns.map(item=>item.label),
      oriented:campaigns.map(item=>data.filter(row=>/^oriented$/i.test(row.orientations[item.label])).length),
      gender:[...gender.entries()].sort((a,b)=>b[1]-a[1]),
      occupations:[...occupations.entries()].filter(item=>item[0]!=="Not stated").sort((a,b)=>b[1]-a[1]).slice(0,12),
      support,refusalYes:data.filter(row=>yes(row.refusal)).length,
      refusals:data.reduce((total,row)=>total+row.refusals,0)
    };
  }

  async function loadDataForScope(scope,format){
    const needsPapa=scope==="all"||["dashboard","leftover","influencer"].includes(scope);
    const needsXlsx=scope==="all"||scope==="southKp"||format==="xlsx";
    await Promise.all([
      ...(needsPapa?[loadScript("https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js",["Papa"])]:[]),
      ...(needsXlsx?[loadScript("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",["XLSX"])]:[])
    ]);
    const dashboardUrl=new URL("data/campaign_data.csv?v=4",location.href).href;
    const loaders={
      dashboard:async()=>{
        const csv=await parseCsv(dashboardUrl,"PMC and Refusal Clusters");
        return {dashboard:readDashboard(csv.data)};
      },
      leftover:async()=>{
        const manifestUrl=new URL("data/leftover-campaign-sheets.json",location.href).href;
        const manifest=JSON.parse(await fetchText(manifestUrl,"Leftover campaign list"));
        if(!Array.isArray(manifest)||!manifest.length)throw new Error("Leftover campaign list is empty or invalid.");
        await loadScript("https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js",["Papa"]);
        const sheets=await Promise.all(manifest.map(async sheet=>{
          const url=new URL(SOURCES.leftover);url.searchParams.set("gid",String(sheet.gid));
          const csv=await parseCsv(url.href,`Leftover campaign "${sheet.name}"`);
          return readLeftover(csv.data,csv.meta.fields,sheet.name).rows;
        }));
        const allLeftover=sheets.flat();resolveDistricts(allLeftover.map(row=>row.district));resolveCampaigns(allLeftover.map(row=>row.campaign));
        return {leftover:summarizeLeftover(allLeftover.filter(row=>inCampaigns(row.campaign,ACTIVE.campaign)&&inList(row.district,ACTIVE.district)))};
      },
      southKp:async()=>({skp:await readSouthKp()}),
      influencer:async()=>{
        const csv=await parseCsv(SOURCES.influencer,"Influencer Orientation",{header:false,skipEmptyLines:false});
        return {influencer:readInfluencer(csv)};
      }
    };
    const scopes=scope==="all"?Object.keys(loaders):[scope];
    if(scopes.some(key=>!loaders[key]))throw new Error(`Unknown dashboard export scope: ${scope}.`);
    const results=await Promise.all(scopes.map(key=>loaders[key]()));
    return Object.assign({},...results);
  }

  function districtTotals(dash){
    const latest=dash.series[dash.series.length-1];
    const useAll=ACTIVE.campaign.length>0||NO_CAMPAIGN_DISTRICT_MODE==="all";
    const latestName=latest?latest.campaign:"";
    const name=useAll?(dash.series.length===1?dash.series[0].campaign:"All campaigns (cumulative)"):latestName;
    // Ek hi district select ho to district-wise ki jagah us district ke UC-wise breakdown dikhao
    const byUc=ACTIVE.district.length===1&&dash.rows.some(row=>String(row.uc||"").trim());
    const keyOf=row=>byUc?(String(row.uc||"").trim()||"Unknown UC"):String(row.district).trim();
    const map=new Map();
    dash.rows.filter(row=>(useAll||String(row.campaign||"").trim()===latestName)&&row.district).forEach(row=>{
      const key=keyOf(row);
      if(!map.has(key))map.set(key,{district:key,pmcRep:0,pmcCov:0,refRep:0,refCov:0});
      const item=map.get(key);
      item.pmcRep+=number(row.pmc_reported);item.pmcCov+=number(row.pmc_covered);
      item.refRep+=number(row.refusal_clusters_reported);item.refCov+=number(row.refusal_clusters_covered);
    });
    return {campaign:name,unit:byUc?"UC":"District",items:[...map.values()].sort((a,b)=>a.district.localeCompare(b.district,undefined,{numeric:true}))};
  }

  // UC categorisation counts per district for the latest campaign column — feeds the
  // "Category count by district" chart on the SKP slide.
  function skpByDistrict(skp){
    const latestCol=skp.campaignCols[skp.campaignCols.length-1];
    if(!latestCol)return [];
    const map=new Map();
    skp.rows.forEach(row=>{
      const district=String(row[0]??"").trim();
      if(!district)return;
      if(!map.has(district))map.set(district,0);
      const value=String(row[latestCol.index]??"").trim();
      const category=skp.categories.find(item=>norm(item)===norm(value))||"Unassigned";
      if(category!=="Unassigned")map.set(district,map.get(district)+1);
    });
    return [...map.entries()].map(([district,count])=>({district,count})).sort((a,b)=>b.count-a.count);
  }

  // Per-district influencer roster rollup (roster size, latest-campaign orientation,
  // female count, refusal support) — feeds the influencer "District summary" table.
  function influencerDistrictSummary(influencer){
    const lastCampaign=influencer.campaigns[influencer.campaigns.length-1];
    const map=new Map();
    influencer.rows.forEach(row=>{
      if(!map.has(row.district))map.set(row.district,{district:row.district,roster:0,oriented:0,female:0,refusal:0,refusals:0});
      const g=map.get(row.district);
      g.roster++;
      if(lastCampaign&&/^oriented$/i.test(row.orientations[lastCampaign]||""))g.oriented++;
      if(/^f(emale)?$/i.test(row.gender))g.female++;
      if(/^yes$/i.test(row.refusal))g.refusal++;
      g.refusals+=row.refusals;
    });
    return [...map.values()].sort((a,b)=>b.roster-a.roster);
  }

  /* ============================================================
     SLIDE BUILDERS — one function per section of SBC-Dashboard-Template.pptx
     ============================================================ */

  function addCoverSlide(pptx,data,total){
    const slide=pptx.addSlide();
    slide.background={color:COLORS.navy};
    slide.addShape(pptx.ShapeType.ellipse,{x:8.5,y:-1.2,w:5.2,h:5.2,fill:{color:"14423A"},line:{color:"14423A"}});
    slide.addShape(pptx.ShapeType.ellipse,{x:11.1,y:4.9,w:2.4,h:2.4,fill:{color:COLORS.gold},line:{color:COLORS.gold}});
    slide.addText("CAMPAIGN REPORT",{x:.8,y:1.75,w:8,h:.4,fontFace:FONT,fontSize:13,bold:true,color:COLORS.gold,charSpacing:2,margin:0});
    slide.addText("SBC Dashboard Report",{x:.8,y:2.2,w:9.5,h:1.3,fontFace:FONT,fontSize:40,bold:true,color:"FFFFFF",margin:0,fit:"shrink"});
    slide.addText("PMC coverage, refusal clusters, leftover, UC categorization and influencer orientation",{x:.8,y:3.6,w:8.5,h:.8,fontFace:FONT,fontSize:16,color:COLORS.coverLight,margin:0,fit:"shrink"});
    const now=new Date();
    slide.addText(`Campaign: ${filterNote()||"All Campaigns"}`,{x:.8,y:4.75,w:8,h:.35,fontFace:FONT,fontSize:13,color:"FFFFFF",margin:0,fit:"shrink"});
    slide.addText(`Date: ${now.toLocaleDateString()}, Time: ${now.toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"})}`,{x:.8,y:5.1,w:8,h:.3,fontFace:FONT,fontSize:12,color:COLORS.coverLight,margin:0});
    slide.addText(`PEOC - KP  |  ${total} slides  |  Data refreshed at export`,{x:.8,y:5.45,w:8,h:.3,fontFace:FONT,fontSize:11,color:COLORS.coverLight,margin:0});
    const cards=[
      {label:"PMC / cluster rows",value:display(data.dashboard.rows.length)},
      {label:"Leftover cases",value:display(data.leftover.rows.length)},
      {label:"South KP UCs",value:display(data.skp.rows.length)},
      {label:"Influencers",value:display(data.influencer.rows.length)}
    ];
    cards.forEach((c,index)=>{
      const w=2.8,x=.8+index*(w+.2),y=6.1;
      slide.addShape(pptx.ShapeType.roundRect,{x,y,w,h:1.1,rectRadius:.09,fill:{color:"0F352D"},line:{color:"0F352D"}});
      slide.addText(c.value,{x:x+.2,y:y+.1,w:w-.4,h:.5,fontFace:FONT,fontSize:24,bold:true,color:"FFFFFF",margin:0,fit:"shrink"});
      slide.addText(c.label,{x:x+.2,y:y+.65,w:w-.4,h:.35,fontFace:FONT,fontSize:11,color:COLORS.coverLight,margin:0,fit:"shrink"});
    });
  }

  function addOverviewSlide(pptx,total,page){
    const slide=pptx.addSlide();
    slide.background={color:COLORS.white};
    slide.addText("OVERVIEW",{x:.5,y:.3,w:9,h:.28,fontFace:FONT,fontSize:12,bold:true,color:COLORS.teal,charSpacing:2,margin:0});
    slide.addText("What this report covers",{x:.5,y:.58,w:11.8,h:.72,fontFace:FONT,fontSize:26,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    slide.addText(`${page} / ${total}`,{x:12.0,y:7.02,w:.83,h:.3,fontFace:FONT,fontSize:10,color:COLORS.muted,align:"right",margin:0});
    const sections=[
      {n:"01",title:"PMC and Refusal Clusters",desc:"Campaign-wise PMC coverage and refusal cluster monitoring"},
      {n:"02",title:"Leftover",desc:"Boycotts, security and other reasons during the intra-campaign phase"},
      {n:"03",title:"SKP UC Categorization",desc:"Campaign-wise Union Council categories across South KP"},
      {n:"04",title:"Influencer Orientation",desc:"Orientation progress, influencer profile and community support across KP"}
    ];
    const w=6.06,h=2.35,gap=.2;
    sections.forEach((s,i)=>{
      const col=i%2,row=Math.floor(i/2);
      const x=.5+col*(w+gap),y=1.6+row*(h+gap);
      card(slide,pptx,x,y,w,h,.07);
      slide.addShape(pptx.ShapeType.ellipse,{x:x+.35,y:y+.42,w:.95,h:.95,fill:{color:COLORS.bg},line:{color:COLORS.bg}});
      slide.addText(s.n,{x:x+.35,y:y+.42,w:.95,h:.95,fontFace:FONT,fontSize:22,bold:true,color:COLORS.teal,align:"center",valign:"middle",margin:0});
      slide.addText(s.title,{x:x+1.5,y:y+.42,w:w-1.8,h:.6,fontFace:FONT,fontSize:18,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
      slide.addText(s.desc,{x:x+1.5,y:y+1.02,w:w-1.8,h:1.0,fontFace:FONT,fontSize:12,color:COLORS.muted,margin:0,fit:"shrink"});
    });
  }

  function addPmcSlides(pptx,data,total,page){
    const dash=data.dashboard;
    const latest=dash.series[dash.series.length-1]||{pmcRep:0,pmcCov:0,refRep:0,refCov:0};
    const districtsCount=new Set(dash.rows.map(r=>String(r.district||"").trim()).filter(Boolean)).size;
    const dist=districtTotals(dash);
    const unit=dist.unit,unitLow=unit.toLowerCase();

    // --- Slide 1: KPIs + district chart + top-5 chart ---
    let slide=pptx.addSlide();
    addPageChrome(slide,pptx,"PMC and Refusal Clusters","PMC coverage across districts",page,total);
    addKpiRow(slide,pptx,[
      {label:"# of PMCs",value:display(latest.pmcRep),note:"Reported this campaign",color:COLORS.teal},
      {label:"PMCs covered",value:display(latest.pmcCov),note:`${pctOf(latest.pmcCov,latest.pmcRep)}% coverage`,color:COLORS.green},
      {label:"Refusal clusters reported",value:display(latest.refRep),note:`Across ${districtsCount} districts`,color:COLORS.orange},
      {label:"Refusal clusters covered",value:display(latest.refCov),note:`${pctOf(latest.refCov,latest.refRep)}% coverage`,color:COLORS.maroon}
    ],1.5);
    addChartCard(slide,pptx,pptx.ChartType.bar,`${unit}-wise PMCs: Reported vs Covered`,dist.items.map(i=>i.district),[
      {name:"Reported",values:dist.items.map(i=>i.pmcRep),color:COLORS.teal},
      {name:"Covered",values:dist.items.map(i=>i.pmcCov),color:COLORS.orange}
    ],{x:.5,y:3.05,w:7.5,h:3.75},{});
    const top5Pmc=[...dist.items].sort((a,b)=>b.pmcRep-a.pmcRep).slice(0,5).reverse();
    addChartCard(slide,pptx,pptx.ChartType.bar,`Top 5 ${unitLow}s with PMCs`,top5Pmc.map(i=>i.district),[
      {name:"PMCs",values:top5Pmc.map(i=>i.pmcRep),color:COLORS.teal}
    ],{x:8.15,y:3.05,w:4.65,h:3.75},{horizontal:true});

    // --- Slide 2: refusal-cluster top-5 chart + full district table ---
    slide=pptx.addSlide();
    addPageChrome(slide,pptx,"PMC and Refusal Clusters","Refusal clusters: reported vs covered",page+1,total);
    const top5Ref=[...dist.items].sort((a,b)=>b.refRep-a.refRep).slice(0,5).reverse();
    addChartCard(slide,pptx,pptx.ChartType.bar,`Top 5 ${unitLow}s with refusal clusters`,top5Ref.map(i=>i.district),[
      {name:"Refusal clusters",values:top5Ref.map(i=>i.refRep),color:COLORS.orange}
    ],{x:.5,y:1.5,w:6.0,h:5.3},{horizontal:true});
    const sortedByRef=[...dist.items].sort((a,b)=>b.refRep-a.refRep);
    const tableRows=sortedByRef.map(i=>[i.district,display(i.refRep),display(i.refCov),`${pctOf(i.refCov,i.refRep)}%`]);
    const totalsRow=["Total",display(sum(dist.items,"refRep")),display(sum(dist.items,"refCov")),`${pctOf(sum(dist.items,"refCov"),sum(dist.items,"refRep"))}%`];
    addTableCard(slide,pptx,`${unit}-wise refusal clusters`,[unit,"Reported","Covered","Coverage"],[...tableRows,totalsRow],{x:6.7,y:1.5,w:6.1,h:5.3});

    // --- Slide 3: concentration chart + insight cards (replaces the static template map) ---
    slide=pptx.addSlide();
    addPageChrome(slide,pptx,"PMC and Refusal Clusters",`${unit} and UC-wise concentration`,page+2,total);
    const topConc=[...dist.items].sort((a,b)=>b.pmcRep-a.pmcRep).slice(0,10).reverse();
    addChartCard(slide,pptx,pptx.ChartType.bar,`${unit}-wise PMC concentration (top 10)`,topConc.map(i=>i.district),[
      {name:"PMCs reported",values:topConc.map(i=>i.pmcRep),color:COLORS.teal}
    ],{x:.5,y:1.5,w:7.5,h:5.3},{horizontal:true});
    const highest=[...dist.items].sort((a,b)=>b.pmcRep-a.pmcRep)[0];
    const coveredItems=dist.items.filter(i=>i.pmcRep>0);
    const lowest=coveredItems.length?[...coveredItems].sort((a,b)=>(a.pmcCov/a.pmcRep)-(b.pmcCov/b.pmcRep))[0]:null;
    addInsightCard(slide,pptx,8.15,1.5,4.65,1.6,"Highest PMC burden",highest?highest.district:"-",highest?`${display(highest.pmcRep)} PMCs reported`:"",COLORS.orange);
    addInsightCard(slide,pptx,8.15,3.25,4.65,1.6,"Lowest coverage",lowest?lowest.district:"-",lowest?`${pctOf(lowest.pmcCov,lowest.pmcRep)}% of PMCs covered`:"",COLORS.maroon);
    addInsightCard(slide,pptx,8.15,5.0,4.65,1.8,`${unit}s reporting PMCs`,display(dist.items.length),`Across ${districtsCount} districts`,COLORS.teal);
  }

  function addLeftoverSlides(pptx,data,total,page){
    const leftover=data.leftover,totals=leftover.totals;
    const reasonCard=key=>leftover.groups.find(g=>g.reason===key)||{Pending:0,Partial:0,Resolved:0,Other:0,target:0,coverage:0,missed:0};
    const boycott=reasonCard("Boycott"),security=reasonCard("Security"),hr=reasonCard("HR"),other=reasonCard("Other");
    const othersHr={
      Pending:hr.Pending+other.Pending,Partial:hr.Partial+other.Partial,Resolved:hr.Resolved+other.Resolved,Other:hr.Other+other.Other,
      target:hr.target+other.target,coverage:hr.coverage+other.coverage,missed:hr.missed+other.missed
    };
    const reportedOf=g=>g.Pending+g.Partial+g.Resolved+g.Other;

    // --- Slide 1: three reason cards + status donut + reason-in-detail chart ---
    let slide=pptx.addSlide();
    addPageChrome(slide,pptx,"Leftover","Leftover due to boycotts, security and others",page,total);
    const reasonBlocks=[
      {title:"Leftover due to Boycott",countLabel:"Reported boycotts",g:boycott,color:COLORS.maroon},
      {title:"Leftover due to Security",countLabel:"Reported security cases",g:security,color:COLORS.orange},
      {title:"Leftover due to Others and HR",countLabel:"Reported cases",g:othersHr,color:COLORS.teal}
    ];
    const cw=3.9,cgap=.22;
    reasonBlocks.forEach((b,i)=>{
      const x=.5+i*(cw+cgap),y=1.5,h=2.0;
      card(slide,pptx,x,y,cw,h,.07);
      slide.addText(b.title,{x:x+.25,y:y+.14,w:cw-.5,h:.35,fontFace:FONT,fontSize:13,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
      slide.addText(display(reportedOf(b.g)),{x:x+.25,y:y+.5,w:1.4,h:.6,fontFace:FONT,fontSize:28,bold:true,color:b.color,margin:0,fit:"shrink"});
      slide.addText(b.countLabel,{x:x+1.7,y:y+.68,w:cw-1.9,h:.45,fontFace:FONT,fontSize:11,color:COLORS.muted,margin:0,fit:"shrink"});
      const statuses=[["Resolved",b.g.Resolved],["Partial",b.g.Partial],["Not resolved",b.g.Pending+b.g.Other]];
      const statW=(cw-.5)/3;
      statuses.forEach((s,si)=>{
        const sx=x+.25+si*statW;
        slide.addText(display(s[1]),{x:sx,y:y+1.18,w:statW-.08,h:.32,fontFace:FONT,fontSize:16,bold:true,color:COLORS.navy,margin:0});
        slide.addText(s[0],{x:sx,y:y+1.5,w:statW-.08,h:.25,fontFace:FONT,fontSize:9.5,color:COLORS.muted,margin:0,fit:"shrink"});
      });
      slide.addText(`Target ${display(b.g.target)}  |  Covered ${display(b.g.coverage)}  |  Still missed ${display(b.g.missed)}`,{x:x+.25,y:y+1.78,w:cw-.5,h:.3,fontFace:FONT,fontSize:9,color:COLORS.muted,margin:0,fit:"shrink"});
    });
    addChartCard(slide,pptx,pptx.ChartType.doughnut,"Status",["Pending","Partial","Resolved"],[
      {name:"Cases",values:[totals.Pending,totals.Partial,totals.Resolved]}
    ],{x:.5,y:3.75,w:3.9,h:3.05},{colors:[COLORS.maroon,COLORS.orange,COLORS.green]});
    const labels=leftover.groups.map(g=>g.reason);
    addChartCard(slide,pptx,pptx.ChartType.bar,"Reason in detail",labels,[
      {name:"Pending",values:leftover.groups.map(g=>g.Pending),color:COLORS.maroon},
      {name:"Partial",values:leftover.groups.map(g=>g.Partial),color:COLORS.orange},
      {name:"Resolved",values:leftover.groups.map(g=>g.Resolved),color:COLORS.green}
    ],{x:4.6,y:3.75,w:8.2,h:3.05},{stacked:true});

    // --- Slide 2: pending boycott detail table ---
    slide=pptx.addSlide();
    addPageChrome(slide,pptx,"Leftover","Pending boycotts: details",page+1,total);
    const pending=leftover.rows.filter(r=>r.reason==="Boycott"&&r.status!=="Resolved").sort((a,b)=>b.missed-a.missed).slice(0,14);
    const rows=pending.map(r=>[r.district,r.campaign||"-",r.status,display(r.target),display(r.coverage),display(r.missed)]);
    addTableCard(slide,pptx,"",["District","Campaign","Status","Target","Covered","Leftover"],
      rows.length?rows:[["No unresolved boycott cases for the selected filters","-","-","-","-","-"]],
      {x:.5,y:1.5,w:12.3,h:5.3});

    // --- Slide 3: campaign-wise status trend + data-driven callouts ---
    slide=pptx.addSlide();
    addPageChrome(slide,pptx,"Leftover","Campaign-wise status trend",page+2,total);
    const trend=campaignStatusTrend(leftover.rows);
    addChartCard(slide,pptx,pptx.ChartType.bar,"Campaign-wise Status Trend",trend.map(t=>t.campaign),[
      {name:"Pending",values:trend.map(t=>t.Pending),color:COLORS.maroon},
      {name:"Partial",values:trend.map(t=>t.Partial),color:COLORS.orange},
      {name:"Resolved",values:trend.map(t=>t.Resolved),color:COLORS.green}
    ],{x:.5,y:1.5,w:12.3,h:4.1},{stacked:true});
    const biggest=["Pending","Partial","Resolved"].map(k=>({k,v:totals[k]})).sort((a,b)=>b.v-a.v)[0];
    const latestTrend=trend[trend.length-1];
    addInsightCard(slide,pptx,.5,5.75,3.9,1.1,`${biggest.k} is the largest group`,display(biggest.v),"across all recorded cases",COLORS.teal);
    addInsightCard(slide,pptx,4.6,5.75,3.9,1.1,"Pending in latest campaign",display(latestTrend?latestTrend.Pending:0),latestTrend?latestTrend.campaign:"-",COLORS.maroon);
    addInsightCard(slide,pptx,8.7,5.75,4.1,1.1,"Partial resolutions",display(totals.Partial),"cases only partly resolved",COLORS.orange);
  }

  function addSkpSlide(pptx,data,total,page){
    const skp=data.skp;
    const slide=pptx.addSlide();
    addPageChrome(slide,pptx,"SKP UC Categorization","UC categories across campaigns",page,total);
    addChartCard(slide,pptx,pptx.ChartType.bar,"Stacked UC counts: all campaigns",skp.series.map(i=>i.campaign),
      skp.categories.map((cat,idx)=>({name:cat,values:skp.series.map(i=>i[cat]),color:[COLORS.green,COLORS.navy,COLORS.orange,COLORS.teal,COLORS.border][idx]})),
      {x:.5,y:1.5,w:7.4,h:5.3},{stacked:true});
    const byDistrict=skpByDistrict(skp).slice(0,10);
    addChartCard(slide,pptx,pptx.ChartType.bar,"Categorized UCs by district (latest campaign)",byDistrict.map(d=>d.district),[
      {name:"Categorized UCs",values:byDistrict.map(d=>d.count),color:COLORS.teal}
    ],{x:8.1,y:1.5,w:4.7,h:5.3},{horizontal:true});
    addFooter(slide,`Campaign category values are summarized from ${display(skp.rows.length)} union council rows.`);
  }

  function addInfluencerContentSlides(pptx,data,total,page){
    const influencer=data.influencer,last=influencer.campaigns.length-1;
    const oriented=influencer.oriented[last]||0;
    const districtsCount=new Set(influencer.rows.map(r=>r.district)).size;
    const femaleCount=influencer.rows.filter(r=>/^f(emale)?$/i.test(r.gender)).length;

    let slide=pptx.addSlide();
    addPageChrome(slide,pptx,"Influencer Orientation","Orientation progress and influencer profile",page,total);
    addKpiRow(slide,pptx,[
      {label:"Influencers on roster",value:display(influencer.rows.length),note:`Across ${districtsCount} districts`,color:COLORS.teal},
      {label:"Oriented",value:display(oriented),note:`${pctOf(oriented,influencer.rows.length)}% of roster`,color:COLORS.green},
      {label:"Female influencers",value:display(femaleCount),note:`${pctOf(femaleCount,influencer.rows.length)}% of roster`,color:COLORS.orange},
      {label:"Refusal support",value:display(influencer.refusalYes),note:`${pctOf(influencer.refusalYes,influencer.rows.length)}% of roster`,color:COLORS.maroon}
    ],1.5);
    addChartCard(slide,pptx,pptx.ChartType.doughnut,"Influencers by gender",influencer.gender.map(g=>g[0]),[
      {name:"Influencers",values:influencer.gender.map(g=>g[1])}
    ],{x:.5,y:3.05,w:4.6,h:3.75},{colors:[COLORS.teal,COLORS.orange,COLORS.border]});
    const occ=influencer.occupations.slice(0,8).reverse();
    addChartCard(slide,pptx,pptx.ChartType.bar,"Top influencer types / occupations",occ.map(o=>o[0]),[
      {name:"Influencers",values:occ.map(o=>o[1]),color:COLORS.orange}
    ],{x:5.3,y:3.05,w:7.5,h:3.75},{horizontal:true});

    slide=pptx.addSlide();
    addPageChrome(slide,pptx,"Influencer Orientation","District summary",page+1,total);
    const districts=influencerDistrictSummary(influencer).slice(0,12);
    const rows=districts.map(d=>[d.district,display(d.roster),display(d.oriented),display(d.female),display(d.refusal),display(d.refusals)]);
    const totalsRow=["Total",display(sum(districts,"roster")),display(sum(districts,"oriented")),display(sum(districts,"female")),display(sum(districts,"refusal")),display(sum(districts,"refusals"))];
    addTableCard(slide,pptx,"",["District","Roster","Oriented","Female","Refusal support","Refusals covered"],[...rows,totalsRow],{x:.5,y:1.5,w:12.3,h:5.3});
  }

  function addSummarySlide(pptx,data,total,page){
    const slide=pptx.addSlide();
    addPageChrome(slide,pptx,"Summary","Key takeaways and next steps",page,total);
    const dash=data.dashboard,latest=dash.series[dash.series.length-1]||{pmcRep:0,pmcCov:0};
    const pctCov=pctOf(latest.pmcCov,latest.pmcRep);
    const dist=districtTotals(dash);
    const topTwo=[...dist.items].sort((a,b)=>b.pmcRep-a.pmcRep).slice(0,2).map(i=>i.district).join(" and ");
    const leftoverTotals=data.leftover.totals;
    const influencer=data.influencer,last=influencer.campaigns.length-1;
    const orientedPct=pctOf(influencer.oriented[last]||0,influencer.rows.length);
    const lowCovDist=[...dist.items].filter(i=>i.pmcRep>0).sort((a,b)=>(a.pmcCov/a.pmcRep)-(b.pmcCov/b.pmcRep))[0];

    const takeaways=[
      {n:"1",headline:`${pctCov}% of PMCs covered`,body:`${topTwo||"Top districts"} carry the highest PMC load and need continued attention.`,color:COLORS.teal},
      {n:"2",headline:`${display(leftoverTotals.Pending)} leftover cases pending`,body:`${display(leftoverTotals.Partial)} partially resolved across boycott, security and other reasons need follow-up before the next round.`,color:COLORS.orange},
      {n:"3",headline:`${orientedPct}% of influencers oriented`,body:"Prioritise orientation sessions in districts with the lowest coverage.",color:COLORS.maroon}
    ];
    const cw=3.9,gap=.22;
    takeaways.forEach((t,i)=>{
      const x=.5+i*(cw+gap),y=1.5,h=2.75;
      card(slide,pptx,x,y,cw,h,.07);
      slide.addShape(pptx.ShapeType.ellipse,{x:x+.3,y:y+.3,w:.7,h:.7,fill:{color:t.color},line:{color:t.color}});
      slide.addText(t.n,{x:x+.3,y:y+.3,w:.7,h:.7,fontFace:FONT,fontSize:20,bold:true,color:"FFFFFF",align:"center",valign:"middle",margin:0});
      slide.addText(t.headline,{x:x+.3,y:y+1.15,w:cw-.6,h:.5,fontFace:FONT,fontSize:16,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
      slide.addText(t.body,{x:x+.3,y:y+1.65,w:cw-.6,h:1.0,fontFace:FONT,fontSize:12,color:COLORS.muted,margin:0,fit:"shrink"});
    });
    card(slide,pptx,.5,4.5,12.3,2.2,.07);
    slide.addText("Next steps",{x:.75,y:4.65,w:11.8,h:.4,fontFace:FONT,fontSize:15,bold:true,color:COLORS.navy,margin:0});
    const steps=[
      `Review ${lowCovDist?lowCovDist.district:"low-coverage districts"} and other districts with PMC coverage below 85% and agree catch-up plans`,
      `Close pending boycott and security leftover cases (${display(leftoverTotals.Pending)} still pending)`,
      "Prioritise influencer orientation sessions where roster coverage is lowest"
    ].join("  |  ");
    slide.addText(steps,{x:.75,y:5.15,w:11.8,h:1.4,fontFace:FONT,fontSize:12,color:COLORS.dark,margin:0,fit:"shrink"});
  }

  function addClosingSlide(pptx){
    const slide=pptx.addSlide();
    slide.background={color:COLORS.navy};
    slide.addShape(pptx.ShapeType.ellipse,{x:10.3,y:-1.2,w:4.2,h:4.2,fill:{color:"14423A"},line:{color:"14423A"}});
    slide.addShape(pptx.ShapeType.ellipse,{x:11.6,y:5.7,w:2.2,h:2.2,fill:{color:COLORS.gold},line:{color:COLORS.gold}});
    slide.addText("Thank you",{x:.8,y:2.6,w:11.7,h:1.3,fontFace:FONT,fontSize:40,bold:true,color:"FFFFFF",margin:0,fit:"shrink"});
    slide.addText("PEOC - KP  |  SBC Dashboard",{x:.8,y:4.05,w:11.7,h:.8,fontFace:FONT,fontSize:18,color:COLORS.coverLight,margin:0});
  }

  const SCOPE_NAMES={
    all:"All Pages",
    dashboard:"PMC and Refusal Clusters",
    leftover:"Leftover",
    southKp:"SKP UC Categorization",
    influencer:"Influencer Orientation"
  };

  async function createPowerPoint(scope,data){
    const PptxGenJS=await loadScript("https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js",["PptxGenJS","pptxgen"]);
    const pptx=new PptxGenJS();
    // Har slide ke addText ko wrap karo taake data se aaye illegal characters XML mein na jayen
    const _addSlide=pptx.addSlide.bind(pptx);
    pptx.addSlide=(...a)=>{const sl=_addSlide(...a);const _t=sl.addText.bind(sl);
      sl.addText=(t,o)=>_t(Array.isArray(t)?t.map(r=>r&&typeof r.text==="string"?{...r,text:clean(r.text)}:r):clean(t),fixBox(o));return sl};
    pptx.layout="LAYOUT_WIDE";
    pptx.author="SBC Dashboard";
    pptx.subject=`Editable analysis for ${SCOPE_NAMES[scope]}`;
    pptx.title=`SBC Dashboard — ${SCOPE_NAMES[scope]}`;
    pptx.theme={headFontFace:FONT,bodyFontFace:FONT,lang:"en-US"};
    // Slide counts per section mirror SBC-Dashboard-Template.pptx exactly:
    // cover(1) + overview(1) + PMC(3) + Leftover(3) + SKP(1) + Influencer(2) + summary(1) + closing(1) = 13
    const COUNTS={dashboard:3,leftover:3,southKp:1,influencer:2};
    const builders={dashboard:addPmcSlides,leftover:addLeftoverSlides,southKp:addSkpSlide,influencer:addInfluencerContentSlides};
    const scopes=scope==="all"?["dashboard","leftover","southKp","influencer"]:[scope];
    const extra=scope==="all"?4:0;
    const total=scopes.reduce((n,key)=>n+COUNTS[key],extra);
    let page=1;
    if(scope==="all"){
      addCoverSlide(pptx,data,total);
      page=2;
      addOverviewSlide(pptx,total,page);
      page=3;
    }
    scopes.forEach(key=>{builders[key](pptx,data,total,page);page+=COUNTS[key]});
    if(scope==="all"){
      addSummarySlide(pptx,data,total,page);
      page+=1;
      addClosingSlide(pptx);
    }
    const timestamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,14);
    const suffix=scope==="all"?"All_Pages":scope.replace(/([a-z])([A-Z])/g,"$1_$2");
    const fileName=`SBC_${suffix}${filterTag()}_Analysis_${timestamp}.pptx`;
    await pptx.writeFile({fileName});
    return fileName;
  }

  function appendJsonSheet(XLSX,workbook,name,rows){
    const content=rows.length?rows:[{Information:"No records available for the selected scope."}];
    XLSX.utils.book_append_sheet(workbook,XLSX.utils.json_to_sheet(content),name);
  }

  function addDashboardExcel(XLSX,workbook,data){
    appendJsonSheet(XLSX,workbook,"PMC Campaigns",data.dashboard.series.map(item=>({
      Campaign:item.campaign,"PMCs reported":item.pmcRep,"PMCs covered":item.pmcCov,
      "Refusal clusters reported":item.refRep,"Refusal clusters covered":item.refCov,
      "Children reported":item.children,"Children covered":item.childrenCov
    })));
    appendJsonSheet(XLSX,workbook,"PMC UC Data",data.dashboard.rows.map(row=>({
      Campaign:row.campaign,District:row.district,UC:row.uc,
      "PMCs reported":number(row.pmc_reported),"PMCs covered":number(row.pmc_covered),
      "Refusal clusters reported":number(row.refusal_clusters_reported),
      "Refusal clusters covered":number(row.refusal_clusters_covered),
      "Children reported":number(row.reported_children),"Children covered":number(row.covered_children)
    })));
  }

  function addLeftoverExcel(XLSX,workbook,data){
    appendJsonSheet(XLSX,workbook,"Leftover Analysis",data.leftover.groups.map(item=>({
      Reason:item.reason,Cases:item.Pending+item.Partial+item.Resolved+item.Other,
      Pending:item.Pending,Partial:item.Partial,Resolved:item.Resolved,Other:item.Other,
      Target:item.target,Coverage:item.coverage,"Still missed":item.missed
    })));
    appendJsonSheet(XLSX,workbook,"Leftover Records",data.leftover.rows.map(row=>({
      Campaign:row.campaign,District:row.district,Reason:row.reason,Status:row.status,
      Target:row.target,Coverage:row.coverage,"Still missed":row.missed
    })));
  }

  function addSouthKpExcel(XLSX,workbook,data){
    appendJsonSheet(XLSX,workbook,"SKP Campaigns",data.skp.series.map(item=>({
      Campaign:item.campaign,...Object.fromEntries(data.skp.categories.map(category=>[category,item[category]]))
    })));
    XLSX.utils.book_append_sheet(workbook,XLSX.utils.aoa_to_sheet([data.skp.headers,...data.skp.rows]),"SKP UC Data");
  }

  function addInfluencerExcel(XLSX,workbook,data){
    const influencer=data.influencer;
    appendJsonSheet(XLSX,workbook,"Orientation Progress",influencer.campaigns.map((campaign,index)=>({
      Campaign:campaign,Roster:influencer.rows.length,Oriented:influencer.oriented[index],
      "Orientation rate":influencer.rows.length?influencer.oriented[index]/influencer.rows.length:0
    })));
    appendJsonSheet(XLSX,workbook,"Influencer Profile",[
      ...influencer.gender.map(([category,count])=>({Dimension:"Gender",Category:category,Count:count})),
      ...influencer.occupations.map(([category,count])=>({Dimension:"Occupation",Category:category,Count:count}))
    ]);
    appendJsonSheet(XLSX,workbook,"Influencer Support",influencer.support.map(item=>({
      Indicator:item.label,Yes:item.yes,No:item.no,"Other / not stated":item.other
    })));
    const districts=new Map();
    influencer.rows.forEach(row=>{
      if(!districts.has(row.district)){
        districts.set(row.district,{District:row.district,Influencers:0,Female:0,"Refusal support yes":0,"Refusals covered":0});
        influencer.campaigns.forEach(campaign=>districts.get(row.district)[`Oriented · ${campaign}`]=0);
      }
      const group=districts.get(row.district);
      group.Influencers++;
      group.Female+=/^f(emale)?$/i.test(row.gender)?1:0;
      group["Refusal support yes"]+=/^yes$/i.test(row.refusal)?1:0;
      group["Refusals covered"]+=row.refusals;
      influencer.campaigns.forEach(campaign=>group[`Oriented · ${campaign}`]+= /^oriented$/i.test(row.orientations[campaign])?1:0);
    });
    appendJsonSheet(XLSX,workbook,"Influencer Districts",[...districts.values()].sort((a,b)=>b.Influencers-a.Influencers));
  }

  async function createExcel(scope,data){
    const XLSX=await loadScript("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",["XLSX"]);
    const workbook=XLSX.utils.book_new();
    const builders={
      dashboard:()=>addDashboardExcel(XLSX,workbook,data),
      leftover:()=>addLeftoverExcel(XLSX,workbook,data),
      southKp:()=>addSouthKpExcel(XLSX,workbook,data),
      influencer:()=>addInfluencerExcel(XLSX,workbook,data)
    };
    const scopes=scope==="all"?Object.keys(builders):[scope];
    scopes.forEach(key=>builders[key]());
    if(!workbook.SheetNames.length)throw new Error(`No Excel sheets were created for ${SCOPE_NAMES[scope]}.`);
    const timestamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,14);
    const suffix=scope==="all"?"All_Pages":scope.replace(/([a-z])([A-Z])/g,"$1_$2");
    const fileName=`SBC_${suffix}${filterTag()}_Analysis_${timestamp}.xlsx`;
    XLSX.writeFile(workbook,fileName);
    return fileName;
  }

  async function createReport(scope,format){
    ACTIVE=readFilters();
    const data=await loadDataForScope(scope,format);
    return format==="xlsx"?createExcel(scope,data):createPowerPoint(scope,data);
  }

  document.querySelectorAll("[data-full-report-format]").forEach(button=>{
    button.addEventListener("click",async()=>{
      const scopeSelect=document.querySelector("[data-full-report-scope]");
      const scope=scopeSelect?scopeSelect.value:"all";
      const format=button.dataset.fullReportFormat;
      const buttons=[...document.querySelectorAll("[data-full-report-format]")];
      const label=button.querySelector(".side-label");
      const original=label?label.textContent:"Export report";
      buttons.forEach(item=>item.disabled=true);
      button.setAttribute("aria-busy","true");
      if(label)label.textContent="Preparing…";
      button.title=`Preparing ${SCOPE_NAMES[scope]||scope} ${format.toUpperCase()} export.`;
      try{
        const fileName=await createReport(scope,format);
        if(label)label.textContent="Downloaded";
        button.title=`Downloaded ${fileName}`;
        window.setTimeout(()=>{if(label)label.textContent=original;button.title=`Export selected scope as ${format.toUpperCase()}`;},3500);
      }catch(error){
        console.error(`${format.toUpperCase()} report export failed`,error);
        if(label)label.textContent="Export failed — retry";
        button.title=error.message||String(error);
      }finally{
        buttons.forEach(item=>item.disabled=false);
        button.removeAttribute("aria-busy");
      }
    });
  });
})();
