(function(){
  const SOURCES={
    refusal:"https://docs.google.com/spreadsheets/d/e/2PACX-1vTI6Rm9mew2ZA7-wkiFrSo-zwXFLlJL5MM8JxbU4LU1hItHwkFiLIdxnINKbAx39Q/pub?gid=1870356159&single=true&output=csv",
    leftover:"https://docs.google.com/spreadsheets/d/e/2PACX-1vSWZJ_Cdf4_3Ckx-ej3r0y5fpSmZhps5rntujgak8RUHbhaeM5827QWczB5SChFVJ7aYdQnj-kiUHR8/pub?single=true&output=csv",
    southKp:"https://docs.google.com/spreadsheets/d/e/2PACX-1vS9YKOlcfGB2J7dd4Q1UzncP0UU-gOdeBOkmtPa3kiKslcQzDMgdBxnE3vRWk6JVQ/pub?output=xlsx",
    influencer:"https://docs.google.com/spreadsheets/d/e/2PACX-1vQ20ReitLDEfHdBdElE9rZ_2-ZscPcCsyZ9uZj5S_sXA5uX_UJ7jdJIOZ4T5E5ekizH_Vsua9-xYiL-/pub?output=csv&gid=0"
  };
  /* Colors of SBC_Dashboard_Template.pptx (navy / teal / amber / red)
     so the exported PPTX matches the template's palette exactly. */
  const COLORS={
    navy:"0B3C5D",     // dk2 — titles, KPI values, navy chart series
    teal:"1B998B",     // accent1 — eyebrow labels, primary series
    gold:"F4A259",     // accent2 — cover accents
    green:"4FA37C",     // accent3 — positive / resolved series
    orange:"F4A259",    // accent4 — secondary series
    maroon:"D1495B",    // accent5 — negative / pending series
    blue:"3D7EA6",      // accent6 — extra series
    muted:"52606D",     // body / caption text
    border:"DDE4EA",    // card borders / gridlines
    bg:"EEF4F7",        // light card fill (badges, alt table rows)
    dark:"1F2933",      // body text
    coverLight:"CFE3EE",// light text on navy cover/closing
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
    const custom=typeof window.getDashboardFilters==="function"?window.getDashboardFilters():(typeof S!=="undefined"&&S&&S.campaigns instanceof Set&&S.districts instanceof Set&&Array.isArray(S.allCampaigns)?{campaign:S.campaigns.size===S.allCampaigns.length?[]:[...S.campaigns],district:S.districts.size===S.allDistricts.length?[]:[...S.districts]}:null); // Refusal Profiling page: its own filter state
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
     TEMPLATE RENDER HELPERS — design of SBC_Dashboard_Template.pptx
     Cambria titles / Calibri body, navy + teal palette, light-tint cards,
     teal section tag, footer + slide number from the SBC_CONTENT layout.
     Every chart / table / KPI carries an objectName (CH_*, TBL_*, KPIn_*)
     so the exported deck stays easy to find things in and re-script.
     ============================================================ */
  const HFONT="Cambria";
  let SECTIONS=new Set();

  function defineLayouts(pptx){
    pptx.defineSlideMaster({title:"SBC_TITLE",background:{color:COLORS.navy},objects:[
      {rect:{x:8.6,y:-1,w:6,h:6,fill:{color:COLORS.teal,transparency:70}}},
      {rect:{x:10.2,y:3.4,w:5,h:5,fill:{color:COLORS.gold,transparency:75}}},
      {placeholder:{options:{name:"title",type:"title",x:.8,y:1.6,w:8.5,h:1.5,fontFace:HFONT,fontSize:44,bold:true,color:"FFFFFF",align:"left",valign:"bottom"},text:""}},
      {placeholder:{options:{name:"sub",type:"body",x:.8,y:3.25,w:8.5,h:1.5,fontFace:FONT,fontSize:18,color:COLORS.coverLight,align:"left",valign:"top"},text:""}}
    ]});
    pptx.defineSlideMaster({title:"SBC_CONTENT",background:{color:COLORS.white},
      slideNumber:{x:12.13,y:7.02,w:.6,h:.3,fontFace:FONT,fontSize:10,color:COLORS.dark,align:"right"},objects:[
      {text:{text:"SBC Dashboard Report",options:{x:.6,y:7.02,w:6,h:.3,fontFace:FONT,fontSize:10,color:COLORS.dark,margin:0}}},
      {placeholder:{options:{name:"title",type:"title",x:.6,y:.3,w:9.5,h:.65,fontFace:HFONT,fontSize:28,bold:true,color:COLORS.navy,align:"left",valign:"middle"},text:""}},
      {placeholder:{options:{name:"sub",type:"body",x:.6,y:.95,w:9.5,h:.4,fontFace:FONT,fontSize:13,color:COLORS.dark,align:"left",valign:"top"},text:""}}
    ]});
  }

  function contentSlide(pptx,section,title,sub){
    if(!SECTIONS.has(section)){pptx.addSection({title:section});SECTIONS.add(section)}
    const slide=pptx.addSlide({masterName:"SBC_CONTENT",sectionTitle:section});
    slide.addText(title,{placeholder:"title"});
    const note=filterNote();
    slide.addText(note?`${sub}  |  ${note}`:sub,{placeholder:"sub",fit:"shrink"});
    slide.addText(section,{x:10.3,y:.4,w:2.43,h:.34,shape:pptx.ShapeType.roundRect,rectRadius:.17,fill:{color:COLORS.teal},color:"FFFFFF",fontFace:FONT,fontSize:11,bold:true,align:"center",valign:"middle",margin:0,fit:"shrink",objectName:"SectionTag"});
    return slide;
  }

  function card(slide,pptx,x,y,w,h,radius){
    slide.addShape(pptx.ShapeType.roundRect,{x,y,w,h,rectRadius:radius||.08,fill:{color:COLORS.bg},objectName:"Card"});
  }

  function addKpiRow(slide,pptx,cards,y){
    const gap=.3,w=(12.13-gap*(cards.length-1))/cards.length,h=1.3;
    cards.forEach((c,i)=>{
      const x=.6+i*(w+gap),v=String(c.value);
      card(slide,pptx,x,y,w,h);
      slide.addText(v,{x:x+.2,y:y+.12,w:w-.4,h:.65,fontFace:FONT,fontSize:v.length>8?20:32,bold:true,color:c.color||COLORS.navy,margin:0,fit:"shrink",objectName:`KPI${i+1}_Value`});
      slide.addText(c.label,{x:x+.2,y:y+.8,w:w-.4,h:.28,fontFace:FONT,fontSize:13,color:COLORS.dark,margin:0,fit:"shrink",objectName:`KPI${i+1}_Label`});
      if(c.note)slide.addText(c.note,{x:x+.2,y:y+1.02,w:w-.4,h:.24,fontFace:FONT,fontSize:10.5,color:COLORS.muted,margin:0,fit:"shrink",objectName:`KPI${i+1}_Note`});
    });
  }

  function addChartCard(slide,pptx,type,title,labels,series,box,options){
    const {horizontal,stacked,percent,colors:customColors,name,...chartOptions}=options||{};
    const isBar=type===pptx.ChartType.bar,isDonut=type===pptx.ChartType.doughnut;
    card(slide,pptx,box.x,box.y,box.w,box.h);
    slide.addText(title,{x:box.x+.25,y:box.y+.14,w:box.w-.5,h:.34,fontFace:FONT,fontSize:15,bold:true,color:COLORS.navy,margin:0,fit:"shrink",objectName:`${name||"CH"}_Title`});
    const safeLabels=(labels||[]).map(l=>clean(l)||"-");
    const palette=[COLORS.teal,COLORS.orange,COLORS.maroon,COLORS.blue,COLORS.green,COLORS.navy,COLORS.muted];
    const safeSeries=(series||[]).map((item,i)=>({
      name:clean(item.name)||`Series ${i+1}`,
      values:safeLabels.map((_,k)=>number(item.values&&item.values[k])),
      color:/^[0-9A-Fa-f]{6}$/.test(item.color||"")?item.color:palette[i%palette.length]
    }));
    if(!safeLabels.length||!safeSeries.length||(isDonut&&safeSeries[0].values.every(v=>v===0))){
      slide.addText("No data available for the selected filters",{x:box.x+.25,y:box.y+box.h/2-.2,w:box.w-.5,h:.4,fontFace:FONT,fontSize:12,color:COLORS.muted,align:"center",margin:0});
      return;
    }
    const chartData=safeSeries.map(item=>({name:item.name,labels:safeLabels,values:item.values}));
    const safeColors=isDonut?(customColors||safeLabels.map((_,i)=>palette[i%palette.length])):safeSeries.map(item=>item.color);
    const grouped=stacked||percent;
    slide.addChart(type,chartData,{
      x:box.x+.1,y:box.y+.55,w:box.w-.2,h:box.h-.65,objectName:name||"CH",
      chartColors:safeColors,
      showLegend:series.length>1||isDonut,legendPos:isDonut?"r":"b",legendFontFace:FONT,legendFontSize:10,legendColor:COLORS.muted,
      catAxisLabelFontFace:FONT,catAxisLabelFontSize:10,catAxisLabelColor:COLORS.muted,catAxisLineColor:COLORS.border,catAxisMajorTickMark:"none",
      valAxisLabelFontFace:FONT,valAxisLabelFontSize:10,valAxisLabelColor:COLORS.muted,valAxisMinVal:0,valAxisLineColor:COLORS.border,valAxisMajorTickMark:"none",
      valGridLine:{color:COLORS.border,size:.5,style:"solid"},catGridLine:{style:"none"},
      showTitle:false,showValue:!isDonut,dataLabelFontFace:FONT,dataLabelFontSize:9,
      dataLabelColor:grouped?"FFFFFF":COLORS.muted,dataLabelFormatCode:"#,##0;-#,##0;;",
      ...(isBar?{barDir:horizontal?"bar":"col",barGrouping:percent?"percentStacked":stacked?"stacked":"clustered",barGapWidthPct:55,dataLabelPosition:grouped?"ctr":"outEnd"}:{}),
      ...(isDonut?{holeSize:55,showPercent:true,dataLabelFormatCode:"0%",dataLabelColor:"FFFFFF",dataLabelFontSize:11}:{}),
      ...(type===pptx.ChartType.line?{dataLabelPosition:"t",lineDataSymbolSize:7}:{}),
      ...chartOptions
    });
  }

  function addTableCard(slide,pptx,title,headers,rows,box,name){
    card(slide,pptx,box.x,box.y,box.w,box.h);
    if(title)slide.addText(title,{x:box.x+.25,y:box.y+.14,w:box.w-.5,h:.32,fontFace:FONT,fontSize:15,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    const top=box.y+(title?.55:.15);
    const headRow=headers.map(h=>({text:clean(h),options:{bold:true,color:"FFFFFF",fill:{color:COLORS.navy},fontFace:FONT,fontSize:11,align:"center",valign:"middle"}}));
    const bodyRows=rows.map((r,ri)=>{
      const isTotal=ri===rows.length-1&&/^total$/i.test(String(r[0]));
      return r.map((cell,ci)=>({text:clean(cell),options:{fontFace:FONT,fontSize:11,bold:isTotal,color:isTotal?COLORS.navy:COLORS.dark,
        fill:{color:isTotal?COLORS.border:(ri%2?COLORS.bg:COLORS.white)},align:ci===0?"left":"center",valign:"middle"}}));
    });
    slide.addTable([headRow,...bodyRows],{x:box.x+.15,y:top,w:box.w-.3,h:Math.min(box.h-(title?.75:.3),.34*(rows.length+1)),
      fontFace:FONT,fontSize:11,border:{type:"solid",color:COLORS.border,pt:.5},autoPage:false,valign:"middle",objectName:name||"TBL"});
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

  const EXCLUDED_LEFTOVER_CAMPAIGN=/\bNID[\s_\-]*(feb|february)[\s_\-,'’]*(20)?24\b/i; // hidden from the Leftover reports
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

  /* ---------- REFUSAL PROFILING (same sheet + column detection as refusal-profiling.html) ---------- */
  function readRefusal(parsed){
    const headers=parsed.meta.fields||[];
    const hn=h=>String(h).toLowerCase().replace(/[^a-z0-9]+/g," ").trim();
    const H=headers.map(h=>({h,n:hn(h)}));
    const pick=tests=>{for(const t of tests){const f=H.find(x=>t.test(x.n));if(f)return f.h}return null};
    const col={
      campaign:pick([/^campaign$/,/campaign/,/^(round|sia|snid|nid)\b/]),
      district:pick([/^district$/,/^district name$/,/district(?! code| id)/]),
      uc:pick([/^uc$/,/^uc name$/,/\buc\b/,/union council/]),
      child:pick([/^child name$/,/child.*name/,/^name$/,/child/]),
      reason:pick([/^reason/,/reason/]),
      status:pick([/still/,/status/,/outcome|result|convert/])
    };
    if(col.status&&col.status===col.reason)col.status=null;
    const missing=["campaign","district"].filter(k=>!col[k]);
    if(missing.length)throw new Error(`Refusal Profiling: could not find the ${missing.join(" / ")} column in the sheet.`);
    const cl=v=>String(v??"").replace(/\s+/g," ").trim();
    const covered=v=>{const t=cl(v);if(/^(yes|y|true|1)$/i.test(t))return true;if(/not\s*(vaccinat|covered|convert|accept)|unvaccinat/i.test(t))return false;return /vaccinat|covered|convert|accept/i.test(t)};
    const all=parsed.data.map(r=>{
      const campaign=cl(r[col.campaign]),district=cl(r[col.district]);
      if(!campaign||!district||(col.child&&!cl(r[col.child])))return null;
      return {campaign,district,uc:col.uc?cl(r[col.uc]):"",reason:(col.reason&&cl(r[col.reason]))||"Not recorded",status:col.status?cl(r[col.status]):"",cov:!!col.status&&covered(r[col.status])};
    }).filter(Boolean);
    resolveDistricts(all.map(r=>r.district));resolveCampaigns(all.map(r=>r.campaign));
    const rows=all.filter(r=>inCampaigns(r.campaign,ACTIVE.campaign)&&inList(r.district,ACTIVE.district));
    if(!rows.length)throw new Error(`Refusal Profiling: no records for the selected filters (${filterNote()||"none"}).`);
    const group=keyFn=>{const m=new Map();rows.forEach(r=>{const k=keyFn(r);if(!m.has(k))m.set(k,{label:k,total:0,covered:0});const o=m.get(k);o.total++;if(r.cov)o.covered++});return [...m.values()]};
    const first=new Map();rows.forEach((r,i)=>{if(!first.has(r.campaign))first.set(r.campaign,i)});
    const byCampaign=group(r=>r.campaign).sort((a,b)=>campaignOrder(a.label)-campaignOrder(b.label)||first.get(a.label)-first.get(b.label));
    const byDistrict=group(r=>r.district).sort((a,b)=>b.total-a.total||a.label.localeCompare(b.label));
    const rc=new Map();rows.forEach(r=>rc.set(r.reason,(rc.get(r.reason)||0)+1));
    const sorted=[...rc.entries()].sort((a,b)=>b[1]-a[1]).map(x=>x[0]);
    const top=sorted.slice(0,6),topSet=new Set(top),reasons=sorted.length>top.length?[...top,"Other"]:top;
    const matrix=(labels,keyFn)=>reasons.map(re=>({name:re,values:labels.map(l=>rows.filter(r=>keyFn(r)===l&&(topSet.has(r.reason)?r.reason:"Other")===re).length)}));
    const campLabels=byCampaign.map(x=>x.label),distLabels=byDistrict.slice(0,10).map(x=>x.label);
    return {rows,hasStatus:!!col.status,byCampaign,byDistrict,reasons,topReason:sorted[0]||"-",
      campLabels,distLabels,campMatrix:matrix(campLabels,r=>r.campaign),distMatrix:matrix(distLabels,r=>r.district),
      totals:{total:rows.length,covered:rows.filter(r=>r.cov).length,districts:new Set(rows.map(r=>r.district)).size,ucs:new Set(rows.filter(r=>r.uc).map(r=>r.district+"|"+r.uc)).size}};
  }

  async function loadDataForScope(scope,format){
    const needsPapa=scope==="all"||["dashboard","refusal","leftover","influencer"].includes(scope);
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
      refusal:async()=>{
        const csv=await parseCsv(SOURCES.refusal,"Refusal Profiling");
        return {refusal:readRefusal(csv)};
      },
      leftover:async()=>{
        const manifestUrl=new URL("data/leftover-campaign-sheets.json",location.href).href;
        const manifest=JSON.parse(await fetchText(manifestUrl,"Leftover campaign list"));
        if(!Array.isArray(manifest)||!manifest.length)throw new Error("Leftover campaign list is empty or invalid.");
        await loadScript("https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js",["Papa"]);
        const sheets=await Promise.all(manifest.filter(sheet=>!EXCLUDED_LEFTOVER_CAMPAIGN.test(String(sheet&&sheet.name||""))).map(async sheet=>{
          const url=new URL(SOURCES.leftover);url.searchParams.set("gid",String(sheet.gid));
          const csv=await parseCsv(url.href,`Leftover campaign "${sheet.name}"`);
          return readLeftover(csv.data,csv.meta.fields,sheet.name).rows;
        }));
        const allLeftover=sheets.flat().filter(row=>!EXCLUDED_LEFTOVER_CAMPAIGN.test(String(row.campaign||"")));resolveDistricts(allLeftover.map(row=>row.district));resolveCampaigns(allLeftover.map(row=>row.campaign));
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
     SLIDE BUILDERS — one function per module of the template
     (Refusal Profiling has no data source in this export script,
      so its template slides are not generated.)
     ============================================================ */
  const L={x:.6,w:5.9},R={x:6.83,w:5.9};

  function addCoverSlide(pptx,data){
    const slide=pptx.addSlide({masterName:"SBC_TITLE"});
    const now=new Date();
    slide.addText("SBC Dashboard Report",{placeholder:"title"});
    slide.addText(`Campaign: ${filterNote()||"All campaigns"}\nGenerated: ${now.toLocaleDateString()} ${now.toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"})}\nPEOC - KP`,{placeholder:"sub"});
    [["PMC / cluster rows",data.dashboard.rows.length],["Refusal records",data.refusal.rows.length],["Leftover cases",data.leftover.rows.length],["South KP UCs",data.skp.rows.length],["Influencers",data.influencer.rows.length]].forEach(([label,value],i)=>{
      const w=2.2,x=.8+i*(w+.15),y=5.6;
      slide.addShape(pptx.ShapeType.roundRect,{x,y,w,h:1.1,rectRadius:.09,fill:{color:"164E75"},objectName:`Cover_Card${i+1}`});
      slide.addText(display(value),{x:x+.2,y:y+.1,w:w-.4,h:.5,fontFace:FONT,fontSize:24,bold:true,color:"FFFFFF",margin:0,fit:"shrink"});
      slide.addText(label,{x:x+.2,y:y+.65,w:w-.4,h:.35,fontFace:FONT,fontSize:12,color:COLORS.coverLight,margin:0,fit:"shrink"});
    });
  }

  function addOverviewSlide(pptx){
    const slide=contentSlide(pptx,"Overview","Report Contents","Dashboard modules covered in this report");
    [["PMC and Refusal Clusters","Reported vs covered, top districts, campaign trends"],["Refusal Profiling","Total vs covered refusals and reasons"],["Leftover","Boycotts, security and other reasons"],["SKP UC Categorization","Campaign-wise UC categories, South KP"],["Influencer Orientation","Orientation progress and community support"]].forEach(([t,d],i)=>{
      const w=2.25,x=.6+i*(w+.22);
      card(slide,pptx,x,1.7,w,4.6);
      slide.addText(String(i+1),{x:x+.2,y:1.95,w:.7,h:.7,shape:pptx.ShapeType.ellipse,fill:{color:COLORS.teal},color:"FFFFFF",fontFace:FONT,fontSize:22,bold:true,align:"center",valign:"middle",margin:0});
      slide.addText(t,{x:x+.2,y:2.9,w:w-.4,h:1,fontFace:FONT,fontSize:18,bold:true,color:COLORS.navy,margin:0,valign:"top",objectName:`Module${i+1}_Name`});
      slide.addText(d,{x:x+.2,y:4,w:w-.4,h:1.6,fontFace:FONT,fontSize:14,color:COLORS.dark,margin:0,valign:"top",objectName:`Module${i+1}_Desc`});
    });
  }

  function addPmcSlides(pptx,data){
    const S="PMC and Refusal Clusters",dash=data.dashboard,B=pptx.ChartType.bar,LN=pptx.ChartType.line;
    const latest=dash.series[dash.series.length-1]||{pmcRep:0,pmcCov:0,refRep:0,refCov:0};
    const districtsCount=new Set(dash.rows.map(r=>String(r.district||"").trim()).filter(Boolean)).size;
    const dist=districtTotals(dash),unit=dist.unit,items=dist.items,camps=dash.series.map(s=>s.campaign);
    let s=contentSlide(pptx,S,"PMC and Refusal Cluster Status","Campaign-wise overview");
    addKpiRow(s,pptx,[
      {label:"# of PMCs",value:display(latest.pmcRep),note:"Latest campaign",color:COLORS.navy},
      {label:"PMCs covered",value:display(latest.pmcCov),note:`${pctOf(latest.pmcCov,latest.pmcRep)}% coverage`,color:COLORS.teal},
      {label:"Refusal clusters reported",value:display(latest.refRep),note:`Across ${districtsCount} districts`,color:COLORS.maroon},
      {label:"Refusal clusters covered",value:display(latest.refCov),note:`${pctOf(latest.refCov,latest.refRep)}% coverage`,color:COLORS.orange}],1.6);
    addChartCard(s,pptx,LN,"Campaign-wise PMC Trend",camps,[{name:"Reported",values:dash.series.map(x=>x.pmcRep),color:COLORS.teal},{name:"Covered",values:dash.series.map(x=>x.pmcCov),color:COLORS.orange}],{x:L.x,y:3.1,w:L.w,h:3.7},{name:"CH_PMC_Trend"});
    addChartCard(s,pptx,LN,"Campaign-wise Refusal Cluster Trend",camps,[{name:"Reported",values:dash.series.map(x=>x.refRep),color:COLORS.maroon},{name:"Broken",values:dash.series.map(x=>x.refCov),color:COLORS.orange}],{x:R.x,y:3.1,w:R.w,h:3.7},{name:"CH_RC_Trend"});
    s=contentSlide(pptx,S,`${unit}-wise Status`,dist.campaign?`Reported vs covered | ${dist.campaign}`:"Reported vs covered");
    const lab=items.map(i=>i.district);
    addChartCard(s,pptx,B,`${unit}-wise PMCs: Reported vs Covered`,lab,[{name:"Reported",values:items.map(i=>i.pmcRep),color:COLORS.teal},{name:"Covered",values:items.map(i=>i.pmcCov),color:COLORS.orange}],{x:L.x,y:1.6,w:L.w,h:5.2},{name:"CH_District_PMC"});
    addChartCard(s,pptx,B,`${unit}-wise Refusal Clusters: Reported vs Covered`,lab,[{name:"Reported",values:items.map(i=>i.refRep),color:COLORS.maroon},{name:"Covered",values:items.map(i=>i.refCov),color:COLORS.orange}],{x:R.x,y:1.6,w:R.w,h:5.2},{name:"CH_District_RC"});
    s=contentSlide(pptx,S,`Top 10 ${unit}s`,"Ranked by PMCs and refusal clusters");
    const tp=[...items].sort((a,b)=>b.pmcRep-a.pmcRep).slice(0,10).reverse(),tr=[...items].sort((a,b)=>b.refRep-a.refRep).slice(0,10).reverse();
    addChartCard(s,pptx,B,`Top 10 ${unit}s with PMCs`,tp.map(i=>i.district),[{name:"PMCs",values:tp.map(i=>i.pmcRep),color:COLORS.teal}],{x:L.x,y:1.6,w:L.w,h:5.2},{name:"CH_Top10_PMC",horizontal:true});
    addChartCard(s,pptx,B,`Top 10 ${unit}s with Refusal Clusters`,tr.map(i=>i.district),[{name:"Refusal clusters",values:tr.map(i=>i.refRep),color:COLORS.maroon}],{x:R.x,y:1.6,w:R.w,h:5.2},{name:"CH_Top10_RC",horizontal:true});
  }

  function addRefusalSlides(pptx,data){
    const rf=data.refusal,S="Refusal Profiling",B=pptx.ChartType.bar,t=rf.totals;
    let s=contentSlide(pptx,S,"Refusal Profiling","Total and covered refusals by campaign, district and reason");
    addKpiRow(s,pptx,[
      {label:"Total refusals",value:display(t.total),note:rf.hasStatus?`${display(t.covered)} covered (${pctOf(t.covered,t.total)}%)`:"",color:COLORS.maroon},
      {label:"Districts affected",value:display(t.districts),color:COLORS.navy},
      {label:"UCs affected",value:display(t.ucs),color:COLORS.blue},
      {label:"Top reason of refusal",value:rf.topReason,color:COLORS.orange}],1.6);
    const ser=(arr,names)=>[{name:"Total",values:arr.map(x=>x.total),color:COLORS.maroon},...(rf.hasStatus?[{name:"Covered",values:arr.map(x=>x.covered),color:COLORS.teal}]:[])];
    const dd=rf.byDistrict.slice(0,12);
    addChartCard(s,pptx,B,"Campaign-wise Refusals: Total vs Covered",rf.byCampaign.map(x=>x.label),ser(rf.byCampaign),{x:L.x,y:3.1,w:L.w,h:3.7},{name:"CH_Campaign_Refusals"});
    addChartCard(s,pptx,B,"District-wise Refusals: Total vs Covered",dd.map(x=>x.label),ser(dd),{x:R.x,y:3.1,w:R.w,h:3.7},{name:"CH_District_Refusals"});
    s=contentSlide(pptx,S,"Reasons of Refusal","Share of total refusals (%)");
    addChartCard(s,pptx,B,"Campaign-wise Reasons of Refusal",rf.campLabels,rf.campMatrix,{x:L.x,y:1.6,w:L.w,h:5.2},{name:"CH_Campaign_Reasons",percent:true});
    addChartCard(s,pptx,B,"District-wise Reasons of Refusal (top 10)",rf.distLabels,rf.distMatrix,{x:R.x,y:1.6,w:R.w,h:5.2},{name:"CH_District_Reasons",percent:true,horizontal:true});
  }

  function addLeftoverSlides(pptx,data){
    const lo=data.leftover,t=lo.totals,B=pptx.ChartType.bar;
    const s=contentSlide(pptx,"Leftover","Leftover","Boycotts, security and other reasons | Intra-campaign phase");
    addChartCard(s,pptx,B,"Leftover by Reason and Status",lo.groups.map(g=>g.reason),[
      {name:"Pending",values:lo.groups.map(g=>g.Pending),color:COLORS.maroon},{name:"Partial",values:lo.groups.map(g=>g.Partial),color:COLORS.orange},{name:"Resolved",values:lo.groups.map(g=>g.Resolved),color:COLORS.teal}],
      {x:.6,y:1.6,w:6.2,h:5.2},{name:"CH_Leftover_Reason",stacked:true});
    addChartCard(s,pptx,pptx.ChartType.doughnut,"Status",["Pending","Partial","Resolved"],[{name:"Cases",values:[t.Pending,t.Partial,t.Resolved]}],{x:7.03,y:1.6,w:5.7,h:2.5},{name:"CH_Leftover_Status",colors:[COLORS.maroon,COLORS.orange,COLORS.teal]});
    const pend=lo.rows.filter(r=>r.status!=="Resolved").sort((a,b)=>b.missed-a.missed).slice(0,5);
    const rows=pend.map(r=>[r.district,r.reason,r.status,display(r.missed)]);
    addTableCard(s,pptx,"Largest unresolved cases",["District","Reason","Status","Still missed"],rows.length?rows:[["No unresolved cases","-","-","-"]],{x:7.03,y:4.3,w:5.7,h:2.5},"TBL_Leftover");
  }

  function addSkpSlide(pptx,data){
    const skp=data.skp,S="SKP UC Categorization";
    let s=contentSlide(pptx,S,"UC Categories Across Campaigns","South KP | stacked UC counts");
    addChartCard(s,pptx,pptx.ChartType.bar,"UC Categories across Campaigns",skp.series.map(i=>i.campaign),
      skp.categories.map((cat,idx)=>({name:cat,values:skp.series.map(i=>i[cat]),color:[COLORS.teal,COLORS.navy,COLORS.maroon,COLORS.orange,COLORS.border][idx]})),{x:.6,y:1.6,w:7.3,h:5.2},{name:"CH_UC_Categories",stacked:true});
    const bd=skpByDistrict(skp).slice(0,10).reverse();
    addChartCard(s,pptx,pptx.ChartType.bar,"Categorized UCs by District (latest campaign)",bd.map(d=>d.district),[{name:"Categorized UCs",values:bd.map(d=>d.count),color:COLORS.teal}],{x:8.13,y:1.6,w:4.6,h:5.2},{name:"CH_Category_District",horizontal:true});
    s=contentSlide(pptx,S,"Union Council Details","Latest campaign category");
    const col=skp.campaignCols[skp.campaignCols.length-1];
    const rows=skp.rows.slice(0,14).map(r=>[r[0],r[1],r[2],r[3],col?String(r[col.index]??"").trim()||"Unassigned":"-"]);
    addTableCard(s,pptx,"",["District","Tehsil","Union Council","UC Code","Category"],rows,{x:.6,y:1.6,w:12.13,h:5.2},"TBL_UC_Details");
  }

  function addInfluencerContentSlides(pptx,data){
    const inf=data.influencer,S="Influencer Orientation",B=pptx.ChartType.bar,last=inf.campaigns.length-1;
    const oriented=inf.oriented[last]||0,n=inf.rows.length;
    const districtsCount=new Set(inf.rows.map(r=>r.district)).size;
    const female=inf.rows.filter(r=>/^f(emale)?$/i.test(r.gender)).length;
    let s=contentSlide(pptx,S,"Orientation Progress","Orientation progress, influencer profile and community support");
    addKpiRow(s,pptx,[
      {label:"Influencers on roster",value:display(n),note:`Across ${districtsCount} districts`,color:COLORS.navy},
      {label:"Oriented",value:display(oriented),note:`${pctOf(oriented,n)}% of roster`,color:COLORS.teal},
      {label:"Female influencers",value:display(female),note:`${pctOf(female,n)}% of roster`,color:COLORS.orange},
      {label:"Refusal support",value:display(inf.refusalYes),note:`${pctOf(inf.refusalYes,n)}% of roster`,color:COLORS.maroon}],1.6);
    addChartCard(s,pptx,B,"Orientation Progress by Campaign",inf.campaigns,[{name:"Roster",values:inf.campaigns.map(()=>n),color:COLORS.muted},{name:"Oriented",values:inf.oriented,color:COLORS.teal}],{x:.6,y:3.1,w:7.3,h:3.7},{name:"CH_Orientation_Campaign"});
    addChartCard(s,pptx,pptx.ChartType.doughnut,"Influencers by Gender",inf.gender.map(g=>g[0]),[{name:"Influencers",values:inf.gender.map(g=>g[1])}],{x:8.13,y:3.1,w:4.6,h:3.7},{name:"CH_Gender",colors:[COLORS.navy,COLORS.orange,COLORS.border]});
    s=contentSlide(pptx,S,"Influencer Profile and Support","Aggregated analysis only");
    const occ=inf.occupations.slice(0,8).reverse();
    addChartCard(s,pptx,B,"Top Influencer Types / Occupations",occ.map(o=>o[0]),[{name:"Influencers",values:occ.map(o=>o[1]),color:COLORS.teal}],{x:.6,y:1.6,w:6.9,h:5.2},{name:"CH_Top_Types",horizontal:true});
    addChartCard(s,pptx,B,"Community Support Indicators",inf.support.map(x=>x.label),[{name:"Yes",values:inf.support.map(x=>x.yes),color:COLORS.teal},{name:"No",values:inf.support.map(x=>x.no),color:COLORS.maroon},{name:"Other / not reported",values:inf.support.map(x=>x.other),color:COLORS.muted}],{x:7.73,y:1.6,w:5,h:5.2},{name:"CH_Support",stacked:true});
    s=contentSlide(pptx,S,"Distribution by District","Roster, orientation and refusal support");
    const ds=influencerDistrictSummary(inf).slice(0,12);
    const rows=ds.map(d=>[d.district,display(d.roster),display(d.oriented),display(d.female),display(d.refusal),display(d.refusals)]);
    rows.push(["Total",display(sum(ds,"roster")),display(sum(ds,"oriented")),display(sum(ds,"female")),display(sum(ds,"refusal")),display(sum(ds,"refusals"))]);
    addTableCard(s,pptx,"",["District","Roster","Oriented","Female","Refusal support","Refusals covered"],rows,{x:.6,y:1.6,w:12.13,h:5.2},"TBL_District_Summary");
  }

  function addSummarySlide(pptx,data){
    const s=contentSlide(pptx,"Overview","Key Findings and Next Steps","Summary of the reporting period");
    const dash=data.dashboard,latest=dash.series[dash.series.length-1]||{pmcRep:0,pmcCov:0};
    const items=districtTotals(dash).items,lt=data.leftover.totals,inf=data.influencer,last=inf.campaigns.length-1;
    const low=[...items].filter(i=>i.pmcRep>0).sort((a,b)=>a.pmcCov/a.pmcRep-b.pmcCov/b.pmcRep)[0];
    const orPct=pctOf(inf.oriented[last]||0,inf.rows.length);
    const boxes=[["Key Findings",COLORS.teal,[`${pctOf(latest.pmcCov,latest.pmcRep)}% of PMCs covered`,`${display(data.refusal.totals.total)} refusals; top reason: ${data.refusal.topReason}`,`${orPct}% of influencers oriented`]],
      ["Challenges",COLORS.maroon,[`${display(lt.Pending)} leftover cases pending`,`${display(lt.Partial)} only partly resolved`,low?`Lowest coverage: ${low.district} (${pctOf(low.pmcCov,low.pmcRep)}%)`:"-"]],
      ["Next Steps",COLORS.orange,[`Catch-up plan for ${low?low.district:"low-coverage districts"}`,"Close pending boycott and security cases","Orientation where roster coverage is lowest"]]];
    boxes.forEach(([t,c,pts],i)=>{
      const x=.6+i*4.1;card(s,pptx,x,1.7,3.93,4.6);
      s.addShape(pptx.ShapeType.ellipse,{x:x+.25,y:1.95,w:.45,h:.45,fill:{color:c}});
      s.addText(t,{x:x+.85,y:1.95,w:2.9,h:.45,fontFace:FONT,fontSize:20,bold:true,color:COLORS.navy,margin:0,valign:"middle",objectName:`Box${i+1}_Title`});
      s.addText(pts.map((p,k)=>({text:p,options:{bullet:true,breakLine:k<pts.length-1}})),{x:x+.25,y:2.7,w:3.45,h:3.3,fontFace:FONT,fontSize:15,color:COLORS.dark,valign:"top",paraSpaceAfter:8,fit:"shrink",objectName:`Box${i+1}_Body`});
    });
  }

  const SCOPE_NAMES={
    all:"All Pages",
    dashboard:"PMC and Refusal Clusters",
    refusal:"Refusal Profiling",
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
    pptx.theme={headFontFace:HFONT,bodyFontFace:FONT,lang:"en-US"};
    SECTIONS=new Set();
    defineLayouts(pptx);
    const builders={dashboard:addPmcSlides,refusal:addRefusalSlides,leftover:addLeftoverSlides,southKp:addSkpSlide,influencer:addInfluencerContentSlides};
    const scopes=scope==="all"?["dashboard","refusal","leftover","southKp","influencer"]:[scope];
    if(scope==="all"){addCoverSlide(pptx,data);addOverviewSlide(pptx)}
    scopes.forEach(key=>builders[key](pptx,data));
    if(scope==="all")addSummarySlide(pptx,data);
    const timestamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,14);
    const suffix=scope==="all"?"All_Pages":scope.replace(/([a-z])([A-Z])/g,"$1_$2");
    const fileName=`SBC_${suffix}${filterTag()}_Analysis_${timestamp}.pptx`;
    await pptx.writeFile({fileName});
    return fileName;
  }


  function addRefusalExcel(XLSX,workbook,data){
    const rf=data.refusal,rate=x=>x.total?x.covered/x.total:0;
    appendJsonSheet(XLSX,workbook,"Refusal Campaigns",rf.byCampaign.map(x=>({Campaign:x.label,"Total refusals":x.total,Covered:x.covered,"Coverage rate":rate(x)})));
    appendJsonSheet(XLSX,workbook,"Refusal Districts",rf.byDistrict.map(x=>({District:x.label,"Total refusals":x.total,Covered:x.covered,"Coverage rate":rate(x)})));
    appendJsonSheet(XLSX,workbook,"Refusal Reasons",rf.campLabels.map((c,i)=>({Campaign:c,...Object.fromEntries(rf.campMatrix.map(m=>[m.name,m.values[i]]))})));
    appendJsonSheet(XLSX,workbook,"Refusal Records",rf.rows.map(r=>({Campaign:r.campaign,District:r.district,UC:r.uc,Reason:r.reason,Status:r.status})));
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
      refusal:()=>addRefusalExcel(XLSX,workbook,data),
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

  // "Refusal Profiling" ko export dropdown mein add karo (kisi bhi page par jahan list mein nahi hai)
  document.querySelectorAll("[data-full-report-scope]").forEach(select=>{
    if([...select.options].some(o=>o.value==="refusal"))return;
    const option=document.createElement("option");option.value="refusal";option.textContent="Refusal Profiling";
    const after=[...select.options].find(o=>o.value==="dashboard");
    select.insertBefore(option,after?after.nextSibling:null);
  });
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
