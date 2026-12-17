(function(){
  const SOURCES={
    leftover:"https://docs.google.com/spreadsheets/d/e/2PACX-1vSWZJ_Cdf4_3Ckx-ej3r0y5fpSmZhps5rntujgak8RUHbhaeM5827QWczB5SChFVJ7aYdQnj-kiUHR8/pub?single=true&output=csv",
    southKp:"https://docs.google.com/spreadsheets/d/e/2PACX-1vS9YKOlcfGB2J7dd4Q1UzncP0UU-gOdeBOkmtPa3kiKslcQzDMgdBxnE3vRWk6JVQ/pub?output=xlsx",
    influencer:"https://docs.google.com/spreadsheets/d/e/2PACX-1vQ20ReitLDEfHdBdElE9rZ_2-ZscPcCsyZ9uZj5S_sXA5uX_UJ7jdJIOZ4T5E5ekizH_Vsua9-xYiL-/pub?output=csv&gid=0"
  };
  const COLORS={navy:"0B3C49",blue:"2B8FA3",green:"2E9E83",orange:"F28C28",red:"D94B62",purple:"7C6FBF",teal:"117A8B",muted:"5F6B73",border:"DCE6E8",bg:"EEF5F6"};
  const MONTHS=["january","february","march","april","may","june","july","august","september","october","november","december"];
  const $=selector=>document.querySelector(selector);
  const norm=value=>String(value??"").trim().toLowerCase().replace(/[^a-z0-9]/g,"");
  const number=value=>{const parsed=Number(String(value??"").replace(/,/g,"").trim());return Number.isFinite(parsed)?parsed:0};
  const sum=(rows,key)=>rows.reduce((total,row)=>total+number(row[key]),0);
  const display=value=>Math.round(number(value)).toLocaleString("en-US");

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

  const FONT="Calibri",HFONT="Cambria";

  function addHeader(slide,pptx,title,subtitle,page,total){
    slide.background={color:"FFFFFF"};
    slide.addText(title,{x:.55,y:.32,w:11.3,h:.58,fontFace:HFONT,fontSize:28,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    const note=filterNote();if(note)subtitle=`${subtitle}  |  Filters → ${note}`;
    slide.addText(subtitle,{x:.55,y:.92,w:11.3,h:.32,fontFace:FONT,fontSize:13,color:COLORS.muted,margin:0,fit:"shrink"});
    slide.addShape(pptx.ShapeType.ellipse,{x:12.33,y:.4,w:.42,h:.42,fill:{color:COLORS.orange},line:{color:COLORS.orange}});
    slide.addText(`${page} / ${total}`,{x:11.78,y:7.08,w:1,h:.25,fontFace:FONT,fontSize:10,color:COLORS.muted,align:"right",margin:0});
  }

  function addKpis(slide,pptx,cards,y=1.4){
    const gap=.2,w=(12.23-gap*(cards.length-1))/cards.length,h=1.1;
    cards.forEach((card,index)=>{
      const x=.55+index*(w+gap);
      slide.addShape(pptx.ShapeType.roundRect,{x,y,w,h,rectRadius:.1,fill:{color:COLORS.bg},line:{color:COLORS.bg}});
      slide.addText(String(card.label).toUpperCase(),{x:x+.2,y:y+.1,w:w-.4,h:.24,fontFace:FONT,fontSize:11,bold:true,color:COLORS.muted,margin:0,fit:"shrink"});
      slide.addText(String(card.value),{x:x+.2,y:y+.34,w:w-.4,h:.5,fontFace:FONT,fontSize:30,bold:true,color:card.color||COLORS.teal,margin:0,fit:"shrink"});
      slide.addText(card.note||"",{x:x+.2,y:y+.82,w:w-.4,h:.22,fontFace:FONT,fontSize:10,color:COLORS.muted,margin:0,fit:"shrink"});
    });
  }

  function addEditableChart(slide,pptx,type,title,labels,series,box,options){
    const {horizontal,stacked,colors:customColors,...chartOptions}=options||{};
    const isBar=type===pptx.ChartType.bar,isDonut=type===pptx.ChartType.doughnut;
    slide.addShape(pptx.ShapeType.roundRect,{x:box.x,y:box.y,w:box.w,h:box.h,rectRadius:.1,fill:{color:"F7FAFB"},line:{color:COLORS.border,width:1}});
    slide.addText(title,{x:box.x+.25,y:box.y+.15,w:box.w-.5,h:.32,fontFace:FONT,fontSize:15,bold:true,color:COLORS.navy,margin:0,fit:"shrink"});
    const chartData=series.map(item=>({name:item.name,labels,values:item.values}));
    slide.addChart(type,chartData,{
      x:box.x+.15,y:box.y+.55,w:box.w-.3,h:box.h-.7,
      chartColors:customColors||series.map(item=>item.color),
      showLegend:series.length>1||isDonut,legendPos:isDonut?"r":"b",legendFontFace:FONT,legendFontSize:11,legendColor:COLORS.muted,
      catAxisLabelFontFace:FONT,catAxisLabelFontSize:10,catAxisLabelColor:"526171",
      catAxisLineColor:COLORS.border,catAxisMajorTickMark:"none",
      valAxisLabelFontFace:FONT,valAxisLabelFontSize:10,valAxisLabelColor:"526171",
      valAxisMinVal:0,valAxisLineColor:COLORS.border,valAxisMajorTickMark:"none",
      valGridLine:{color:COLORS.border,size:.5,style:"solid"},catGridLine:{style:"none"},
      showTitle:false,showValue:!isDonut,dataLabelFontFace:FONT,dataLabelFontSize:10,
      dataLabelColor:stacked?"FFFFFF":"526171",dataLabelFormatCode:"#,##0;-#,##0;;",
      ...(isBar?{barDir:horizontal?"bar":"col",barGrouping:stacked?"stacked":"clustered",barGapWidthPct:60,dataLabelPosition:stacked?"ctr":"outEnd"}:{}),
      ...(isDonut?{holeSize:55,showPercent:true,dataLabelColor:"FFFFFF",dataLabelFontSize:11}:{}),
      ...(type===pptx.ChartType.line?{dataLabelPosition:"t",lineDataSymbolSize:7}:{}),
      ...chartOptions
    });
  }

  function addFooter(slide,text){
    slide.addText(text,{x:.55,y:7.08,w:11,h:.25,fontFace:FONT,fontSize:10,color:COLORS.muted,margin:0,fit:"shrink"});
  }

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
    return {rows,series,categories,headers:matrix[0].map(value=>String(value??"").trim())};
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

  function addCover(pptx,data,total){
    const slide=pptx.addSlide();slide.background={color:COLORS.navy};
    slide.addText("SBC DASHBOARD  |  PROGRAMME INSIGHTS",{x:.8,y:.8,w:8,h:.3,fontFace:FONT,fontSize:13,bold:true,color:"7FB7BE",margin:0});
    slide.addText("Campaign performance",{x:.8,y:1.7,w:10,h:1.0,fontFace:HFONT,fontSize:48,bold:true,color:"FFFFFF",margin:0,fit:"shrink"});
    slide.addText("Coverage, leftover resolution, South KP categorization and influencer orientation",{x:.8,y:2.85,w:9,h:.8,fontFace:FONT,fontSize:20,color:"D6E7EA",margin:0,fit:"shrink"});
    slide.addText(`Prepared ${new Date().toLocaleDateString()}  |  ${total} slides  |  Data refreshed at export${filterNote()?`  |  ${filterNote()}`:""}`,{x:.8,y:3.8,w:9,h:.35,fontFace:FONT,fontSize:14,color:"7FB7BE",margin:0});
    slide.addShape(pptx.ShapeType.ellipse,{x:11.4,y:.8,w:1.1,h:1.1,fill:{color:COLORS.orange},line:{color:COLORS.orange}});
    const cards=[
      {label:"PMC / cluster rows",value:display(data.dashboard.rows.length)},
      {label:"Leftover cases",value:display(data.leftover.rows.length)},
      {label:"South KP UCs",value:display(data.skp.rows.length)},
      {label:"Influencers",value:display(data.influencer.rows.length)}
    ];
    cards.forEach((card,index)=>{
      const w=2.8,x=.8+index*(w+.2),y=5.0;
      slide.addShape(pptx.ShapeType.roundRect,{x,y,w,h:1.5,rectRadius:.1,fill:{color:"134E5E"},line:{color:"134E5E"}});
      slide.addText(card.value,{x:x+.25,y:y+.2,w:w-.5,h:.7,fontFace:FONT,fontSize:36,bold:true,color:"FFFFFF",margin:0,fit:"shrink"});
      slide.addText(card.label,{x:x+.25,y:y+.95,w:w-.5,h:.3,fontFace:FONT,fontSize:13,color:"BFD7DB",margin:0,fit:"shrink"});
    });
  }

  function addDashboardSlides(pptx,data,total,page){
    const series=data.dashboard.series,totals=data.dashboard.totals;
    const pctOf=(a,b)=>b?Math.round(a/b*100):0;
    const trend=series.length>1?pptx.ChartType.line:pptx.ChartType.bar;
    const left={x:.55,y:2.7,w:6.0,h:4.3},right={x:6.78,y:2.7,w:6.0,h:4.3},full={x:.55,y:1.4,w:12.23,h:5.6};
    let slide=pptx.addSlide();
    addHeader(slide,pptx,"PMC and Refusal Clusters","Campaign totals across the dashboard dataset",page,total);
    addKpis(slide,pptx,[
      {label:"PMCs reported",value:display(totals.pmcRep),color:COLORS.teal},
      {label:"PMCs covered",value:display(totals.pmcCov),note:`${pctOf(totals.pmcCov,totals.pmcRep)}% coverage`,color:COLORS.green},
      {label:"Refusal clusters",value:display(totals.refRep),color:COLORS.orange},
      {label:"Clusters covered",value:display(totals.refCov),note:`${pctOf(totals.refCov,totals.refRep)}% coverage`,color:COLORS.red}
    ]);
    const labels=series.map(item=>item.campaign);
    addEditableChart(slide,pptx,trend,"PMC reported vs covered",labels,[
      {name:"Reported",values:series.map(item=>item.pmcRep),color:COLORS.teal},
      {name:"Covered",values:series.map(item=>item.pmcCov),color:COLORS.orange}
    ],left,{});
    addEditableChart(slide,pptx,trend,"Refusal clusters reported vs covered",labels,[
      {name:"Reported",values:series.map(item=>item.refRep),color:COLORS.teal},
      {name:"Covered",values:series.map(item=>item.refCov),color:COLORS.orange}
    ],right,{});
    addFooter(slide,`Includes ${display(data.dashboard.rows.length)} district / UC campaign records and ${display(totals.children)} children reported.`);

    const dist=districtTotals(data.dashboard),names=dist.items.map(item=>item.district);
    const unit=dist.unit,unitLow=unit==="UC"?"UC":"district";
    const rot=names.length>12?{catAxisLabelRotate:-45}:{};
    slide=pptx.addSlide();
    addHeader(slide,pptx,`${unit}-wise PMCs`,`Reported vs covered | ${dist.campaign||"latest campaign"}`,page+1,total);
    addEditableChart(slide,pptx,pptx.ChartType.bar,`PMCs by ${unitLow}`,names,[
      {name:"Reported",values:dist.items.map(item=>item.pmcRep),color:COLORS.teal},
      {name:"Covered",values:dist.items.map(item=>item.pmcCov),color:COLORS.orange}
    ],full,rot);
    slide=pptx.addSlide();
    addHeader(slide,pptx,`${unit}-wise Refusal Clusters`,`Reported vs covered | ${dist.campaign||"latest campaign"}`,page+2,total);
    addEditableChart(slide,pptx,pptx.ChartType.bar,`Refusal clusters by ${unitLow}`,names,[
      {name:"Reported",values:dist.items.map(item=>item.refRep),color:COLORS.orange},
      {name:"Covered",values:dist.items.map(item=>item.refCov),color:COLORS.teal}
    ],full,rot);
    const top=key=>[...dist.items].sort((a,b)=>b[key]-a[key]).slice(0,5).reverse();
    const topPmc=top("pmcRep"),topRef=top("refRep");
    slide=pptx.addSlide();
    addHeader(slide,pptx,`Top 5 ${unit}s`,`By PMCs and by refusal clusters | ${dist.campaign||"latest campaign"}`,page+3,total);
    addEditableChart(slide,pptx,pptx.ChartType.bar,`Top 5 ${unitLow}s: PMCs`,topPmc.map(item=>item.district),[
      {name:"PMCs",values:topPmc.map(item=>item.pmcRep),color:COLORS.teal}
    ],{x:.55,y:1.4,w:6.0,h:5.6},{horizontal:true});
    addEditableChart(slide,pptx,pptx.ChartType.bar,`Top 5 ${unitLow}s: refusal clusters`,topRef.map(item=>item.district),[
      {name:"Refusal clusters",values:topRef.map(item=>item.refRep),color:COLORS.orange}
    ],{x:6.78,y:1.4,w:6.0,h:5.6},{horizontal:true});
  }

  function addLeftoverSlide(pptx,data,total,page){
    const slide=pptx.addSlide(),leftover=data.leftover,totals=leftover.totals;
    addHeader(slide,pptx,"Leftover","Boycotts, security and other reasons | status, targets and coverage",page,total);
    addKpis(slide,pptx,[
      {label:"Cases",value:display(leftover.rows.length),color:COLORS.navy},
      {label:"Pending",value:display(totals.Pending),color:COLORS.red},
      {label:"Target",value:display(totals.target),color:COLORS.orange},
      {label:"Coverage",value:display(totals.coverage),note:`${totals.target?Math.round(totals.coverage/totals.target*100):0}% of target`,color:COLORS.green}
    ]);
    const labels=leftover.groups.map(item=>item.reason);
    addEditableChart(slide,pptx,pptx.ChartType.bar,"Case status by reason",labels,[
      {name:"Pending",values:leftover.groups.map(item=>item.Pending),color:COLORS.red},
      {name:"Partial",values:leftover.groups.map(item=>item.Partial),color:COLORS.orange},
      {name:"Resolved",values:leftover.groups.map(item=>item.Resolved),color:COLORS.green}
    ],{x:.55,y:2.7,w:6.0,h:4.3},{stacked:true});
    addEditableChart(slide,pptx,pptx.ChartType.bar,"Target vs coverage by reason",labels,[
      {name:"Target",values:leftover.groups.map(item=>item.target),color:COLORS.teal},
      {name:"Coverage",values:leftover.groups.map(item=>item.coverage),color:COLORS.orange}
    ],{x:6.78,y:2.7,w:6.0,h:4.3},{});
    addFooter(slide,`Summarizes ${display(leftover.rows.length)} source records across Boycott, Security, HR and Other.`);
  }

  function addSouthKpSlide(pptx,data,total,page){
    const slide=pptx.addSlide(),skp=data.skp,latest=skp.series[skp.series.length-1];
    addHeader(slide,pptx,"SKP UC Categorization","Category distribution across South KP campaigns",page,total);
    addKpis(slide,pptx,[
      {label:"Total UCs",value:display(skp.rows.length),color:COLORS.navy},
      {label:"Campaigns",value:display(skp.series.length),color:COLORS.teal},
      {label:"Latest campaign",value:latest?latest.campaign:"-",color:COLORS.purple},
      {label:"Latest categorized",value:display(latest?skp.categories.filter(category=>category!=="Unassigned").reduce((n,category)=>n+latest[category],0):0),color:COLORS.green}
    ]);
    addEditableChart(slide,pptx,pptx.ChartType.bar,"UC category counts by campaign",skp.series.map(item=>item.campaign),
      skp.categories.map((category,index)=>({name:category,values:skp.series.map(item=>item[category]),color:[COLORS.green,"343A40",COLORS.orange,COLORS.purple,"ADB5BD"][index]})),
      {x:.55,y:2.7,w:12.23,h:4.3},{stacked:true});
    addFooter(slide,`Campaign category values are summarized from ${display(skp.rows.length)} union council rows.`);
  }

  function addInfluencerSlides(pptx,data,total,page){
    const slide=pptx.addSlide(),influencer=data.influencer,last=influencer.campaigns.length-1;
    const oriented=influencer.oriented[last]||0;
    addHeader(slide,pptx,"Influencer Orientation","Orientation progress, influencer profile and community support",page,total);
    addKpis(slide,pptx,[
      {label:"Influencer roster",value:display(influencer.rows.length),color:COLORS.navy},
      {label:"Oriented | latest campaign",value:display(oriented),note:influencer.campaigns[last]||"",color:COLORS.green},
      {label:"Refusal support: yes",value:display(influencer.refusalYes),color:COLORS.orange},
      {label:"Refusals covered",value:display(influencer.refusals),color:COLORS.teal}
    ]);
    addEditableChart(slide,pptx,pptx.ChartType.bar,"Oriented influencers by campaign",influencer.campaigns,[
      {name:"Oriented",values:influencer.oriented,color:COLORS.teal}
    ],{x:.55,y:2.7,w:6.0,h:4.3},{});
    addEditableChart(slide,pptx,pptx.ChartType.doughnut,"Influencers by gender",influencer.gender.map(item=>item[0]),[
      {name:"Influencers",values:influencer.gender.map(item=>item[1]),color:COLORS.teal}
    ],{x:6.78,y:2.7,w:6.0,h:4.3},{colors:[COLORS.teal,COLORS.orange,"ADB5BD"]});
    addFooter(slide,"Aggregated analysis only. Names, phone numbers and addresses are not included.");

    const profile=pptx.addSlide();
    addHeader(profile,pptx,"Influencer Profile and Support","Occupation mix and reported community support",page+1,total);
    const occupation=influencer.occupations.slice(0,10).reverse();
    addEditableChart(profile,pptx,pptx.ChartType.bar,"Top influencer types / occupations",occupation.map(item=>item[0]),[
      {name:"Influencers",values:occupation.map(item=>item[1]),color:COLORS.orange}
    ],{x:.55,y:1.4,w:6.0,h:5.6},{horizontal:true});
    const support=influencer.support;
    addEditableChart(profile,pptx,pptx.ChartType.bar,"Reported community support",support.map(item=>item.label),[
      {name:"Yes",values:support.map(item=>item.yes),color:COLORS.teal},
      {name:"No",values:support.map(item=>item.no),color:COLORS.orange},
      {name:"Other / not stated",values:support.map(item=>item.other),color:"ADB5BD"}
    ],{x:6.78,y:1.4,w:6.0,h:5.6},{stacked:true});
    addFooter(profile,"Counts of source records; blank and N/A responses are grouped as other / not stated.");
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
    pptx.layout="LAYOUT_WIDE";
    pptx.author="SBC Dashboard";
    pptx.subject=`Editable analysis for ${SCOPE_NAMES[scope]}`;
    pptx.title=`SBC Dashboard — ${SCOPE_NAMES[scope]}`;
    pptx.theme={headFontFace:"Cambria",bodyFontFace:"Calibri",lang:"en-US"};
    const COUNTS={dashboard:4,leftover:1,southKp:1,influencer:2};
    const builders={dashboard:addDashboardSlides,leftover:addLeftoverSlide,southKp:addSouthKpSlide,influencer:addInfluencerSlides};
    const scopes=scope==="all"?["dashboard","leftover","southKp","influencer"]:[scope];
    const total=scopes.reduce((n,key)=>n+COUNTS[key],scope==="all"?1:0);
    let page=1;
    if(scope==="all"){addCover(pptx,data,total);page=2}
    scopes.forEach(key=>{builders[key](pptx,data,total,page);page+=COUNTS[key]});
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
