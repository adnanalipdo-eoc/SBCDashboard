(function(){
  const SOURCES={
    leftover:"https://docs.google.com/spreadsheets/d/e/2PACX-1vSWZJ_Cdf4_3Ckx-ej3r0y5fpSmZhps5rntujgak8RUHbhaeM5827QWczB5SChFVJ7aYdQnj-kiUHR8/pub?gid=0&single=true&output=csv",
    southKp:"https://docs.google.com/spreadsheets/d/e/2PACX-1vS9YKOlcfGB2J7dd4Q1UzncP0UU-gOdeBOkmtPa3kiKslcQzDMgdBxnE3vRWk6JVQ/pub?output=xlsx",
    influencer:"https://docs.google.com/spreadsheets/d/e/2PACX-1vQ20ReitLDEfHdBdElE9rZ_2-ZscPcCsyZ9uZj5S_sXA5uX_UJ7jdJIOZ4T5E5ekizH_Vsua9-xYiL-/pub?output=csv&gid=0"
  };
  const COLORS={navy:"1F4E79",blue:"4C6EF5",green:"2F9E44",orange:"E67700",red:"D9485F",purple:"7950F2",teal:"159A9C",muted:"6B7785",border:"DDE2E8",bg:"F4F6F9"};
  const MONTHS=["january","february","march","april","may","june","july","august","september","october","november","december"];
  const $=selector=>document.querySelector(selector);
  const norm=value=>String(value??"").trim().toLowerCase().replace(/[^a-z0-9]/g,"");
  const number=value=>{const parsed=Number(String(value??"").replace(/,/g,"").trim());return Number.isFinite(parsed)?parsed:0};
  const sum=(rows,key)=>rows.reduce((total,row)=>total+number(row[key]),0);
  const display=value=>Math.round(number(value)).toLocaleString("en-US");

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

  function addHeader(slide,pptx,title,subtitle,page,total){
    slide.background={color:COLORS.bg};
    slide.addShape(pptx.ShapeType.rect,{x:0,y:0,w:13.333,h:.82,fill:{color:COLORS.navy},line:{color:COLORS.navy}});
    slide.addText(title,{x:.48,y:.12,w:11.8,h:.32,fontFace:"Aptos Display",fontSize:19,bold:true,color:"FFFFFF",margin:0});
    slide.addText(subtitle,{x:.5,y:.51,w:11.9,h:.16,fontFace:"Aptos",fontSize:8,color:"E8EEF5",margin:0,fit:"shrink"});
    slide.addText(`${page} / ${total}`,{x:12.25,y:.51,w:.55,h:.16,fontFace:"Aptos",fontSize:8,color:"E8EEF5",align:"right",margin:0});
  }

  function addKpis(slide,pptx,cards,y=1.02){
    const gap=.14,w=(12.28-gap*(cards.length-1))/cards.length,h=.84;
    cards.forEach((card,index)=>{
      const x=.52+index*(w+gap);
      slide.addShape(pptx.ShapeType.rect,{x,y,w,h,fill:{color:"FFFFFF"},line:{color:COLORS.border,width:1}});
      slide.addShape(pptx.ShapeType.rect,{x,y,w:.06,h,fill:{color:card.color||COLORS.blue},line:{color:card.color||COLORS.blue}});
      slide.addText(card.label,{x:x+.15,y:y+.1,w:w-.22,h:.13,fontFace:"Aptos",fontSize:6.7,bold:true,color:COLORS.muted,margin:0,fit:"shrink"});
      slide.addText(String(card.value),{x:x+.15,y:y+.27,w:w-.22,h:.3,fontFace:"Aptos Display",fontSize:17,bold:true,color:"1F2933",margin:0,fit:"shrink"});
      slide.addText(card.note||"",{x:x+.15,y:y+.64,w:w-.22,h:.1,fontFace:"Aptos",fontSize:6,color:COLORS.muted,margin:0,fit:"shrink"});
    });
  }

  function addEditableChart(slide,pptx,type,title,labels,series,box,options){
    const {horizontal,stacked,colors:customColors,...chartOptions}=options||{};
    slide.addText(title,{x:box.x,y:box.y,w:box.w,h:.2,fontFace:"Aptos",fontSize:9,bold:true,color:"1F2933",margin:0,fit:"shrink"});
    const chartData=series.map(item=>({name:item.name,labels,values:item.values}));
    slide.addChart(type,chartData,{
      x:box.x,y:box.y+.22,w:box.w,h:box.h-.22,
      chartColors:customColors||series.map(item=>item.color),
      showLegend:series.length>1,legendPos:"b",legendFontFace:"Aptos",legendFontSize:7,
      catAxisLabelFontFace:"Aptos",catAxisLabelFontSize:7,catAxisLabelColor:"526171",
      catAxisLineColor:COLORS.border,catAxisLineSize:1,catAxisMajorTickMark:"none",
      valAxisLabelFontFace:"Aptos",valAxisLabelFontSize:7,valAxisLabelColor:"526171",
      valAxisMinVal:0,valAxisLineColor:COLORS.border,valAxisMajorTickMark:"none",
      valGridLine:{color:COLORS.border,size:.5,style:"solid"},
      showTitle:false,showValue:false,
      ...(type===pptx.ChartType.bar?{barDir:horizontal?"bar":"col",barGrouping:stacked?"stacked":"clustered"}:{}),
      ...chartOptions
    });
  }

  function addFooter(slide,text){
    slide.addText(text,{x:.52,y:7.18,w:12.15,h:.13,fontFace:"Aptos",fontSize:6.5,color:COLORS.muted,margin:0,fit:"shrink"});
  }

  function readDashboard(rows){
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

  function readLeftover(rows,fields){
    const field={
      campaign:findField(fields,["campaign","round"]),
      district:findField(fields,["district","districtname"]),
      reason:findField(fields,["reasonforleftover","leftoverreason","reasoncategory"]),
      status:findField(fields,["status","resolutionstatus"]),
      target:findField(fields,["5target","target"]),
      coverage:findField(fields,["coverage","covered"]),
      missed:findField(fields,["stillmissed","finalstillmissed"])
    };
    const missing=["district","reason","status","target","coverage"].filter(key=>!field[key]);
    if(missing.length)throw new Error(`Leftover source is missing required analysis columns: ${missing.join(", ")}.`);
    const data=rows.filter(row=>String(row[field.district]||"").trim()).map(row=>{
      const rawReason=String(row[field.reason]||"").trim();
      const reason=/boycott/i.test(rawReason)?"Boycott":/secur/i.test(rawReason)?"Security":/\bHR\b/i.test(rawReason)?"HR":"Other";
      const rawStatus=String(row[field.status]||"").trim().toLowerCase();
      const status=/partial/i.test(rawStatus)?"Partial":/not|unresolv|pending/i.test(rawStatus)?"Pending":/resolv/i.test(rawStatus)?"Resolved":"Other";
      const target=number(row[field.target]),coverage=number(row[field.coverage]);
      return {campaign:String(row[field.campaign]||"").trim(),district:String(row[field.district]).trim(),reason,status,target,coverage,missed:field.missed?number(row[field.missed]):Math.max(0,target-coverage)};
    });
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
    const campaigns=matrix[0].slice(4).map((label,index)=>({label:String(label??"").trim(),index:index+4,sort:campaignOrder(label)}))
      .filter(item=>item.label).sort((a,b)=>a.sort-b.sort||a.index-b.index);
    const rows=matrix.slice(1).filter(row=>String(row[0]??"").trim()&&String(row[2]??"").trim());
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
    const campaigns=headers.map((label,index)=>({label,index,sort:campaignOrder(label)}))
      .filter(item=>/^(SNID|NID)\b/i.test(item.label)&&item.sort<Number.MAX_SAFE_INTEGER)
      .sort((a,b)=>a.sort-b.sort||a.index-b.index);
    if(columns.district<0||columns.gender<0||columns.occupation<0||campaigns.length===0)throw new Error("The Influencer Orientation sheet is missing analysis columns.");
    const value=(row,index)=>index<0?"":String(row[index]??"").trim();
    const data=rows.slice(headerIndex+1).filter(row=>String(row[columns.district]??"").trim()).map(row=>({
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

  async function readActivities(){
    if(!window.indexedDB)throw new Error("Activity storage is not available in this browser.");
    return new Promise((resolve,reject)=>{
      let request;
      try{request=window.indexedDB.open("sbc-dashboard",1)}
      catch(error){reject(new Error(`Could not open saved activities: ${error.message}`));return}
      request.onupgradeneeded=()=>{
        if(!request.result.objectStoreNames.contains("activities"))request.result.createObjectStore("activities",{keyPath:"id"});
      };
      request.onerror=()=>reject(new Error(`Could not open saved activities: ${request.error?.message||"unknown error"}`));
      request.onsuccess=()=>{
        const database=request.result;
        if(!database.objectStoreNames.contains("activities")){database.close();resolve([]);return}
        const transaction=database.transaction("activities","readonly"),storeRequest=transaction.objectStore("activities").getAll();
        storeRequest.onsuccess=()=>{database.close();resolve(storeRequest.result||[])};
        storeRequest.onerror=()=>{database.close();reject(new Error(`Could not read saved activities: ${storeRequest.error?.message||"unknown error"}`))};
        transaction.onerror=()=>{database.close();reject(new Error(`Could not read saved activities: ${transaction.error?.message||"unknown error"}`))};
      };
    });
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
      activities:async()=>({activities:await readActivities()}),
      leftover:async()=>{
        const csv=await parseCsv(SOURCES.leftover,"Leftover");
        return {leftover:readLeftover(csv.data,csv.meta.fields)};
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

  function addCover(pptx,data,total){
    const slide=pptx.addSlide();slide.background={color:COLORS.bg};
    slide.addShape(pptx.ShapeType.rect,{x:0,y:0,w:4.15,h:7.5,fill:{color:COLORS.navy},line:{color:COLORS.navy}});
    slide.addShape(pptx.ShapeType.rect,{x:4.15,y:0,w:.11,h:7.5,fill:{color:COLORS.teal},line:{color:COLORS.teal}});
    slide.addText("SBC DASHBOARD",{x:.62,y:.7,w:3.1,h:.28,fontFace:"Aptos",fontSize:13,bold:true,color:"BFD7EE",charSpacing:1,margin:0});
    slide.addText("All-pages\nanalysis report",{x:.62,y:1.55,w:3.15,h:1.45,fontFace:"Aptos Display",fontSize:29,bold:true,color:"FFFFFF",margin:0,breakLine:false,fit:"shrink"});
    slide.addText("PMC and refusal clusters · Leftover · SKP UC categorization · Influencer Orientation · Activities",{x:.65,y:3.35,w:3.0,h:.85,fontFace:"Aptos",fontSize:11,color:"E8EEF5",margin:0,breakLine:false,fit:"shrink"});
    slide.addShape(pptx.ShapeType.line,{x:.65,y:4.45,w:2.55,h:0,line:{color:"73B9B0",width:2}});
    slide.addText(`Prepared ${new Date().toLocaleDateString()}`,{x:.65,y:4.68,w:2.7,h:.22,fontFace:"Aptos",fontSize:10,color:"E8EEF5",margin:0});
    const cards=[
      {label:"PMC / CLUSTER ROWS",value:display(data.dashboard.rows.length),color:COLORS.blue},
      {label:"LEFTOVER CASES",value:display(data.leftover.rows.length),color:COLORS.orange},
      {label:"SOUTH KP UCs",value:display(data.skp.rows.length),color:COLORS.green},
      {label:"INFLUENCERS",value:display(data.influencer.rows.length),color:COLORS.purple},
      {label:"SAVED ACTIVITIES",value:display(data.activities.length),color:COLORS.teal}
    ];
    cards.forEach((card,index)=>{
      const y=.82+index*1.12;
      slide.addShape(pptx.ShapeType.rect,{x:5.0,y,w:7.55,h:.86,fill:{color:"FFFFFF"},line:{color:COLORS.border,width:1}});
      slide.addShape(pptx.ShapeType.rect,{x:5.0,y,w:.08,h:.86,fill:{color:card.color},line:{color:card.color}});
      slide.addText(card.label,{x:5.25,y:y+.14,w:4.65,h:.15,fontFace:"Aptos",fontSize:8,bold:true,color:COLORS.muted,margin:0});
      slide.addText(card.value,{x:10.15,y:y+.13,w:2.0,h:.34,fontFace:"Aptos Display",fontSize:19,bold:true,color:"1F2933",align:"right",margin:0});
    });
    slide.addText("Charts in this presentation are native PowerPoint charts and can be edited.",{x:5.05,y:6.75,w:7.4,h:.24,fontFace:"Aptos",fontSize:9,color:COLORS.muted,margin:0});
    addFooter(slide,`Source data refreshed at export time. Activities are read from this site's saved activity records. Total pages: ${total}.`);
  }

  function addDashboardSlides(pptx,data,total,page){
    const series=data.dashboard.series,totals=data.dashboard.totals;
    const slide=pptx.addSlide();
    addHeader(slide,pptx,"PMC and Refusal Clusters","Campaign totals across the dashboard dataset",page,total);
    addKpis(slide,pptx,[
      {label:"PMCS REPORTED",value:display(totals.pmcRep),color:COLORS.blue},
      {label:"PMCS COVERED",value:display(totals.pmcCov),note:`${totals.pmcRep?Math.round(totals.pmcCov/totals.pmcRep*100):0}% coverage`,color:COLORS.green},
      {label:"REFUSAL CLUSTERS",value:display(totals.refRep),color:COLORS.orange},
      {label:"CLUSTERS COVERED",value:display(totals.refCov),note:`${totals.refRep?Math.round(totals.refCov/totals.refRep*100):0}% coverage`,color:COLORS.teal}
    ]);
    const labels=series.map(item=>item.campaign);
    addEditableChart(slide,pptx,pptx.ChartType.line,"PMC reported vs covered",labels,[
      {name:"Reported",values:series.map(item=>item.pmcRep),color:COLORS.blue},
      {name:"Covered",values:series.map(item=>item.pmcCov),color:COLORS.green}
    ],{x:.55,y:2.05,w:6.0,h:4.78},{});
    addEditableChart(slide,pptx,pptx.ChartType.line,"Refusal clusters reported vs covered",labels,[
      {name:"Reported",values:series.map(item=>item.refRep),color:COLORS.orange},
      {name:"Covered",values:series.map(item=>item.refCov),color:COLORS.red}
    ],{x:6.82,y:2.05,w:5.96,h:4.78},{});
    addFooter(slide,`Includes ${display(data.dashboard.rows.length)} district / UC campaign records and ${display(totals.children)} children reported.`);
  }

  function addLeftoverSlide(pptx,data,total,page){
    const slide=pptx.addSlide(),leftover=data.leftover,totals=leftover.totals;
    addHeader(slide,pptx,"Leftover Cases","Status, reported targets and coverage by reason",page,total);
    addKpis(slide,pptx,[
      {label:"CASES",value:display(leftover.rows.length),color:COLORS.navy},
      {label:"PENDING",value:display(totals.Pending),color:COLORS.red},
      {label:"TARGET",value:display(totals.target),color:COLORS.orange},
      {label:"COVERAGE",value:display(totals.coverage),note:`${totals.target?Math.round(totals.coverage/totals.target*100):0}% of target`,color:COLORS.green}
    ]);
    const labels=leftover.groups.map(item=>item.reason);
    addEditableChart(slide,pptx,pptx.ChartType.bar,"Case status by reason",labels,[
      {name:"Pending",values:leftover.groups.map(item=>item.Pending),color:COLORS.red},
      {name:"Partial",values:leftover.groups.map(item=>item.Partial),color:COLORS.orange},
      {name:"Resolved",values:leftover.groups.map(item=>item.Resolved),color:COLORS.green}
    ],{x:.55,y:2.05,w:6.0,h:4.78},{stacked:true});
    addEditableChart(slide,pptx,pptx.ChartType.bar,"Target vs coverage by reason",labels,[
      {name:"Target",values:leftover.groups.map(item=>item.target),color:COLORS.blue},
      {name:"Coverage",values:leftover.groups.map(item=>item.coverage),color:COLORS.green}
    ],{x:6.82,y:2.05,w:5.96,h:4.78},{});
    addFooter(slide,`Summarizes ${display(leftover.rows.length)} source records across Boycott, Security, HR and Other.`);
  }

  function addSouthKpSlide(pptx,data,total,page){
    const slide=pptx.addSlide(),skp=data.skp,latest=skp.series[skp.series.length-1];
    addHeader(slide,pptx,"SKP UC Categorization","Category distribution across South KP campaigns",page,total);
    addKpis(slide,pptx,[
      {label:"TOTAL UCS",value:display(skp.rows.length),color:COLORS.navy},
      {label:"CAMPAIGNS",value:display(skp.series.length),color:COLORS.blue},
      {label:"LATEST CAMPAIGN",value:latest?latest.campaign:"—",color:COLORS.purple},
      {label:"LATEST CATEGORIZED",value:display(latest?skp.categories.filter(category=>category!=="Unassigned").reduce((n,category)=>n+latest[category],0):0),color:COLORS.green}
    ]);
    addEditableChart(slide,pptx,pptx.ChartType.bar,"UC category counts by campaign",skp.series.map(item=>item.campaign),
      skp.categories.map((category,index)=>({name:category,values:skp.series.map(item=>item[category]),color:[COLORS.green,"343A40",COLORS.orange,COLORS.purple,"ADB5BD"][index]})),
      {x:.55,y:2.05,w:12.23,h:4.78},{stacked:true});
    addFooter(slide,`Campaign category values are summarized from ${display(skp.rows.length)} union council rows. Charts remain editable.`);
  }

  function addActivitiesSlide(pptx,data,total,page){
    const slide=pptx.addSlide(),activities=data.activities;
    const districtCounts=new Map(),monthCounts=new Map();
    activities.forEach(activity=>{
      const district=String(activity.district||"Not stated").trim();
      districtCounts.set(district,(districtCounts.get(district)||0)+1);
      const date=String(activity.date||"");
      const month=/^\d{4}-\d{2}/.test(date)?date.slice(0,7):"Undated";
      monthCounts.set(month,(monthCounts.get(month)||0)+1);
    });
    const districts=[...districtCounts.entries()].sort((a,b)=>b[1]-a[1]).slice(0,12).reverse();
    const months=[...monthCounts.entries()].sort((a,b)=>a[0].localeCompare(b[0]));
    addHeader(slide,pptx,"Activities","Saved activity records by district and month",page,total);
    addKpis(slide,pptx,[
      {label:"SAVED ACTIVITIES",value:display(activities.length),color:COLORS.navy},
      {label:"DISTRICTS",value:display(districtCounts.size),color:COLORS.blue},
      {label:"ACTIVE MONTHS",value:display(monthCounts.size),color:COLORS.teal},
      {label:"WITH PHOTOS",value:display(activities.filter(item=>(item.photos||[]).some(photo=>photo.blob)).length),color:COLORS.purple}
    ]);
    if(activities.length){
      addEditableChart(slide,pptx,pptx.ChartType.bar,"Activities by district",districts.map(item=>item[0]),[
        {name:"Activities",values:districts.map(item=>item[1]),color:COLORS.teal}
      ],{x:.55,y:2.05,w:6.0,h:4.78},{horizontal:true});
      addEditableChart(slide,pptx,pptx.ChartType.line,"Activities over time",months.map(item=>item[0]),[
        {name:"Activities",values:months.map(item=>item[1]),color:COLORS.blue}
      ],{x:6.82,y:2.05,w:5.96,h:4.78},{});
    }else{
      slide.addShape(pptx.ShapeType.rect,{x:.55,y:2.05,w:12.23,h:4.78,fill:{color:"FFFFFF"},line:{color:COLORS.border,width:1}});
      slide.addText("No activities are currently saved for this website origin.",{x:1.1,y:4.12,w:11.1,h:.35,fontFace:"Aptos",fontSize:16,color:COLORS.muted,align:"center",margin:0});
    }
    addFooter(slide,"Activity counts use the records stored by the Activities page in this browser / website.");
  }

  function addInfluencerSlides(pptx,data,total,page){
    const slide=pptx.addSlide(),influencer=data.influencer,last=influencer.campaigns.length-1;
    const oriented=influencer.oriented[last]||0;
    addHeader(slide,pptx,"Influencer Orientation","Orientation progress and profile overview",page,total);
    addKpis(slide,pptx,[
      {label:"INFLUENCER ROSTER",value:display(influencer.rows.length),color:COLORS.navy},
      {label:"ORIENTED · LATEST CAMPAIGN",value:display(oriented),note:influencer.campaigns[last]||"",color:COLORS.green},
      {label:"REFUSAL SUPPORT YES",value:display(influencer.refusalYes),color:COLORS.orange},
      {label:"REFUSALS COVERED",value:display(influencer.refusals),color:COLORS.purple}
    ]);
    addEditableChart(slide,pptx,pptx.ChartType.bar,"Oriented influencers by campaign",influencer.campaigns,[
      {name:"Oriented",values:influencer.oriented,color:COLORS.green}
    ],{x:.55,y:2.05,w:6.0,h:4.78},{});
    addEditableChart(slide,pptx,pptx.ChartType.doughnut,"Gender distribution",influencer.gender.map(item=>item[0]),[
      {name:"Influencers",values:influencer.gender.map(item=>item[1]),color:COLORS.blue}
    ],{x:6.82,y:2.05,w:5.96,h:4.78},{showLegend:true,colors:[COLORS.blue,"D63384","ADB5BD"]});
    addFooter(slide,"Analysis excludes personal names, phone numbers and addresses from the source sheet.");

    const profile=pptx.addSlide();
    addHeader(profile,pptx,"Influencer Profile and Community Support","Occupation mix and reported support indicators",page+1,total);
    const occupation=influencer.occupations.slice(0,10).reverse();
    addEditableChart(profile,pptx,pptx.ChartType.bar,"Top influencer types / occupations",occupation.map(item=>item[0]),[
      {name:"Influencers",values:occupation.map(item=>item[1]),color:COLORS.blue}
    ],{x:.55,y:1.35,w:6.0,h:5.5},{horizontal:true});
    const support=influencer.support;
    addEditableChart(profile,pptx,pptx.ChartType.bar,"Reported community support",support.map(item=>item.label),[
      {name:"Yes",values:support.map(item=>item.yes),color:COLORS.green},
      {name:"No",values:support.map(item=>item.no),color:COLORS.red},
      {name:"Other / not stated",values:support.map(item=>item.other),color:"ADB5BD"}
    ],{x:6.82,y:1.35,w:5.96,h:5.5},{stacked:true});
    addFooter(profile,"Values are counts of source records; blank and N/A responses are grouped as other / not stated.");
  }

  const SCOPE_NAMES={
    all:"All Pages",
    dashboard:"PMC and Refusal Clusters",
    activities:"Activities",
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
    pptx.theme={headFontFace:"Aptos Display",bodyFontFace:"Aptos",lang:"en-US"};
    const total=scope==="all"?7:scope==="influencer"?2:1;
    if(scope==="all"){
      addCover(pptx,data,total);
      addDashboardSlides(pptx,data,total,2);
      addLeftoverSlide(pptx,data,total,3);
      addSouthKpSlide(pptx,data,total,4);
      addActivitiesSlide(pptx,data,total,5);
      addInfluencerSlides(pptx,data,total,6);
    }else if(scope==="dashboard")addDashboardSlides(pptx,data,total,1);
    else if(scope==="leftover")addLeftoverSlide(pptx,data,total,1);
    else if(scope==="southKp")addSouthKpSlide(pptx,data,total,1);
    else if(scope==="activities")addActivitiesSlide(pptx,data,total,1);
    else if(scope==="influencer")addInfluencerSlides(pptx,data,total,1);
    const timestamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,14);
    const suffix=scope==="all"?"All_Pages":scope.replace(/([a-z])([A-Z])/g,"$1_$2");
    const fileName=`SBC_${suffix}_Analysis_${timestamp}.pptx`;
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

  function addActivitiesExcel(XLSX,workbook,data){
    const districts=new Map(),months=new Map();
    data.activities.forEach(activity=>{
      const district=String(activity.district||"Not stated").trim();
      const date=String(activity.date||"");
      const month=/^\d{4}-\d{2}/.test(date)?date.slice(0,7):"Undated";
      districts.set(district,(districts.get(district)||0)+1);
      months.set(month,(months.get(month)||0)+1);
    });
    appendJsonSheet(XLSX,workbook,"Activity Summary",[
      ...[...districts.entries()].map(([district,count])=>({Breakdown:"District",Name:district,Activities:count})),
      ...[...months.entries()].sort((a,b)=>a[0].localeCompare(b[0])).map(([month,count])=>({Breakdown:"Month",Name:month,Activities:count}))
    ]);
    appendJsonSheet(XLSX,workbook,"Activities",data.activities.map(activity=>({
      Date:activity.date,District:activity.district,Title:activity.title,Details:activity.details,
      "Photo count":(activity.photos||[]).length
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
      activities:()=>addActivitiesExcel(XLSX,workbook,data),
      leftover:()=>addLeftoverExcel(XLSX,workbook,data),
      southKp:()=>addSouthKpExcel(XLSX,workbook,data),
      influencer:()=>addInfluencerExcel(XLSX,workbook,data)
    };
    const scopes=scope==="all"?Object.keys(builders):[scope];
    scopes.forEach(key=>builders[key]());
    if(!workbook.SheetNames.length)throw new Error(`No Excel sheets were created for ${SCOPE_NAMES[scope]}.`);
    const timestamp=new Date().toISOString().replace(/[-:T]/g,"").slice(0,14);
    const suffix=scope==="all"?"All_Pages":scope.replace(/([a-z])([A-Z])/g,"$1_$2");
    const fileName=`SBC_${suffix}_Analysis_${timestamp}.xlsx`;
    XLSX.writeFile(workbook,fileName);
    return fileName;
  }

  async function createReport(scope,format){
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
