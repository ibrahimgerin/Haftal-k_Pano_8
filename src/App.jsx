import React, { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from "recharts";

// localStorage wrapper - SYNCHRONOUS
var P = "hrp_";
function sGet(k) {
  var v = localStorage.getItem(P + k);
  if (v === null) return null;
  return { value: v };
}
function sSet(k, v) {
  try { localStorage.setItem(P + k, v); return true; } catch(e) { return false; }
}

const DAYSL=["Pazartesi","Sali","Carsamba","Persembe","Cuma"];
const STS=["Baslamadi","Devam Ediyor","Tamamlandi","Beklemede"];
const IMP=["Yuksek","Orta","Dusuk"];
const SC={"Baslamadi":{bg:"#fef3c7",t:"#92400e",d:"#f59e0b"},"Devam Ediyor":{bg:"#dbeafe",t:"#1e40af",d:"#3b82f6"},"Tamamlandi":{bg:"#d1fae5",t:"#065f46",d:"#10b981"},"Beklemede":{bg:"#fee2e2",t:"#991b1b",d:"#ef4444"}};
const IC={"Yuksek":{bg:"#fee2e2",t:"#dc2626"},"Orta":{bg:"#fef3c7",t:"#d97706"},"Dusuk":{bg:"#f0fdf4",t:"#16a34a"}};
const TCC=["#3b82f6","#8b5cf6","#06b6d4","#f59e0b","#ec4899","#14b8a6","#f97316","#6366f1"];
const UK="hr-p-users-v19",PK="hr-p-perms-v19",IK="hr-p-idx-v19",SK="hr-p-settings-v19";
const wK=id=>"hr-p-wk-v19-"+id;
const INP={width:"100%",padding:"8px 10px",border:"1px solid #d1d5db",borderRadius:7,fontSize:13,fontFamily:"inherit",outline:"none",boxSizing:"border-box",background:"#fff"};
const TI={width:"100%",padding:"6px 4px",border:"1px solid #d1d5db",borderRadius:7,fontSize:13,fontFamily:"inherit",outline:"none",boxSizing:"border-box",background:"#fff",textAlign:"center"};
const TH={padding:"8px 10px",fontSize:12,fontWeight:700,color:"#475569",background:"#f8fafc",borderBottom:"1px solid #e2e8f0",textAlign:"center",whiteSpace:"nowrap"};
const TD={padding:"6px 10px",fontSize:13,borderBottom:"1px solid #f1f5f9",textAlign:"center"};
const TDL={padding:"6px 10px",fontSize:13,borderBottom:"1px solid #f1f5f9",textAlign:"left",fontWeight:600};
const TR={padding:"6px 10px",fontSize:13,borderBottom:"1px solid #f1f5f9",textAlign:"center",fontWeight:700,background:"#f0f9ff"};

function CellTip(props){
var text=props.text||"-";var align=props.align||"left";
var _s=useState(false),show=_s[0],setShow=_s[1];
return(<div style={{position:"relative"}}>
<div onClick={function(){if(text.length>15)setShow(!show);}} style={{maxWidth:180,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",cursor:text.length>15?"pointer":"default",textAlign:align,fontWeight:align==="left"?600:400}} title={text}>{text}</div>
{show&&<div onClick={function(){setShow(false);}} style={{position:"absolute",top:"100%",left:0,zIndex:50,background:"#0f172a",color:"#fff",padding:"10px 14px",borderRadius:8,fontSize:13,lineHeight:1.5,maxWidth:320,minWidth:180,boxShadow:"0 8px 24px rgba(0,0,0,0.25)",wordBreak:"break-word",whiteSpace:"normal",marginTop:4}}>{text}</div>}
</div>);
}

function defUsers(){return[
{id:"u1",username:"ibrahim",password:"1234",displayName:"Ibrahim",role:"team"},
{id:"u2",username:"ayse",password:"1234",displayName:"Ayse",role:"team"},
{id:"u3",username:"mehmet",password:"1234",displayName:"Mehmet",role:"team"},
{id:"u4",username:"zeynep",password:"1234",displayName:"Zeynep",role:"team"},
{id:"u5",username:"yonetici",password:"1234",displayName:"Yonetici",role:"manager"},
{id:"u6",username:"admin",password:"admin",displayName:"Admin",role:"admin"}
];}
function teamOf(u){return u.filter(x=>x.role==="team").map(x=>x.displayName);}
function defPerms(t){var p={};t.forEach(function(n){p[n]={tasks:true,workforce:true,remote:true,editOthers:false,createWeek:false,lockWeek:false,exportExcel:true};});return p;}
function getMon(d){var dt=new Date(d);var diff=(dt.getDay()===0?-6:1)-dt.getDay();dt.setDate(dt.getDate()+diff);dt.setHours(0,0,0,0);return dt;}
function fD(d){return String(d.getDate()).padStart(2,"0")+"."+String(d.getMonth()+1).padStart(2,"0");}
function mId(m){return m.getFullYear()+"-"+String(m.getMonth()+1).padStart(2,"0")+"-"+String(m.getDate()).padStart(2,"0");}
function mLbl(m){var f=new Date(m);f.setDate(m.getDate()+4);return fD(m)+" - "+fD(f)+" "+m.getFullYear();}
function addD(d,n){var r=new Date(d);r.setDate(r.getDate()+n);return r;}
function Lbl(props){return React.createElement("label",{style:{fontSize:11,fontWeight:600,color:"#64748b",display:"block",marginBottom:3}},props.children);}

function emptyWf(){return{
prevYear:{by:{prevEnd:"",exits:"",entries:"",transfers:"",current:"",openPos:""},my:{prevEnd:"",exits:"",entries:"",transfers:"",current:"",openPos:""}},
currentYear:{by:{prevEnd:"",entries:"",exits:"",transfers:"",current:"",openPos:""},my:{prevEnd:"",entries:"",exits:"",transfers:"",current:"",openPos:""}},
weekly:{by:{prevFriOpen:"",weekEntries:"",weekExits:"",monEntries:""},my:{prevFriOpen:"",weekEntries:"",weekExits:"",monEntries:""},engelli:{prevFriOpen:"",weekEntries:"",weekExits:"",monEntries:""}},
starters:[],openPositions:[]
};}

function sampleWf(){return{
prevYear:{by:{prevEnd:"401",exits:"34",entries:"37",transfers:"10",current:"401",openPos:"9"},my:{prevEnd:"1213",exits:"58",entries:"192",transfers:"5",current:"1213",openPos:"4"}},
currentYear:{by:{prevEnd:"401",entries:"11",exits:"22",transfers:"1",current:"393",openPos:"26"},my:{prevEnd:"1213",entries:"3",exits:"55",transfers:"1",current:"1160",openPos:"55"}},
weekly:{by:{prevFriOpen:"22",weekEntries:"0",weekExits:"0",monEntries:"0"},my:{prevFriOpen:"55",weekEntries:"0",weekExits:"0",monEntries:"0"},engelli:{prevFriOpen:"0",weekEntries:"0",weekExits:"0",monEntries:"0"}},
starters:[],
openPositions:[
{id:"op1",dept:"AYEDAS AYDINLATMA VE BAKIM MUD.",pos:"ELEKTRIK DAG. TEKNIK GOREVLISI",collar:"MY",process:"Aydinlatma",openCount:"5",totalCount:"10"},
{id:"op2",dept:"BOGAZ MUSTERI OPR. MUD.",pos:"ELEKTRIK DAG. ENDEKS OKUMA GOR.",collar:"MY",process:"Endeks",openCount:"4",totalCount:"5"},
{id:"op3",dept:"BOGAZ SEBEKE OPR. MUD.",pos:"ELEKTRIK DAG. TEKNIK GOREVLISI",collar:"MY",process:"Ariza Onarim",openCount:"8",totalCount:"11"}
]
};}

function emptyEdu(){return[
{id:"e1",name:"ISG Periyodik (8 Saat)",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e2",name:"ISG 4+4",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e3",name:"Kaza Sonrasi ISG",hours:"09:00-11:00/14:00-16:00",location:"AYEDAS GM",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e4",name:"Ilk Yardim Egitimi",hours:"09:00-17:00",location:"AYEDAS GM",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""}
];}

function sampleEdu(){return[
{id:"e1",name:"ISG Periyodik (8 Saat)",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"400",remaining:"1146",lastWeek:"65",thisWeekTotal:"62",mon:"",tue:"62",wed:"",thu:"",fri:""},
{id:"e2",name:"ISG 4+4",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"297",remaining:"7",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e3",name:"Kaza Sonrasi ISG",hours:"09:00-11:00/14:00-16:00",location:"AYEDAS GM",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e4",name:"Ilk Yardim Egitimi",hours:"09:00-17:00",location:"AYEDAS GM",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""}
];}

function buildSamples(tn){
var m0=getMon(new Date()),m1=addD(m0,-7),m2=addD(m0,-14);
var names=tn.length>=2?tn:["Ibrahim","Ayse","Mehmet","Zeynep"];

// WEEK 3 (2 hafta once - en eski)
var T3={},R3={};
names.forEach(function(nm,i){
R3[nm]=i===0?["Carsamba","Cuma"]:i===1?["Persembe"]:i===2?["Sali"]:[];
if(i===0)T3[nm]=[
{id:"t101",name:"Performans Sistemi Dijitallestirme",status:"Devam Ediyor",importance:"Yuksek",startDate:"01.03",endDate:"30.09",needsHelp:false,desc:"Modul secimi yapildi, teknik ekiple toplanti planlandi"},
{id:"t102",name:"10. Donem Enter Hazirliklari",status:"Devam Ediyor",importance:"Orta",startDate:"01.01",endDate:"30.06",needsHelp:false,desc:"Video mulakat asamasindayiz"}
];
else if(i===1)T3[nm]=[
{id:"t201",name:"ISG Egitimleri Planlama",status:"Devam Ediyor",importance:"Yuksek",startDate:"05.01",endDate:"31.12",needsHelp:false,desc:"8 saat egitimler devam ediyor, bu hafta 65 kisi tamamladi"},
{id:"t202",name:"SPARK 2026",status:"Devam Ediyor",importance:"Orta",startDate:"31.12",endDate:"15.08",needsHelp:false,desc:"Acilis yapildi, ekipler projelere basladi"}
];
else if(i===2)T3[nm]=[
{id:"t301",name:"Lise Stajyer Programi",status:"Devam Ediyor",importance:"Orta",startDate:"06.07",endDate:"30.09",needsHelp:false,desc:"15 ogrenci staja basladi, ISG egitimleri tamamlandi"},
{id:"t302",name:"EnBiz 2026",status:"Devam Ediyor",importance:"Orta",startDate:"01.01",endDate:"31.12",needsHelp:false,desc:"Universitelerle gorusmeler devam ediyor"}
];
else T3[nm]=[
{id:"t401",name:"OBP Gelisim Gorusmeleri",status:"Devam Ediyor",importance:"Orta",startDate:"31.05",endDate:"30.09",needsHelp:false,desc:"Mayis sonuna kadar planlama yapildi"},
{id:"t402",name:"Operasyonel Gelisim Programi",status:"Baslamadi",importance:"Dusuk",startDate:"02.06",endDate:"31.12",needsHelp:false,desc:""}
];
});
var wf3={
prevYear:{by:{prevEnd:"401",exits:"34",entries:"37",transfers:"10",current:"401",openPos:"9"},my:{prevEnd:"1213",exits:"58",entries:"192",transfers:"5",current:"1213",openPos:"4"}},
currentYear:{by:{prevEnd:"401",entries:"9",exits:"20",transfers:"1",current:"391",openPos:"28"},my:{prevEnd:"1213",entries:"3",exits:"52",transfers:"1",current:"1163",openPos:"52"}},
weekly:{by:{prevFriOpen:"28",weekEntries:"2",weekExits:"1",monEntries:"1"},my:{prevFriOpen:"53",weekEntries:"0",weekExits:"1",monEntries:"0"},engelli:{prevFriOpen:"0",weekEntries:"0",weekExits:"0",monEntries:"0"}},
starters:[
{id:"st31",name:"Ahmet Yilmaz",dept:"BOGAZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",metHR:"Evet",responsible:"Ibrahim",process:"Ariza Onarim"},
{id:"st32",name:"Elif Kara",dept:"MARMARA MUSTERI OPR. MUD.",pos:"Endeks Okuma Gorevlisi",collar:"MY",metHR:"Hayir",responsible:"Sinem",process:"Endeks"}
],
openPositions:[
{id:"op31",dept:"AYEDAS AYDINLATMA VE BAKIM MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Aydinlatma - Bakim",openCount:"6",totalCount:"10"},
{id:"op32",dept:"BOGAZ MUSTERI OPR. MUD.",pos:"Elektrik Dag. Endeks Okuma Gor.",collar:"MY",process:"Endeks",openCount:"5",totalCount:"5"},
{id:"op33",dept:"BOGAZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"9",totalCount:"11"},
{id:"op34",dept:"KARADENIZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"8",totalCount:"10"},
{id:"op35",dept:"MARMARA SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"6",totalCount:"5"}
]};
var edu3=[
{id:"e31",name:"ISG Periyodik (8 Saat)",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"335",remaining:"1211",lastWeek:"58",thisWeekTotal:"65",mon:"",tue:"65",wed:"",thu:"",fri:""},
{id:"e32",name:"ISG 4+4",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"290",remaining:"14",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e33",name:"Kaza Sonrasi ISG",hours:"09:00-11:00/14:00-16:00",location:"AYEDAS GM",yearTotal:"12",remaining:"",lastWeek:"3",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e34",name:"Ilk Yardim Egitimi",hours:"09:00-17:00",location:"AYEDAS GM",yearTotal:"18",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""}
];

// WEEK 2 (gecen hafta) - carry forward + updates
var T2={};
names.forEach(function(nm,i){
R2_tmp=i===0?["Carsamba","Cuma"]:i===1?["Persembe"]:i===2?["Sali"]:[];
if(i===0)T2[nm]=[
{id:"t103",name:"Performans Sistemi Dijitallestirme",status:"Devam Ediyor",importance:"Yuksek",startDate:"01.03",endDate:"30.09",needsHelp:false,desc:"Teknik ekiple toplanti yapildi, pilot modul belirlendi"},
{id:"t104",name:"10. Donem Enter Hazirliklari",status:"Devam Ediyor",importance:"Orta",startDate:"01.01",endDate:"30.06",needsHelp:false,desc:"Fonksiyonel yol mulakatlarina basladik"}
];
else if(i===1)T2[nm]=[
{id:"t203",name:"ISG Egitimleri Planlama",status:"Devam Ediyor",importance:"Yuksek",startDate:"05.01",endDate:"31.12",needsHelp:false,desc:"62 kisi daha tamamladi, toplam 400 oldu"},
{id:"t204",name:"SPARK 2026",status:"Devam Ediyor",importance:"Orta",startDate:"31.12",endDate:"15.08",needsHelp:false,desc:"Ekipler calismaya devam ediyor, 13 Agustos kapanis sunumlari"}
];
else if(i===2)T2[nm]=[
{id:"t303",name:"Lise Stajyer Programi",status:"Devam Ediyor",importance:"Orta",startDate:"06.07",endDate:"30.09",needsHelp:false,desc:"Elektrik 101 egitimi tamamlandi, SCADA gezisi planlandi"},
{id:"t304",name:"EnBiz 2026",status:"Devam Ediyor",importance:"Orta",startDate:"01.01",endDate:"31.12",needsHelp:false,desc:"Aksiyon sureci baslatildi, webinar hedef kitlesi belirlendi"}
];
else T2[nm]=[
{id:"t403",name:"OBP Gelisim Gorusmeleri",status:"Devam Ediyor",importance:"Orta",startDate:"31.05",endDate:"30.09",needsHelp:false,desc:"Gorusmeler devam ediyor"},
{id:"t404",name:"Operasyonel Gelisim Programi",status:"Devam Ediyor",importance:"Dusuk",startDate:"02.06",endDate:"31.12",needsHelp:false,desc:"Baskent ekipleri ile gorusuldu, kit fiyatlari aliniyor"}
];
});
var R2={};
names.forEach(function(nm,i){R2[nm]=i===0?["Carsamba","Cuma"]:i===1?["Persembe"]:i===2?["Sali","Cuma"]:[];});
var wf2={
prevYear:{by:{prevEnd:"401",exits:"34",entries:"37",transfers:"10",current:"401",openPos:"9"},my:{prevEnd:"1213",exits:"58",entries:"192",transfers:"5",current:"1213",openPos:"4"}},
currentYear:{by:{prevEnd:"401",entries:"11",exits:"21",transfers:"1",current:"392",openPos:"27"},my:{prevEnd:"1213",entries:"3",exits:"53",transfers:"1",current:"1162",openPos:"53"}},
weekly:{by:{prevFriOpen:"27",weekEntries:"0",weekExits:"1",monEntries:"0"},my:{prevFriOpen:"53",weekEntries:"0",weekExits:"2",monEntries:"0"},engelli:{prevFriOpen:"0",weekEntries:"0",weekExits:"0",monEntries:"0"}},
starters:[],
openPositions:[
{id:"op21",dept:"AYEDAS AYDINLATMA VE BAKIM MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Aydinlatma - Bakim",openCount:"5",totalCount:"10"},
{id:"op22",dept:"BOGAZ MUSTERI OPR. MUD.",pos:"Elektrik Dag. Endeks Okuma Gor.",collar:"MY",process:"Endeks",openCount:"4",totalCount:"5"},
{id:"op23",dept:"BOGAZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"8",totalCount:"11"},
{id:"op24",dept:"KARADENIZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"8",totalCount:"10"},
{id:"op25",dept:"MARMARA SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"6",totalCount:"5"}
]};
var edu2=[
{id:"e21",name:"ISG Periyodik (8 Saat)",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"400",remaining:"1146",lastWeek:"65",thisWeekTotal:"62",mon:"",tue:"62",wed:"",thu:"",fri:""},
{id:"e22",name:"ISG 4+4",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"297",remaining:"7",lastWeek:"7",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e23",name:"Kaza Sonrasi ISG",hours:"09:00-11:00/14:00-16:00",location:"AYEDAS GM",yearTotal:"12",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e24",name:"Ilk Yardim Egitimi",hours:"09:00-17:00",location:"AYEDAS GM",yearTotal:"18",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""}
];

// WEEK 1 (bu hafta - aktif)
var T1={};
names.forEach(function(nm,i){
if(i===0)T1[nm]=[
{id:"t105",name:"Performans Sistemi Dijitallestirme",status:"Devam Ediyor",importance:"Yuksek",startDate:"01.03",endDate:"30.09",needsHelp:false,desc:"Pilot modul test asamasinda"},
{id:"t106",name:"10. Donem Enter Hazirliklari",status:"Devam Ediyor",importance:"Orta",startDate:"01.01",endDate:"30.06",needsHelp:false,desc:"14u haftasi elektrik yolu mulakatlarina baslayacagiz"}
];
else if(i===1)T1[nm]=[
{id:"t205",name:"ISG Egitimleri Planlama",status:"Devam Ediyor",importance:"Yuksek",startDate:"05.01",endDate:"31.12",needsHelp:false,desc:"Sertifika konusu gundeme geldi, makro kurulacak"},
{id:"t206",name:"SPARK 2026",status:"Devam Ediyor",importance:"Orta",startDate:"31.12",endDate:"15.08",needsHelp:false,desc:"13 Agustos kapanis sunumlari yapilacak"}
];
else if(i===2)T1[nm]=[
{id:"t305",name:"Lise Stajyer Programi",status:"Devam Ediyor",importance:"Orta",startDate:"06.07",endDate:"30.09",needsHelp:false,desc:"Excel egitimi ve mulakat teknikleri egitimi planlanacak"},
{id:"t306",name:"EnBiz 2026",status:"Devam Ediyor",importance:"Orta",startDate:"01.01",endDate:"31.12",needsHelp:false,desc:"Aksiyon sureci baslatildi"}
];
else T1[nm]=[
{id:"t405",name:"OBP Gelisim Gorusmeleri",status:"Devam Ediyor",importance:"Orta",startDate:"31.05",endDate:"30.09",needsHelp:false,desc:""},
{id:"t406",name:"Operasyonel Gelisim Programi",status:"Devam Ediyor",importance:"Dusuk",startDate:"02.06",endDate:"31.12",needsHelp:false,desc:"Kit fiyatlari aliniyor"}
];
});
var R1={};
names.forEach(function(nm,i){R1[nm]=i===0?["Carsamba","Cuma"]:i===1?["Persembe"]:i===2?["Sali","Cuma"]:[];});
var wf1={
prevYear:{by:{prevEnd:"401",exits:"34",entries:"37",transfers:"10",current:"401",openPos:"9"},my:{prevEnd:"1213",exits:"58",entries:"192",transfers:"5",current:"1213",openPos:"4"}},
currentYear:{by:{prevEnd:"401",entries:"11",exits:"22",transfers:"1",current:"393",openPos:"26"},my:{prevEnd:"1213",entries:"3",exits:"55",transfers:"1",current:"1160",openPos:"55"}},
weekly:{by:{prevFriOpen:"22",weekEntries:"0",weekExits:"0",monEntries:"0"},my:{prevFriOpen:"55",weekEntries:"0",weekExits:"0",monEntries:"0"},engelli:{prevFriOpen:"0",weekEntries:"0",weekExits:"0",monEntries:"0"}},
starters:[],
openPositions:[
{id:"op11",dept:"AYEDAS AYDINLATMA VE BAKIM MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Aydinlatma - Bakim",openCount:"5",totalCount:"10"},
{id:"op12",dept:"BOGAZ MUSTERI OPR. MUD.",pos:"Elektrik Dag. Endeks Okuma Gor.",collar:"MY",process:"Endeks",openCount:"4",totalCount:"5"},
{id:"op13",dept:"BOGAZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"8",totalCount:"11"},
{id:"op14",dept:"KARADENIZ SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"8",totalCount:"10"},
{id:"op15",dept:"MARMARA SEBEKE OPR. MUD.",pos:"Elektrik Dag. Teknik Gorevlisi",collar:"MY",process:"Ariza Onarim",openCount:"6",totalCount:"5"}
]};
var edu1=[
{id:"e11",name:"ISG Periyodik (8 Saat)",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"400",remaining:"1146",lastWeek:"62",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e12",name:"ISG 4+4",hours:"08:30-17:30",location:"AYEDAS GM",yearTotal:"297",remaining:"7",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e13",name:"Kaza Sonrasi ISG",hours:"09:00-11:00/14:00-16:00",location:"AYEDAS GM",yearTotal:"12",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""},
{id:"e14",name:"Ilk Yardim Egitimi",hours:"09:00-17:00",location:"AYEDAS GM",yearTotal:"18",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""}
];

return[
{id:mId(m2),label:mLbl(m2),locked:true,ts:m2.toISOString(),data:{tasks:T3,workforce:wf3,education:edu3,remote:R3,ready:{Ibrahim:true,Ayse:true,Mehmet:true,Zeynep:true}}},
{id:mId(m1),label:mLbl(m1),locked:true,ts:m1.toISOString(),data:{tasks:T2,workforce:wf2,education:edu2,remote:R2,ready:{Ibrahim:true,Ayse:true,Mehmet:true,Zeynep:false}}},
{id:mId(m0),label:mLbl(m0),locked:false,ts:m0.toISOString(),data:{tasks:T1,workforce:wf1,education:edu1,remote:R1,ready:{Ibrahim:true,Ayse:true,Mehmet:false,Zeynep:false}}}
];
}

function ReadCard(props){
var task=props.task;
var sc=SC[task.status]||SC["Baslamadi"];var ic=IC[task.importance]||IC["Orta"];var done=task.status==="Tamamlandi";
return(<div style={{border:"1px solid #f1f5f9",borderRadius:10,padding:"12px 14px",marginBottom:8,background:done?"#fafffe":"#fff",borderLeft:"3px solid "+(done?"#10b981":sc.d),opacity:done?0.7:1}}>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",gap:8,flexWrap:"wrap"}}><span style={{fontWeight:600,fontSize:14,flex:1}}>{task.name||"Isimsiz"}</span><div style={{display:"flex",gap:4,flexWrap:"wrap"}}><span style={{fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:14,background:sc.bg,color:sc.t}}>{task.status}</span><span style={{fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:14,background:ic.bg,color:ic.t}}>{task.importance}</span>{task.needsHelp&&<span style={{fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:14,background:"#fef2f2",color:"#dc2626"}}>SOS</span>}</div></div>
<div style={{marginTop:5,fontSize:12,color:"#64748b"}}>{task.startDate||"-"} {"-> "}{task.endDate||"-"}</div>
{task.desc&&<p style={{margin:"6px 0 0",fontSize:13,color:"#475569",lineHeight:1.5}}>{task.desc}</p>}
</div>);
}

function EditCard(props){
var task=props.task,idx=props.idx,person=props.person,color=props.color,data=props.data,onUpdate=props.onUpdate;
var tasks=data.tasks&&data.tasks[person]?data.tasks[person]:[];
var upd=function(f,v){var n=tasks.slice();n[idx]=Object.assign({},n[idx]);n[idx][f]=v;onUpdate(Object.assign({},data,{tasks:Object.assign({},data.tasks,{[person]:n})}));};
return(<div style={{border:"1px solid #e2e8f0",borderRadius:10,padding:12,marginBottom:8,background:"#fff",borderLeft:"3px solid "+color}}>
<div style={{marginBottom:8}}><Lbl>Gorev / Proje Adi</Lbl><input value={task.name} onChange={function(e){upd("name",e.target.value);}} style={INP} placeholder="Gorev veya proje adi"/></div>
<div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr auto",gap:6,alignItems:"end",marginBottom:8}}>
<div><Lbl>Durum</Lbl><select value={task.status} onChange={function(e){upd("status",e.target.value);}} style={Object.assign({},INP,{cursor:"pointer"})}>{STS.map(function(s){return <option key={s} value={s}>{s}</option>;})}</select></div>
<div><Lbl>Onem</Lbl><select value={task.importance} onChange={function(e){upd("importance",e.target.value);}} style={Object.assign({},INP,{cursor:"pointer"})}>{IMP.map(function(s){return <option key={s} value={s}>{s}</option>;})}</select></div>
<div><Lbl>Baslangic</Lbl><input value={task.startDate} onChange={function(e){upd("startDate",e.target.value);}} style={INP} placeholder="01.07"/></div>
<div><Lbl>Bitis</Lbl><input value={task.endDate} onChange={function(e){upd("endDate",e.target.value);}} style={INP} placeholder="31.07"/></div>
<button onClick={function(){upd("needsHelp",!task.needsHelp);}} style={{padding:"7px 10px",borderRadius:7,border:task.needsHelp?"2px solid #dc2626":"1px solid #e2e8f0",background:task.needsHelp?"#fef2f2":"#f8fafc",cursor:"pointer",fontSize:12,fontWeight:600,color:task.needsHelp?"#dc2626":"#94a3b8",whiteSpace:"nowrap"}}>{task.needsHelp?"SOS Var":"SOS Yok"}</button>
</div>
<div style={{marginBottom:8}}><Lbl>Aciklama</Lbl><textarea value={task.desc} onChange={function(e){upd("desc",e.target.value);}} style={Object.assign({},INP,{minHeight:45,resize:"vertical"})} placeholder="Bu hafta ne yapildi?"/></div>
<div style={{textAlign:"right"}}><button onClick={function(){onUpdate(Object.assign({},data,{tasks:Object.assign({},data.tasks,{[person]:tasks.filter(function(_,j){return j!==idx;})})}));}} style={{padding:"4px 10px",background:"#fee2e2",color:"#dc2626",border:"none",borderRadius:6,fontSize:12,cursor:"pointer"}}>Sil</button></div>
</div>);
}

function PersonCard(props){
var person=props.person,pi=props.pi,data=props.data,onUpdate=props.onUpdate,userName=props.userName,isAdmin=props.isAdmin,isLocked=props.isLocked,canEditThis=props.canEditThis,openPerson=props.openPerson,setOpenPerson=props.setOpenPerson,isReady=props.isReady,showReady=props.showReady;
var tasks=data.tasks&&data.tasks[person]?data.tasks[person]:[];
var isMe=person===userName;var isOpen=openPerson===person||openPerson===null;var color=TCC[pi%TCC.length];
var doneT=tasks.filter(function(t2){return t2.status==="Tamamlandi";});
var activeT=tasks.filter(function(t2){return t2.status!=="Tamamlandi";});
var helpC=tasks.filter(function(t2){return t2.needsHelp;}).length;
return(<div style={{border:isReady&&showReady?"2px solid #16a34a":isMe&&!isAdmin?"2px solid "+color:"1px solid #e2e8f0",borderRadius:14,background:"#fff",overflow:"hidden"}}>
<div onClick={function(){setOpenPerson(openPerson===person?null:person);}} style={{padding:"14px 18px",display:"flex",justifyContent:"space-between",alignItems:"center",cursor:"pointer",background:isReady&&showReady?"#f0fdf408":isMe&&!isAdmin?color+"08":"#fafbfc",borderBottom:isOpen?"1px solid #f1f5f9":"none"}}>
<div style={{display:"flex",alignItems:"center",gap:10}}>
<div style={{width:38,height:38,borderRadius:10,background:isReady&&showReady?"#16a34a18":color+"18",display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800,fontSize:16,color:isReady&&showReady?"#16a34a":color}}>{isReady&&showReady?"✓":person[0]}</div>
<div><span style={{fontWeight:700,fontSize:15}}>{person}</span>{showReady&&<span style={{marginLeft:6,fontSize:10,fontWeight:700,padding:"2px 8px",borderRadius:10,background:isReady?"#dcfce7":"#fef3c7",color:isReady?"#16a34a":"#92400e"}}>{isReady?"Hazir":"Bekliyor"}</span>}<div style={{display:"flex",gap:6,marginTop:2}}><span style={{fontSize:11,color:"#64748b",background:"#f1f5f9",padding:"1px 7px",borderRadius:10}}>{activeT.length} aktif</span><span style={{fontSize:11,color:"#16a34a",background:"#f0fdf4",padding:"1px 7px",borderRadius:10}}>{doneT.length} tamam</span>{helpC>0&&<span style={{fontSize:11,color:"#dc2626",background:"#fef2f2",padding:"1px 7px",borderRadius:10}}>SOS {helpC}</span>}</div></div>
</div>
<span style={{fontSize:18,color:"#94a3b8"}}>&#9662;</span>
</div>
{isOpen&&(<div style={{padding:"10px 18px 14px"}}>
{activeT.length>0&&<div style={{marginBottom:10}}>{activeT.map(function(t2){var ri=tasks.indexOf(t2);return canEditThis&&!isLocked?<EditCard key={t2.id} task={t2} idx={ri} person={person} color={color} data={data} onUpdate={onUpdate}/>:<ReadCard key={t2.id} task={t2}/>;})}</div>}
{doneT.length>0&&<div style={{marginBottom:14,opacity:0.6}}><p style={{fontSize:11,fontWeight:700,color:"#16a34a",margin:"0 0 6px"}}>Tamamlananlar</p>{doneT.map(function(t2){var ri=tasks.indexOf(t2);return canEditThis&&!isLocked?<EditCard key={t2.id} task={t2} idx={ri} person={person} color={color} data={data} onUpdate={onUpdate}/>:<ReadCard key={t2.id} task={t2}/>;})}</div>}
{tasks.length===0&&<p style={{color:"#cbd5e1",fontSize:13,textAlign:"center",padding:16}}>Henuz gorev eklenmedi</p>}
{canEditThis&&!isLocked&&<button onClick={function(){var nt={id:"t"+Date.now(),name:"",status:"Baslamadi",importance:"Orta",startDate:"",endDate:"",needsHelp:false,desc:""};onUpdate(Object.assign({},data,{tasks:Object.assign({},data.tasks,{[person]:tasks.concat([nt])})}));}} style={{width:"100%",marginTop:4,padding:"8px",background:color+"12",color:color,border:"1px dashed "+color,borderRadius:8,fontSize:13,fontWeight:600,cursor:"pointer"}}>+ Yeni Gorev Ekle</button>}
</div>)}
</div>);
}

function KadroGrid(props){
var title=props.title,cols=props.cols,rowDefs=props.rowDefs,vals=props.vals,onChange=props.onChange,readOnly=props.readOnly;
var getTotal=function(ck){var s=0,h=false;rowDefs.forEach(function(r){var v=vals&&vals[r.key]&&vals[r.key][ck];if(v&&v!==""){s+=Number(v)||0;h=true;}});return h?String(s):"";};
return(
<div style={{marginBottom:24}}>
<h3 style={{fontSize:15,fontWeight:700,color:"#0f172a",margin:"0 0 10px"}}>{title}</h3>
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:10,overflow:"auto"}}>
<table style={{width:"100%",borderCollapse:"collapse",minWidth:500}}>
<thead><tr><th style={Object.assign({},TH,{textAlign:"left"})}>Yaka Turu</th>{cols.map(function(c){return <th key={c.key} style={TH}>{c.label}</th>;})}</tr></thead>
<tbody>
{rowDefs.map(function(r){
var rv=vals&&vals[r.key]?vals[r.key]:{};
return(<tr key={r.key}><td style={TDL}>{r.label}</td>{cols.map(function(c){
return <td key={c.key} style={TD}>{readOnly?<span style={{fontWeight:500}}>{rv[c.key]||"-"}</span>
:<input value={rv[c.key]||""} onChange={function(e){onChange(r.key,c.key,e.target.value);}} style={TI} placeholder="0"/>}</td>;
})}</tr>);
})}
<tr><td style={Object.assign({},TR,{textAlign:"left"})}>Genel Toplam</td>{cols.map(function(c){return <td key={c.key} style={TR}>{getTotal(c.key)||"-"}</td>;})}</tr>
</tbody></table></div></div>
);
}

function LoginScreen(props){
var onLogin=props.onLogin,users=props.users;
var _u=useState(""),username=_u[0],setUsername=_u[1];
var _p=useState(""),password=_p[0],setPassword=_p[1];
var _e=useState(""),error=_e[0],setError=_e[1];
var go=function(){var f=users.find(function(u){return u.username===username.toLowerCase().trim()&&u.password===password;});if(f){onLogin(f);setError("");}else{setError("Hatali giris");}};
return(<div style={{minHeight:"100vh",display:"flex",alignItems:"center",justifyContent:"center",background:"linear-gradient(135deg,#0f172a,#1e293b)",fontFamily:"'Inter',system-ui,sans-serif"}}>
<div style={{background:"#fff",borderRadius:20,padding:"48px 40px",width:400,boxShadow:"0 25px 60px rgba(0,0,0,0.3)"}}>
<div style={{textAlign:"center",marginBottom:32}}><h1 style={{fontSize:22,fontWeight:800,margin:0}}>HR Haftalik Pano</h1><p style={{fontSize:13,color:"#64748b",marginTop:5}}>Giris yapin</p></div>
<div style={{display:"flex",flexDirection:"column",gap:12}}>
<div><Lbl>Kullanici Adi</Lbl><input value={username} onChange={function(e){setUsername(e.target.value);}} onKeyDown={function(e){if(e.key==="Enter")go();}} style={Object.assign({},INP,{fontSize:15})} placeholder="kullanici adiniz" autoFocus/></div>
<div><Lbl>Sifre</Lbl><input type="password" value={password} onChange={function(e){setPassword(e.target.value);}} onKeyDown={function(e){if(e.key==="Enter")go();}} style={Object.assign({},INP,{fontSize:15})} placeholder="****"/></div>
{error&&<p style={{margin:0,fontSize:13,color:"#dc2626",background:"#fef2f2",padding:"7px 10px",borderRadius:7}}>{error}</p>}
<button onClick={go} style={{padding:"12px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:10,fontSize:15,fontWeight:700,cursor:"pointer",marginTop:2}}>Giris Yap</button>
</div></div></div>);
}

function UserMgr(props){
var users=props.users,onSave=props.onSave;
var _e=useState(null),editId=_e[0],setEditId=_e[1];
var _f=useState({username:"",password:"",displayName:"",role:"team"}),form=_f[0],setForm=_f[1];
var _s=useState({}),showPw=_s[0],setShowPw=_s[1];
var startEdit=function(u){setEditId(u.id);setForm({username:u.username,password:u.password,displayName:u.displayName,role:u.role});};
var saveUser=function(){if(!form.username.trim()||!form.password.trim()||!form.displayName.trim())return;var nu;if(editId==="new"){nu=users.concat([Object.assign({},form,{id:"u"+Date.now()})]);}else{nu=users.map(function(u){return u.id===editId?Object.assign({},u,form):u;});}onSave(nu);setEditId(null);};
var rl={team:"Takim",manager:"Yonetici",admin:"Admin"};var rc={team:"#3b82f6",manager:"#f59e0b",admin:"#dc2626"};
return(<div>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}><h2 style={{margin:0,fontSize:18,fontWeight:800}}>Kullanici Yonetimi</h2><button onClick={function(){setEditId("new");setForm({username:"",password:"",displayName:"",role:"team"});}} style={{padding:"8px 16px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:8,fontSize:13,fontWeight:600,cursor:"pointer"}}>+ Yeni</button></div>
{editId&&(<div style={{border:"2px solid #3b82f6",borderRadius:10,padding:16,background:"#eff6ff",marginBottom:16}}>
<div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr",gap:10,marginBottom:12}}>
<div><Lbl>Ad</Lbl><input value={form.displayName} onChange={function(e){setForm(Object.assign({},form,{displayName:e.target.value}));}} style={INP}/></div>
<div><Lbl>Username</Lbl><input value={form.username} onChange={function(e){setForm(Object.assign({},form,{username:e.target.value.toLowerCase().replace(/\s/g,"")}));}} style={INP}/></div>
<div><Lbl>Sifre</Lbl><input value={form.password} onChange={function(e){setForm(Object.assign({},form,{password:e.target.value}));}} style={INP}/></div>
<div><Lbl>Rol</Lbl><select value={form.role} onChange={function(e){setForm(Object.assign({},form,{role:e.target.value}));}} style={Object.assign({},INP,{cursor:"pointer"})}><option value="team">Takim</option><option value="manager">Yonetici</option><option value="admin">Admin</option></select></div>
</div>
<div style={{display:"flex",gap:8,justifyContent:"flex-end"}}><button onClick={function(){setEditId(null);}} style={{padding:"7px 14px",background:"#fff",color:"#64748b",border:"1px solid #d1d5db",borderRadius:7,fontSize:13,cursor:"pointer"}}>Iptal</button><button onClick={saveUser} style={{padding:"7px 14px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:7,fontSize:13,fontWeight:600,cursor:"pointer"}}>Kaydet</button></div>
</div>)}
<div style={{display:"flex",flexDirection:"column",gap:6}}>{users.map(function(u){var c=rc[u.role]||"#64748b";return(<div key={u.id} style={{border:"1px solid #e2e8f0",borderRadius:10,padding:"12px 16px",background:"#fff",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
<div style={{display:"flex",alignItems:"center",gap:12}}><div style={{width:38,height:38,borderRadius:10,background:c+"18",display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800,fontSize:16,color:c}}>{u.displayName[0]}</div><div><div style={{fontWeight:600,fontSize:14}}>{u.displayName}</div><div style={{fontSize:12,color:"#64748b"}}>@{u.username} | <span style={{cursor:"pointer",color:"#3b82f6"}} onClick={function(){setShowPw(Object.assign({},showPw,{[u.id]:!showPw[u.id]}));}}>{showPw[u.id]?u.password:"****"}</span></div></div></div>
<div style={{display:"flex",gap:6}}><span style={{fontSize:11,fontWeight:600,padding:"3px 10px",borderRadius:14,background:c+"18",color:c}}>{rl[u.role]}</span><button onClick={function(){startEdit(u);}} style={{padding:"5px 10px",background:"#f1f5f9",color:"#475569",border:"none",borderRadius:6,fontSize:12,cursor:"pointer"}}>Duzenle</button><button onClick={function(){if(users.length>1)onSave(users.filter(function(x){return x.id!==u.id;}));}} style={{padding:"5px 10px",background:"#fee2e2",color:"#dc2626",border:"none",borderRadius:6,fontSize:12,cursor:"pointer"}}>Sil</button></div>
</div>);})}</div>
</div>);
}

function PermPanel(props){
var perms=props.perms,teamNames=props.teamNames,savePerms=props.savePerms;
var PL=[{id:"tasks",label:"Gorevler"},{id:"workforce",label:"Kadro"},{id:"remote",label:"Evden Calisma"},{id:"editOthers",label:"Baskalari"},{id:"createWeek",label:"Yeni Hafta"},{id:"lockWeek",label:"Kilitle"},{id:"exportExcel",label:"Excel"}];
var toggle=function(p,k){var np=Object.assign({},perms);np[p]=Object.assign({},np[p]||{});np[p][k]=!(np[p]||{})[k];savePerms(np);};
return(<div>
<h2 style={{margin:"0 0 16px",fontSize:18,fontWeight:800}}>Yetki Yonetimi</h2>
<div style={{display:"flex",flexDirection:"column",gap:12}}>{teamNames.map(function(person,pi){var pp=perms[person]||{};return(<div key={person} style={{border:"1px solid #e2e8f0",borderRadius:12,background:"#fff",padding:"14px 18px"}}>
<div style={{display:"flex",alignItems:"center",gap:10,marginBottom:10}}><div style={{width:34,height:34,borderRadius:8,background:TCC[pi%TCC.length]+"18",display:"flex",alignItems:"center",justifyContent:"center",fontWeight:800,fontSize:15,color:TCC[pi%TCC.length]}}>{person[0]}</div><span style={{fontWeight:700,fontSize:15}}>{person}</span></div>
<div style={{display:"flex",flexWrap:"wrap",gap:6}}>{PL.map(function(perm){var on=pp[perm.id]!==false;return(<button key={perm.id} onClick={function(){toggle(person,perm.id);}} style={{padding:"6px 12px",borderRadius:8,cursor:"pointer",border:on?"2px solid #3b82f6":"1px solid #e2e8f0",background:on?"#eff6ff":"#fafafa",fontSize:12,fontWeight:600,color:on?"#1e40af":"#94a3b8"}}>{perm.label}</button>);})}</div>
</div>);})}</div>
</div>);
}

var TABS=[{id:"tasks",label:"Gorevler & Projeler"},{id:"workforce",label:"Kadro Durumu"},{id:"education",label:"Egitim Tablosu"},{id:"remote",label:"Evden Calisma"}];
var DASH={id:"dashboard",label:"Dashboard"};

export default function App(){
function getInitial(){
try{
var u=defUsers();var pm={};var st={siteLink:"",managerEmails:"",preAdminUser:""};
try{var r=sGet(UK);if(r&&r.value)u=JSON.parse(r.value);}catch(e){}
try{var r2=sGet(PK);if(r2&&r2.value)pm=JSON.parse(r2.value);}catch(e){}
try{var r2b=sGet(SK);if(r2b&&r2b.value)st=JSON.parse(r2b.value);}catch(e){}
var idx=[];try{var r3=sGet(IK);if(r3&&r3.value)idx=JSON.parse(r3.value);}catch(e){}
if(!idx||idx.length===0){
var tn=teamOf(u);var samples=buildSamples(tn);idx=[];
for(var si=0;si<samples.length;si++){var sw=samples[si];idx.push({id:sw.id,label:sw.label,locked:sw.locked,ts:sw.ts});sSet(wK(sw.id),JSON.stringify(sw.data));}
sSet(IK,JSON.stringify(idx));
pm=defPerms(tn);sSet(PK,JSON.stringify(pm));
sSet(UK,JSON.stringify(u));
st={siteLink:"https://hr-pano.enerjisa.com",managerEmails:"yonetici@enerjisa.com",preAdminUser:"ibrahim"};sSet(SK,JSON.stringify(st));
}
idx.sort(function(a,b){return(b.ts||"").localeCompare(a.ts||"");});
var cur=idx.find(function(w){return!w.locked;})||idx[0];
var d={tasks:{},workforce:emptyWf(),education:emptyEdu(),remote:{},ready:{},lastUpdated:{}};
var wid=null;
if(cur){wid=cur.id;try{var r4=sGet(wK(cur.id));if(r4&&r4.value){d=fixWf(JSON.parse(r4.value));}}catch(e){}}
return{users:u,perms:pm,settings:st,weeks:idx,aWk:wid,data:d};
}catch(err){
console.error("Init error:",err);
return{users:defUsers(),perms:{},settings:{siteLink:"",managerEmails:"",preAdminUser:""},weeks:[],aWk:null,data:{tasks:{},workforce:emptyWf(),education:emptyEdu(),remote:{},ready:{},lastUpdated:{}}};
}
}

export default function App(){
var _initRef=useRef(null);
if(!_initRef.current)_initRef.current=getInitial();
var G=_initRef.current;

var _users=useState(G.users),users=_users[0],setUsers=_users[1];
var _cu=useState(null),currentUser=_cu[0],setCurrentUser=_cu[1];
var _wks=useState(G.weeks),weeks=_wks[0],setWeeks=_wks[1];
var _aw=useState(G.aWk),aWk=_aw[0],setAWk=_aw[1];
var _dt=useState(G.data),data=_dt[0],setData=_dt[1];
var _pm=useState(G.perms),perms=_pm[0],setPerms=_pm[1];
var _tb=useState("tasks"),tab=_tb[0],setTab=_tb[1];
var _sv=useState(false),saving=_sv[0],setSaving=_sv[1];
var _ls2=useState(null),lastSaved=_ls2[0],setLastSaved=_ls2[1];
var _dr=useState(false),dirty=_dr[0],setDirty=_dr[1];
var _sh=useState(false),showHist=_sh[0],setShowHist=_sh[1];
var _sn=useState(false),showNew=_sn[0],setShowNew=_sn[1];
var _op=useState(null),openPerson=_op[0],setOpenPerson=_op[1];
var _st2=useState(G.settings),settings=_st2[0],setSettings=_st2[1];
var _mm=useState(false),showMailModal=_mm[0],setShowMailModal=_mm[1];
var _cp=useState(""),copied=_cp[0],setCopied=_cp[1];
var _tr=useState([]),trendData=_tr[0],setTrendData=_tr[1];
var savedRef=useRef(null);

function fixWf(p){if(!p.workforce||!p.workforce.prevYear)p.workforce=emptyWf();if(!p.education||!Array.isArray(p.education))p.education=emptyEdu();if(!p.ready)p.ready={};if(!p.lastUpdated)p.lastUpdated={};return p;}

function autoCalcRow(row){
var pe=Number(row.prevEnd)||0;var en=Number(row.entries)||0;var ex=Number(row.exits)||0;var tr=Number(row.transfers)||0;
if(pe||en||ex||tr){row.current=String(pe+en-ex+tr);row.openPos=row.openPos||"";}
return row;
}

var loadWk=function(id){if(dirty&&!window.confirm("Kaydedilmemis degisiklikler var!"))return;setAWk(id);setShowHist(false);setDirty(false);var r=sGet(wK(id));if(r&&r.value){var p=fixWf(JSON.parse(r.value));setData(p);savedRef.current=JSON.stringify(p);}};

useEffect(function(){if(!currentUser||!aWk)return;var iv=setInterval(function(){if(dirty)return;var r=sGet(wK(aWk));if(r&&r.value){var p=fixWf(JSON.parse(r.value));setData(p);savedRef.current=JSON.stringify(p);}},12000);return function(){clearInterval(iv);};},[currentUser,aWk,dirty]);

useEffect(function(){
if(!currentUser||tab!=="dashboard"||weeks.length<2)return;
var sorted=weeks.slice().sort(function(a,b){return(a.ts||"").localeCompare(b.ts||"");});
var last4=sorted.slice(-4);
var td=[];
for(var wi=0;wi<last4.length;wi++){
var w=last4[wi];
try{var r=sGet(wK(w.id));
if(r&&r.value){var wd=JSON.parse(r.value);var wwf=wd.workforce||{};var cy=wwf.currentYear||{};var wk=wwf.weekly||{};
var shortLabel=w.label?w.label.substring(0,11):"H"+(wi+1);
td.push({name:shortLabel,
Calisan:(Number((cy.by||{}).current)||0)+(Number((cy.my||{}).current)||0),
AcikKadro:(Number((cy.by||{}).openPos)||0)+(Number((cy.my||{}).openPos)||0),
HGiris:(Number((wk.by||{}).weekEntries)||0)+(Number((wk.my||{}).weekEntries)||0),
HCikis:(Number((wk.by||{}).weekExits)||0)+(Number((wk.my||{}).weekExits)||0)
});}}catch(e){}}
setTrendData(td);
},[currentUser,tab,weeks]);

var update=useCallback(function(nd){
if(userName&&nd.lastUpdated){nd.lastUpdated=Object.assign({},nd.lastUpdated);nd.lastUpdated[userName]=new Date().toISOString();}
setData(nd);setDirty(true);
},[userName]);
var persistSave=function(){if(!data||!aWk)return;setSaving(true);sSet(wK(aWk),JSON.stringify(data));savedRef.current=JSON.stringify(data);setLastSaved(new Date());setDirty(false);setSaving(false);};
var discardChanges=function(){if(savedRef.current){setData(JSON.parse(savedRef.current));setDirty(false);}};
var saveUsersS=function(nu){setUsers(nu);sSet(UK,JSON.stringify(nu));};
var savePermsS=function(np){setPerms(np);sSet(PK,JSON.stringify(np));};
var saveSettingsS=function(ns){setSettings(ns);sSet(SK,JSON.stringify(ns));};

var teamNames=teamOf(users);
var isAdmin=currentUser&&currentUser.role==="admin";
var isMgr=currentUser&&currentUser.role==="manager";
var isTeam=currentUser&&currentUser.role==="team";
var userName=currentUser?currentUser.displayName:"";
var meta=weeks.find(function(w){return w.id===aWk;});
var isLocked=meta?meta.locked:false;
var myP=isTeam?(perms[userName]||{}):null;
var canEdit=function(s){if(isAdmin)return true;if(isMgr||isLocked)return false;return myP?myP[s]!==false:false;};
var canEditPerson=function(s,p){if(isAdmin)return true;if(isMgr||isLocked)return false;if(!myP||myP[s]===false)return false;if(p===userName)return true;return myP.editOthers===true;};
var isPreAdmin=currentUser&&settings.preAdminUser===currentUser.username;
var readyMap=data&&data.ready?data.ready:{};
var allReady=teamNames.length>0&&teamNames.every(function(t2){return readyMap[t2]===true;});
var toggleReady=function(person){
var nr=Object.assign({},readyMap);nr[person]=!nr[person];
var nd=Object.assign({},data,{ready:nr});
setData(nd);sSet(wK(aWk),JSON.stringify(nd));
savedRef.current=JSON.stringify(nd);setLastSaved(new Date());setDirty(false);
};
var sendMail=function(){setShowMailModal(true);setCopied("");};
var getMailSubject=function(){return "HR Haftalik Rapor - "+(meta?meta.label:"");};
var getMailBody=function(){
var link=settings.siteLink||window.location.href;
var readyList=teamNames.map(function(t2){return "  "+t2+": "+(readyMap[t2]?"Tamam":"Bekliyor");}).join("\n");
return "Merhaba,\n\nHaftalik HR raporu hazirdir.\n\nDurum:\n"+readyList+"\n\nPano Linki: "+link+"\n\nExcel dosyasi ekte yer almaktadir.\n\nIyi calismalar.";
};
var copyToClipboard=function(text,label){
setCopied(label);setTimeout(function(){setCopied("");},3000);
};
var selectAll=function(e){e.target.select();};

var createWeek=function(){var m=getMon(new Date());var nid=mId(m);if(weeks.some(function(w){return w.id===nid&&!w.locked;})){setShowNew(false);return;}var ui=weeks.map(function(w){return Object.assign({},w,{locked:true});});
var ct={};var er={};
teamNames.forEach(function(t2){
ct[t2]=(data&&data.tasks&&data.tasks[t2]?data.tasks[t2]:[]).filter(function(x){return x.status!=="Tamamlandi";}).map(function(x){return Object.assign({},x,{desc:"",id:"t"+Date.now()+Math.random().toString(36).slice(2,5)});});
er[t2]=data&&data.remote&&data.remote[t2]?JSON.parse(JSON.stringify(data.remote[t2])):[];
});
var prevWf=data&&data.workforce?JSON.parse(JSON.stringify(data.workforce)):emptyWf();
prevWf.starters=[];
prevWf.weekly={by:{prevFriOpen:"",weekEntries:"",weekExits:"",monEntries:""},my:{prevFriOpen:"",weekEntries:"",weekExits:"",monEntries:""},engelli:{prevFriOpen:"",weekEntries:"",weekExits:"",monEntries:""}};
var prevEdu=data&&data.education?JSON.parse(JSON.stringify(data.education)):emptyEdu();
prevEdu.forEach(function(e){e.lastWeek=e.thisWeekTotal||"";e.thisWeekTotal="";e.mon="";e.tue="";e.wed="";e.thu="";e.fri="";});
var c={tasks:ct,workforce:prevWf,education:prevEdu,remote:er,ready:{}};
ui.unshift({id:nid,label:mLbl(m),locked:false,ts:m.toISOString()});sSet(wK(nid),JSON.stringify(c));sSet(IK,JSON.stringify(ui));setWeeks(ui);setAWk(nid);setData(c);savedRef.current=JSON.stringify(c);setDirty(false);setShowNew(false);};
var lockWeek=function(){if(dirty)persistSave();var ui=weeks.map(function(w){return w.id===aWk?Object.assign({},w,{locked:true}):w;});sSet(IK,JSON.stringify(ui));setWeeks(ui);};

var exportXl=function(){if(!data)return;var wb=XLSX.utils.book_new();
var a=[];teamNames.forEach(function(t2){(data.tasks&&data.tasks[t2]?data.tasks[t2]:[]).forEach(function(x){a.push({Kisi:t2,Gorev:x.name,Durum:x.status,Onem:x.importance,Baslangic:x.startDate,Bitis:x.endDate,Destek:x.needsHelp?"Evet":"Hayir",Aciklama:x.desc});});});
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(a.length?a:[{}]),"Gorevler");
var wf=data.workforce||emptyWf();
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet([{Yaka:"BY",...wf.prevYear.by},{Yaka:"MY",...wf.prevYear.my}]),"Kadro Onceki Yil");
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet([{Yaka:"BY",...wf.currentYear.by},{Yaka:"MY",...wf.currentYear.my}]),"Kadro Mevcut Yil");
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet([{Yaka:"BY",...wf.weekly.by},{Yaka:"MY",...wf.weekly.my},{Yaka:"Engelli",...wf.weekly.engelli}]),"Haftalik Kadro");
var st=(wf.starters||[]).map(function(s){return{AdSoyad:s.name,Mudurluk:s.dept,Pozisyon:s.pos,Yaka:s.collar,IKMuduru:s.metHR,SorumluIK:s.responsible,Surec:s.process};});
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(st.length?st:[{}]),"Ise Baslayanlar");
var op=(wf.openPositions||[]).map(function(o){return{Mudurluk:o.dept,Pozisyon:o.pos,Yaka:o.collar,Surec:o.process,BosKadro:o.openCount,GenelToplam:o.totalCount};});
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(op.length?op:[{}]),"MY Acik Kadro");
var edu=(data.education||[]).map(function(e){return{Egitim:e.name,Saat:e.hours,Yer:e.location,YilIciAlan:e.yearTotal,Kalan:e.remaining,GecenHafta:e.lastWeek,BuHaftaPlan:e.thisWeekTotal,Pzt:e.mon,Sal:e.tue,Car:e.wed,Per:e.thu,Cum:e.fri};});
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(edu.length?edu:[{}]),"Egitim Tablosu");
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(teamNames.map(function(t2){var row={Kisi:t2};DAYSL.forEach(function(d){row[d]=(data.remote&&data.remote[t2]?data.remote[t2]:[]).includes(d)?"Evden":"Ofis";});return row;})),"Evden Calisma");
XLSX.writeFile(wb,"HR_"+(meta?meta.label:"").replace(/[\s-]/g,"_")+".xlsx");
};

if(!currentUser){return <LoginScreen users={users} onLogin={function(u){setCurrentUser(u);}}/>;}
var allTabs=isAdmin?[{id:"users",label:"Kullanicilar"},{id:"perms",label:"Yetkiler"},{id:"settings",label:"Ayarlar"},DASH].concat(TABS):isMgr?[DASH].concat(TABS):TABS;
var activeTab=(tab==="users"||tab==="perms"||tab==="settings")&&isAdmin?tab:tab==="dashboard"&&(isAdmin||isMgr)?tab:allTabs.find(function(t2){return t2.id===tab;})?tab:(isAdmin||isMgr?"dashboard":"tasks");
var showExport=isAdmin||isMgr||(myP&&myP.exportExcel===true);
var showCreateW=isAdmin||(isTeam&&myP&&myP.createWeek===true);
var showLockW=isAdmin||(isTeam&&myP&&myP.lockWeek===true);
var wf=data.workforce||emptyWf();
var wfRo=!canEdit("workforce");

var prevYearCols=[{key:"prevEnd",label:"Onceki Yil Sonu"},{key:"exits",label:"Isten Cikis"},{key:"entries",label:"Ise Giris"},{key:"transfers",label:"Transfer"},{key:"current",label:"Mevcut Toplam"},{key:"openPos",label:"Acik Kadro"}];
var curYearCols=[{key:"prevEnd",label:"Onceki Yil Sonu"},{key:"entries",label:"Ise Giris"},{key:"exits",label:"Isten Cikis"},{key:"transfers",label:"Transfer"},{key:"current",label:"Mevcut Toplam"},{key:"openPos",label:"Acik Kadro"}];
var weeklyCols=[{key:"prevFriOpen",label:"Onceki Cuma Acik Kadro"},{key:"weekEntries",label:"Bu Hafta Ise Giris"},{key:"weekExits",label:"Bu Hafta Isten Cikis"},{key:"monEntries",label:"Pazartesi Ise Giris"}];
var byMyRows=[{key:"by",label:"BY (Beyaz Yaka)"},{key:"my",label:"MY (Mavi Yaka)"}];
var weeklyRows=[{key:"by",label:"BY"},{key:"my",label:"MY"},{key:"engelli",label:"Engelli"}];

var makeWfUpd=function(section){return function(rowKey,colKey,val){var nwf=JSON.parse(JSON.stringify(wf));if(!nwf[section])nwf[section]={};if(!nwf[section][rowKey])nwf[section][rowKey]={};nwf[section][rowKey][colKey]=val;
if(section==="prevYear"||section==="currentYear"){nwf[section][rowKey]=autoCalcRow(nwf[section][rowKey]);}
update(Object.assign({},data,{workforce:nwf}));};};

var tabContent=null;
if(activeTab==="users"){tabContent=<UserMgr users={users} onSave={saveUsersS}/>;}
else if(activeTab==="perms"){tabContent=<PermPanel perms={perms} teamNames={teamNames} savePerms={savePermsS}/>;}
else if(activeTab==="settings"){
var _sf=settings;
tabContent=(<div>
<h2 style={{margin:"0 0 20px",fontSize:18,fontWeight:800}}>Ayarlar</h2>
<div style={{display:"flex",flexDirection:"column",gap:16,maxWidth:600}}>
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:12,padding:"18px 20px"}}>
<Lbl>Pano Site Linki</Lbl>
<p style={{fontSize:11,color:"#94a3b8",margin:"0 0 6px"}}>Mail iceriginde gonderilecek link</p>
<input value={_sf.siteLink||""} onChange={function(e){saveSettingsS(Object.assign({},_sf,{siteLink:e.target.value}));}} style={INP} placeholder="https://..."/>
</div>
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:12,padding:"18px 20px"}}>
<Lbl>Yonetici Mail Adresleri</Lbl>
<p style={{fontSize:11,color:"#94a3b8",margin:"0 0 6px"}}>Virgul ile ayirarak birden fazla adres girebilirsiniz</p>
<input value={_sf.managerEmails||""} onChange={function(e){saveSettingsS(Object.assign({},_sf,{managerEmails:e.target.value}));}} style={INP} placeholder="yonetici1@enerjisa.com, yonetici2@enerjisa.com"/>
</div>
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:12,padding:"18px 20px"}}>
<Lbl>Pre-Admin Kullanici</Lbl>
<p style={{fontSize:11,color:"#94a3b8",margin:"0 0 6px"}}>Hazirlik durumunu takip edecek ve mail atacak kisi</p>
<select value={_sf.preAdminUser||""} onChange={function(e){saveSettingsS(Object.assign({},_sf,{preAdminUser:e.target.value}));}} style={Object.assign({},INP,{cursor:"pointer"})}>
<option value="">Secilmedi</option>
{users.filter(function(u){return u.role==="team";}).map(function(u){return <option key={u.id} value={u.username}>{u.displayName} (@{u.username})</option>;})}
</select>
</div>
</div>
</div>);
}
else if(activeTab==="tasks"){
var myReady=readyMap[userName]===true;
var readyCount=teamNames.filter(function(t2){return readyMap[t2]===true;}).length;
tabContent=(<div>
{isTeam&&!isLocked&&(<div style={{background:myReady?"#f0fdf4":"#fffbeb",border:"2px solid "+(myReady?"#16a34a":"#f59e0b"),borderRadius:12,padding:"16px 20px",marginBottom:18,display:"flex",justifyContent:"space-between",alignItems:"center"}}>
<div style={{display:"flex",alignItems:"center",gap:12}}>
<div style={{width:44,height:44,borderRadius:12,background:myReady?"#16a34a":"#f59e0b",display:"flex",alignItems:"center",justifyContent:"center",fontSize:22,color:"#fff"}}>{myReady?"✓":"?"}</div>
<div><div style={{fontWeight:700,fontSize:15,color:myReady?"#16a34a":"#92400e"}}>{myReady?"Veri girisiniz tamamlandi":"Veri girisinizi tamamladiniz mi?"}</div>
<div style={{fontSize:12,color:"#64748b",marginTop:2}}>{myReady?"Durumunuzu geri alabilirsiniz":"Tamamladiginizda butona tiklayin"}</div></div>
</div>
<button onClick={function(){toggleReady(userName);}} style={{padding:"10px 24px",background:myReady?"#fff":"#16a34a",color:myReady?"#16a34a":"#fff",border:myReady?"2px solid #16a34a":"none",borderRadius:10,fontSize:14,fontWeight:700,cursor:"pointer",whiteSpace:"nowrap"}}>{myReady?"Geri Al":"Hazirim ✓"}</button>
</div>)}
{(isPreAdmin||isAdmin)&&!isLocked&&(<div style={{background:"#f8fafc",border:"1px solid #e2e8f0",borderRadius:12,padding:"14px 20px",marginBottom:18}}>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
<div style={{display:"flex",alignItems:"center",gap:8}}><span style={{fontWeight:700,fontSize:14}}>Hazirlik Durumu</span><span style={{fontSize:12,fontWeight:700,padding:"3px 10px",borderRadius:14,background:allReady?"#dcfce7":"#fef3c7",color:allReady?"#16a34a":"#92400e"}}>{readyCount}/{teamNames.length}</span></div>
{allReady&&<button onClick={sendMail} style={{padding:"8px 20px",background:"#7c3aed",color:"#fff",border:"none",borderRadius:8,fontSize:13,fontWeight:700,cursor:"pointer"}}>Mail Gonder + Excel Indir</button>}
</div>
<div style={{display:"flex",gap:8,flexWrap:"wrap"}}>{teamNames.map(function(t2){var r=readyMap[t2]===true;return <div key={t2} style={{display:"flex",alignItems:"center",gap:6,padding:"6px 12px",background:r?"#dcfce7":"#fff",border:"1px solid "+(r?"#16a34a":"#e2e8f0"),borderRadius:8}}><span style={{width:20,height:20,borderRadius:"50%",background:r?"#16a34a":"#e2e8f0",display:"flex",alignItems:"center",justifyContent:"center",fontSize:11,color:"#fff",fontWeight:700}}>{r?"✓":""}</span><span style={{fontSize:13,fontWeight:600,color:r?"#16a34a":"#64748b"}}>{t2}</span></div>;})}</div>
</div>)}
<div style={{display:"flex",flexDirection:"column",gap:18}}>{teamNames.map(function(p,pi){return <PersonCard key={p} person={p} pi={pi} data={data} onUpdate={update} userName={userName} isAdmin={isAdmin} isLocked={isLocked} canEditThis={canEditPerson("tasks",p)} openPerson={openPerson} setOpenPerson={setOpenPerson} isReady={readyMap[p]===true} showReady={isPreAdmin||isAdmin||isMgr}/>;})}</div></div>);
}else if(activeTab==="workforce"){
tabContent=(<div>
<KadroGrid title="Genel Kadro Tablosu - Onceki Yil" cols={prevYearCols} rowDefs={byMyRows} vals={wf.prevYear} onChange={makeWfUpd("prevYear")} readOnly={wfRo}/>
<KadroGrid title="Genel Kadro Tablosu - Mevcut Yil" cols={curYearCols} rowDefs={byMyRows} vals={wf.currentYear} onChange={makeWfUpd("currentYear")} readOnly={wfRo}/>
<KadroGrid title="Haftalik Kadro Tablosu" cols={weeklyCols} rowDefs={weeklyRows} vals={wf.weekly} onChange={makeWfUpd("weekly")} readOnly={wfRo}/>

<div style={{marginBottom:24}}>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
<h3 style={{fontSize:15,fontWeight:700,color:"#0f172a",margin:0}}>Bu Hafta Ise Baslayanlar</h3>
{!wfRo&&<button onClick={function(){var nwf=JSON.parse(JSON.stringify(wf));nwf.starters=(nwf.starters||[]).concat([{id:"st"+Date.now(),name:"",dept:"",pos:"",collar:"BY",metHR:"",responsible:"",process:""}]);update(Object.assign({},data,{workforce:nwf}));}} style={{padding:"6px 14px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>+ Ekle</button>}
</div>
{(!wf.starters||wf.starters.length===0)?<div style={{textAlign:"center",padding:"30px",color:"#94a3b8",background:"#fff",border:"1px dashed #e2e8f0",borderRadius:12}}>Bu hafta ise baslayan yok</div>:
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:10,overflow:"auto"}}>
<table style={{width:"100%",borderCollapse:"collapse",minWidth:700}}>
<thead><tr><th style={Object.assign({},TH,{textAlign:"left"})}>Ad Soyad</th><th style={TH}>Mudurluk</th><th style={TH}>Pozisyon</th><th style={TH}>Yaka</th><th style={TH}>IK Muduru Tanisti mi</th><th style={TH}>Sorumlu IK</th><th style={TH}>Surec</th>{!wfRo&&<th style={TH}></th>}</tr></thead>
<tbody>{(wf.starters||[]).map(function(s,i){
var fields=["name","dept","pos","collar","metHR","responsible","process"];
return(<tr key={s.id}>{wfRo?fields.map(function(f){var longF=f==="name"||f==="dept"||f==="pos";return <td key={f} style={longF?TDL:TD}>{longF?<CellTip text={s[f]||"-"} align="left"/>:(s[f]||"-")}</td>;}):fields.map(function(f){return <td key={f} style={TD}><input value={s[f]||""} onChange={function(e){var nwf=JSON.parse(JSON.stringify(wf));nwf.starters[i]=Object.assign({},nwf.starters[i]);nwf.starters[i][f]=e.target.value;update(Object.assign({},data,{workforce:nwf}));}} style={f==="name"?Object.assign({},TI,{textAlign:"left"}):TI}/></td>;})}{!wfRo&&<td style={TD}><button onClick={function(){var nwf=JSON.parse(JSON.stringify(wf));nwf.starters.splice(i,1);update(Object.assign({},data,{workforce:nwf}));}} style={{background:"#fee2e2",color:"#dc2626",border:"none",borderRadius:5,padding:"3px 8px",fontSize:11,cursor:"pointer"}}>X</button></td>}</tr>);
})}</tbody></table></div>}
</div>

<div>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10}}>
<h3 style={{fontSize:15,fontWeight:700,color:"#0f172a",margin:0}}>MY Acik Kadro ve Ise Alim Tablosu</h3>
{!wfRo&&<button onClick={function(){var nwf=JSON.parse(JSON.stringify(wf));nwf.openPositions=(nwf.openPositions||[]).concat([{id:"op"+Date.now(),dept:"",pos:"",collar:"MY",process:"",openCount:"",totalCount:""}]);update(Object.assign({},data,{workforce:nwf}));}} style={{padding:"6px 14px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>+ Ekle</button>}
</div>
{(!wf.openPositions||wf.openPositions.length===0)?<div style={{textAlign:"center",padding:"30px",color:"#94a3b8",background:"#fff",border:"1px dashed #e2e8f0",borderRadius:12}}>Acik kadro kaydi yok</div>:
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:10,overflow:"auto"}}>
<table style={{width:"100%",borderCollapse:"collapse",minWidth:600}}>
<thead><tr><th style={Object.assign({},TH,{textAlign:"left"})}>Mudurluk</th><th style={TH}>Pozisyon Adi</th><th style={TH}>Yaka</th><th style={TH}>Surec</th><th style={TH}>Bos Kadro</th><th style={TH}>Genel Toplam</th>{!wfRo&&<th style={TH}></th>}</tr></thead>
<tbody>
{(wf.openPositions||[]).map(function(o,i){
var fields=["dept","pos","collar","process","openCount","totalCount"];
return(<tr key={o.id}>{wfRo?fields.map(function(f){var longF=f==="dept"||f==="pos";return <td key={f} style={longF?TDL:TD}>{longF?<CellTip text={o[f]||"-"} align="left"/>:(o[f]||"-")}</td>;}):fields.map(function(f){return <td key={f} style={TD}><input value={o[f]||""} onChange={function(e){var nwf=JSON.parse(JSON.stringify(wf));nwf.openPositions[i]=Object.assign({},nwf.openPositions[i]);nwf.openPositions[i][f]=e.target.value;update(Object.assign({},data,{workforce:nwf}));}} style={f==="dept"?Object.assign({},TI,{textAlign:"left"}):TI}/></td>;})}{!wfRo&&<td style={TD}><button onClick={function(){var nwf=JSON.parse(JSON.stringify(wf));nwf.openPositions.splice(i,1);update(Object.assign({},data,{workforce:nwf}));}} style={{background:"#fee2e2",color:"#dc2626",border:"none",borderRadius:5,padding:"3px 8px",fontSize:11,cursor:"pointer"}}>X</button></td>}</tr>);
})}
<tr><td style={Object.assign({},TR,{textAlign:"left"})} colSpan={4}>Genel Toplam</td><td style={TR}>{(wf.openPositions||[]).reduce(function(s,o){return s+(Number(o.openCount)||0);},0)||"-"}</td><td style={TR}>{(wf.openPositions||[]).reduce(function(s,o){return s+(Number(o.totalCount)||0);},0)||"-"}</td>{!wfRo&&<td style={TR}></td>}</tr>
</tbody></table></div>}
</div>
</div>);
}else if(activeTab==="education"){
var eduData=data.education||emptyEdu();
var eduRo=!canEdit("workforce");
var eduCols=[{key:"yearTotal",label:"Yil Ici Egitim Alan"},{key:"remaining",label:"Kalan"},{key:"lastWeek",label:"Gecen Hafta"},{key:"thisWeekTotal",label:"Bu Hafta Plan"},{key:"mon",label:"Pzt"},{key:"tue",label:"Sal"},{key:"wed",label:"Car"},{key:"thu",label:"Per"},{key:"fri",label:"Cum"}];
var eduUpdate=function(idx,field,val){var ne=JSON.parse(JSON.stringify(eduData));ne[idx]=Object.assign({},ne[idx]);ne[idx][field]=val;update(Object.assign({},data,{education:ne}));};
var addEduRow=function(){var ne=JSON.parse(JSON.stringify(eduData));ne.push({id:"e"+Date.now(),name:"",hours:"",location:"",yearTotal:"",remaining:"",lastWeek:"",thisWeekTotal:"",mon:"",tue:"",wed:"",thu:"",fri:""});update(Object.assign({},data,{education:ne}));};
var delEduRow=function(idx){var ne=JSON.parse(JSON.stringify(eduData));ne.splice(idx,1);update(Object.assign({},data,{education:ne}));};
tabContent=(<div>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:16}}>
<h2 style={{margin:0,fontSize:18,fontWeight:700}}>Egitim Tablosu</h2>
{!eduRo&&<button onClick={addEduRow} style={{padding:"6px 14px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>+ Egitim Ekle</button>}
</div>
{eduData.length===0?<div style={{textAlign:"center",padding:"30px",color:"#94a3b8",background:"#fff",border:"1px dashed #e2e8f0",borderRadius:12}}>Egitim kaydi yok</div>:
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:10,overflow:"auto"}}>
<table style={{width:"100%",borderCollapse:"collapse",minWidth:900}}>
<thead>
<tr>
<th style={Object.assign({},TH,{textAlign:"left",minWidth:140})}>Egitim</th>
<th style={Object.assign({},TH,{minWidth:100})}>Saat</th>
<th style={Object.assign({},TH,{minWidth:80})}>Yer</th>
{eduCols.map(function(c){return <th key={c.key} style={TH}>{c.label}</th>;})}
{!eduRo&&<th style={TH}></th>}
</tr>
</thead>
<tbody>
{eduData.map(function(row,i){
return(<tr key={row.id}>
{eduRo?(<React.Fragment>
<td style={TDL}><CellTip text={row.name||"-"} align="left"/></td>
<td style={TD}>{row.hours||"-"}</td>
<td style={TD}>{row.location||"-"}</td>
{eduCols.map(function(c){return <td key={c.key} style={TD}>{row[c.key]||"-"}</td>;})}
</React.Fragment>):(<React.Fragment>
<td style={TD}><input value={row.name||""} onChange={function(e){eduUpdate(i,"name",e.target.value);}} style={Object.assign({},TI,{textAlign:"left",minWidth:120})} placeholder="Egitim adi"/></td>
<td style={TD}><input value={row.hours||""} onChange={function(e){eduUpdate(i,"hours",e.target.value);}} style={Object.assign({},TI,{minWidth:80})} placeholder="08:30-17:30"/></td>
<td style={TD}><input value={row.location||""} onChange={function(e){eduUpdate(i,"location",e.target.value);}} style={Object.assign({},TI,{minWidth:60})} placeholder="Yer"/></td>
{eduCols.map(function(c){return <td key={c.key} style={TD}><input value={row[c.key]||""} onChange={function(e){eduUpdate(i,c.key,e.target.value);}} style={TI} placeholder="0"/></td>;})}
<td style={TD}><button onClick={function(){delEduRow(i);}} style={{background:"#fee2e2",color:"#dc2626",border:"none",borderRadius:5,padding:"3px 8px",fontSize:11,cursor:"pointer"}}>X</button></td>
</React.Fragment>)}
</tr>);
})}
</tbody>
</table>
</div>}
</div>);
}else if(activeTab==="dashboard"){
var cardS={background:"#fff",border:"1px solid #e2e8f0",borderRadius:12,padding:"18px 20px",boxShadow:"0 1px 3px rgba(0,0,0,0.04)"};
var cardTitle={fontSize:14,fontWeight:700,color:"#0f172a",margin:"0 0 14px",display:"flex",alignItems:"center",gap:6};

// Kadro Ozet
var byC=Number(wf.currentYear&&wf.currentYear.by&&wf.currentYear.by.current)||0;
var myC=Number(wf.currentYear&&wf.currentYear.my&&wf.currentYear.my.current)||0;
var byO=Number(wf.currentYear&&wf.currentYear.by&&wf.currentYear.by.openPos)||0;
var myO=Number(wf.currentYear&&wf.currentYear.my&&wf.currentYear.my.openPos)||0;
var byEn=Number(wf.currentYear&&wf.currentYear.by&&wf.currentYear.by.entries)||0;
var myEn=Number(wf.currentYear&&wf.currentYear.my&&wf.currentYear.my.entries)||0;
var byEx=Number(wf.currentYear&&wf.currentYear.by&&wf.currentYear.by.exits)||0;
var myEx=Number(wf.currentYear&&wf.currentYear.my&&wf.currentYear.my.exits)||0;
var kadroBar=[{name:"BY",Mevcut:byC,Acik:byO},{name:"MY",Mevcut:myC,Acik:myO}];
var girisBar=[{name:"BY",Giris:byEn,Cikis:byEx},{name:"MY",Giris:myEn,Cikis:myEx}];

// Gorev Durum
var sCounts={};STS.forEach(function(s){sCounts[s]=0;});
teamNames.forEach(function(t2){(data.tasks&&data.tasks[t2]?data.tasks[t2]:[]).forEach(function(tk){if(sCounts[tk.status]!==undefined)sCounts[tk.status]++;});});

// Acik pozisyon dagilimi
var opData=(wf.openPositions||[]).map(function(o){return{name:(o.dept||"").substring(0,20),Bos:Number(o.openCount)||0,Toplam:Number(o.totalCount)||0};});

// Egitim ozet
var eduData2=(data.education||[]).map(function(e){return{name:(e.name||"").replace("ISG ","").substring(0,15),Alan:Number(e.yearTotal)||0,Kalan:Number(e.remaining)||0};}).filter(function(x){return x.Alan>0||x.Kalan>0;});

// Haftalik hareket
var wkEn=Number(wf.weekly&&wf.weekly.by&&wf.weekly.by.weekEntries||0)+Number(wf.weekly&&wf.weekly.my&&wf.weekly.my.weekEntries||0);
var wkEx=Number(wf.weekly&&wf.weekly.by&&wf.weekly.by.weekExits||0)+Number(wf.weekly&&wf.weekly.my&&wf.weekly.my.weekExits||0);
var totalStaff=byC+myC;
var totalOpen=byO+myO;
var totalTasks=0;var helpTasks=0;
teamNames.forEach(function(t2){var ts=data.tasks&&data.tasks[t2]?data.tasks[t2]:[];totalTasks+=ts.length;ts.forEach(function(tk){if(tk.needsHelp)helpTasks++;});});

// Last updated info
var luMap=data.lastUpdated||{};
var readyCount2=teamNames.filter(function(t2){return readyMap[t2]===true;}).length;

tabContent=(<div>
{/* Last Updated Panel */}
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:12,padding:"14px 20px",marginBottom:16,boxShadow:"0 1px 3px rgba(0,0,0,0.04)"}}>
<div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:10,flexWrap:"wrap",gap:8}}>
<span style={{fontWeight:700,fontSize:14}}>Ekip Durumu</span>
<span style={{fontSize:12,fontWeight:700,padding:"3px 10px",borderRadius:14,background:allReady?"#dcfce7":"#fef3c7",color:allReady?"#16a34a":"#92400e"}}>{readyCount2}/{teamNames.length} Hazir</span>
</div>
<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(140px,1fr))",gap:8}}>
{teamNames.map(function(t2){
var r=readyMap[t2]===true;
var lu=luMap[t2];
var luStr=lu?new Date(lu).toLocaleString("tr-TR",{day:"2-digit",month:"2-digit",hour:"2-digit",minute:"2-digit"}):"--";
return <div key={t2} style={{padding:"10px 12px",background:r?"#f0fdf4":"#fafafa",border:"1px solid "+(r?"#bbf7d0":"#e2e8f0"),borderRadius:8}}>
<div style={{display:"flex",alignItems:"center",gap:6,marginBottom:4}}>
<span style={{width:18,height:18,borderRadius:"50%",background:r?"#16a34a":"#d1d5db",display:"inline-flex",alignItems:"center",justifyContent:"center",fontSize:10,color:"#fff",fontWeight:700}}>{r?"✓":""}</span>
<span style={{fontSize:13,fontWeight:700,color:r?"#16a34a":"#475569"}}>{t2}</span>
</div>
<div style={{fontSize:10,color:"#94a3b8"}}>Son: {luStr}</div>
</div>;})}
</div>
</div>

<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(130px,1fr))",gap:12,marginBottom:20}}>
{[{label:"Toplam Calisan",val:totalStaff,color:"#3b82f6",icon:"👥"},{label:"Acik Kadro",val:totalOpen,color:"#f59e0b",icon:"📋"},{label:"Haftalik Giris/Cikis",val:wkEn+"/"+wkEx,color:"#10b981",icon:"🔄"},{label:"Toplam Gorev",val:totalTasks+(helpTasks>0?" (SOS:"+helpTasks+")":""),color:helpTasks>0?"#ef4444":"#8b5cf6",icon:"📌"}].map(function(c,ci){
return <div key={ci} style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:12,padding:"16px 18px",display:"flex",alignItems:"center",gap:12,boxShadow:"0 1px 3px rgba(0,0,0,0.04)"}}>
<div style={{width:44,height:44,borderRadius:10,background:c.color+"14",display:"flex",alignItems:"center",justifyContent:"center",fontSize:22}}>{c.icon}</div>
<div><div style={{fontSize:24,fontWeight:800,color:c.color}}>{c.val}</div><div style={{fontSize:11,color:"#64748b",fontWeight:600}}>{c.label}</div></div>
</div>;
})}
</div>

<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(320px,1fr))",gap:16,marginBottom:16}}>
<div style={cardS}>
<div style={cardTitle}>Kadro Durumu (Mevcut Yil)</div>
<ResponsiveContainer width="100%" height={220}>
<BarChart data={kadroBar}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={12}/><YAxis fontSize={11}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Bar dataKey="Mevcut" fill="#3b82f6" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/><Bar dataKey="Acik" fill="#f59e0b" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/></BarChart>
</ResponsiveContainer>
</div>
<div style={cardS}>
<div style={cardTitle}>Yillik Giris / Cikis</div>
<ResponsiveContainer width="100%" height={220}>
<BarChart data={girisBar}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={12}/><YAxis fontSize={11}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Bar dataKey="Giris" fill="#10b981" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/><Bar dataKey="Cikis" fill="#ef4444" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/></BarChart>
</ResponsiveContainer>
</div>
</div>

<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(320px,1fr))",gap:16,marginBottom:16}}>
<div style={cardS}>
<div style={cardTitle}>Evden Calisma Dagilimi</div>
<ResponsiveContainer width="100%" height={220}>
<BarChart data={DAYSL.map(function(d){return{name:d.substring(0,3),Evden:teamNames.filter(function(t2){var rem=data.remote&&data.remote[t2]?data.remote[t2]:[];return rem.includes(d);}).length,Ofis:teamNames.filter(function(t2){var rem=data.remote&&data.remote[t2]?data.remote[t2]:[];return!rem.includes(d);}).length};})}>
<CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={12}/><YAxis fontSize={11} allowDecimals={false}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Bar dataKey="Evden" fill="#3b82f6" radius={[4,4,0,0]} stackId="a" label={{position:"center",fontSize:10,fontWeight:700,fill:"#fff"}}/>
<Bar dataKey="Ofis" fill="#e2e8f0" radius={[4,4,0,0]} stackId="a" label={{position:"center",fontSize:10,fontWeight:700,fill:"#64748b"}}/>
</BarChart>
</ResponsiveContainer>
</div>
<div style={cardS}>
<div style={cardTitle}>Kadro Yillik Karsilastirma</div>
<ResponsiveContainer width="100%" height={220}>
<BarChart data={[
{name:"BY",OncekiYil:Number(wf.prevYear&&wf.prevYear.by&&wf.prevYear.by.current)||0,MevcutYil:byC},
{name:"MY",OncekiYil:Number(wf.prevYear&&wf.prevYear.my&&wf.prevYear.my.current)||0,MevcutYil:myC}
]}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={12}/><YAxis fontSize={11}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Bar dataKey="OncekiYil" fill="#94a3b8" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/>
<Bar dataKey="MevcutYil" fill="#6366f1" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/>
</BarChart>
</ResponsiveContainer>
</div>
</div>

<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(320px,1fr))",gap:16}}>
<div style={cardS}>
<div style={cardTitle}>Acik Pozisyon Dagilimi</div>
{opData.length===0?<div style={{textAlign:"center",padding:40,color:"#94a3b8",fontSize:13}}>Acik pozisyon yok</div>:
<ResponsiveContainer width="100%" height={220}>
<BarChart data={opData} layout="vertical"><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis type="number" fontSize={11}/><YAxis dataKey="name" type="category" fontSize={10} width={100}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Bar dataKey="Bos" fill="#f59e0b" radius={[0,4,4,0]} label={{position:"right",fontSize:11,fontWeight:700,fill:"#334155"}}/><Bar dataKey="Toplam" fill="#cbd5e1" radius={[0,4,4,0]} label={{position:"right",fontSize:11,fontWeight:700,fill:"#334155"}}/></BarChart>
</ResponsiveContainer>}
</div>
<div style={cardS}>
<div style={cardTitle}>Egitim Durumu</div>
{eduData2.length===0?<div style={{textAlign:"center",padding:40,color:"#94a3b8",fontSize:13}}>Egitim verisi yok</div>:
<ResponsiveContainer width="100%" height={220}>
<BarChart data={eduData2}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={10}/><YAxis fontSize={11}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Bar dataKey="Alan" fill="#10b981" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/><Bar dataKey="Kalan" fill="#ef4444" radius={[4,4,0,0]} label={{position:"top",fontSize:11,fontWeight:700,fill:"#334155"}}/></BarChart>
</ResponsiveContainer>}
</div>
</div>

{trendData.length>=2&&<div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(320px,1fr))",gap:16,marginTop:16}}>
<div style={cardS}>
<div style={cardTitle}>Haftalik Calisan Trendi</div>
<ResponsiveContainer width="100%" height={220}>
<LineChart data={trendData}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={10}/><YAxis fontSize={11}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Line type="monotone" dataKey="Calisan" stroke="#3b82f6" strokeWidth={2} dot={{r:4}} label={{position:"top",fontSize:10,fontWeight:700,fill:"#334155"}}/>
<Line type="monotone" dataKey="AcikKadro" stroke="#f59e0b" strokeWidth={2} dot={{r:4}} label={{position:"top",fontSize:10,fontWeight:700,fill:"#334155"}}/>
</LineChart>
</ResponsiveContainer>
</div>
<div style={cardS}>
<div style={cardTitle}>Haftalik Giris/Cikis Trendi</div>
<ResponsiveContainer width="100%" height={220}>
<LineChart data={trendData}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9"/><XAxis dataKey="name" fontSize={10}/><YAxis fontSize={11}/><Tooltip/><Legend iconSize={10} wrapperStyle={{fontSize:11}}/>
<Line type="monotone" dataKey="HGiris" stroke="#10b981" strokeWidth={2} dot={{r:4}} label={{position:"top",fontSize:10,fontWeight:700,fill:"#334155"}}/>
<Line type="monotone" dataKey="HCikis" stroke="#ef4444" strokeWidth={2} dot={{r:4}} label={{position:"top",fontSize:10,fontWeight:700,fill:"#334155"}}/>
</LineChart>
</ResponsiveContainer>
</div>
</div>}
</div>);
}else if(activeTab==="remote"){
var al=canEdit("remote");var ro2=isMgr||isLocked;
tabContent=(<div><h2 style={{margin:"0 0 16px",fontSize:18,fontWeight:700}}>Evden Calisma Plani</h2>
<div style={{background:"#fff",border:"1px solid #e2e8f0",borderRadius:10,overflow:"hidden"}}>
<table style={{width:"100%",borderCollapse:"collapse",fontSize:14}}>
<thead><tr style={{background:"#f8fafc"}}><th style={{padding:"12px 14px",textAlign:"left",fontWeight:600,color:"#475569",borderBottom:"1px solid #e2e8f0"}}>Kisi</th>{DAYSL.map(function(d){return <th key={d} style={{padding:"12px 10px",textAlign:"center",fontWeight:600,color:"#475569",borderBottom:"1px solid #e2e8f0"}}>{d}</th>;})}</tr></thead>
<tbody>{teamNames.map(function(t2){var rem=data.remote&&data.remote[t2]?data.remote[t2]:[];var canE=al&&!ro2&&(t2===userName||(myP&&myP.editOthers)||isAdmin);return(<tr key={t2} style={{borderBottom:"1px solid #f1f5f9"}}><td style={{padding:"10px 14px",fontWeight:600}}>{t2}</td>{DAYSL.map(function(d){var isR=rem.includes(d);return <td key={d} style={{padding:"6px 10px",textAlign:"center"}}><button onClick={function(){if(!canE)return;update(Object.assign({},data,{remote:Object.assign({},data.remote,{[t2]:isR?rem.filter(function(x){return x!==d;}):rem.concat([d])})}));}} style={{width:38,height:38,borderRadius:9,border:isR?"2px solid #3b82f6":"1px solid #e2e8f0",background:isR?"#dbeafe":"#f8fafc",cursor:canE?"pointer":"default",fontSize:17}}>{isR?"H":"O"}</button></td>;})}</tr>);})}</tbody>
</table></div></div>);
}

var headerBg=isAdmin?"#7f1d1d":"#0f172a";
var avatarBg=isAdmin?"#dc2626":isMgr?"#f59e0b":"#3b82f6";

return(<div style={{minHeight:"100vh",background:"#f1f5f9",fontFamily:"'Inter',system-ui,sans-serif"}}>
<div style={{background:headerBg,color:"#fff",padding:"0 16px"}}><div style={{maxWidth:1100,margin:"0 auto",display:"flex",justifyContent:"space-between",alignItems:"center",minHeight:52,gap:8,flexWrap:"wrap",padding:"4px 0"}}>
<span style={{fontWeight:700,fontSize:15}}>HR Haftalik Pano</span>
<div style={{display:"flex",alignItems:"center",gap:8}}>
{isTeam&&!isLocked&&<button onClick={function(){toggleReady(userName);}} style={{padding:"5px 12px",background:readyMap[userName]?"#16a34a":"#f1f5f9",color:readyMap[userName]?"#fff":"#475569",border:readyMap[userName]?"none":"1px solid #d1d5db",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>{readyMap[userName]?"Hazirim ✓":"Hazirim?"}</button>}
{(isPreAdmin||isAdmin)&&!isLocked&&<button onClick={sendMail} style={{padding:"5px 12px",background:allReady?"#7c3aed":"#6366f1",color:"#fff",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer",opacity:allReady?1:0.7}}>{allReady?"Mail Gonder ✓":"Mail Gonder"}</button>}
{showExport&&<button onClick={exportXl} style={{padding:"5px 12px",background:"#22c55e",color:"#fff",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>Excel Aktar</button>}
<div style={{display:"flex",alignItems:"center",gap:5}}><div style={{width:26,height:26,borderRadius:"50%",background:avatarBg,display:"flex",alignItems:"center",justifyContent:"center",fontWeight:700,fontSize:11,color:"#fff"}}>{userName[0]}</div><span style={{fontSize:13}}>{userName}</span></div>
<button onClick={function(){if(dirty&&!window.confirm("Kaydedilmemis degisiklikler var!"))return;setCurrentUser(null);setTab("tasks");setDirty(false);}} style={{background:"none",border:"1px solid rgba(255,255,255,0.2)",borderRadius:6,color:"#94a3b8",padding:"3px 9px",cursor:"pointer",fontSize:11}}>Cikis</button>
</div></div></div>

{dirty&&(<div style={{background:"#fffbeb",borderBottom:"2px solid #f59e0b",padding:"0 24px"}}><div style={{maxWidth:1100,margin:"0 auto",display:"flex",justifyContent:"space-between",alignItems:"center",height:46}}><span style={{fontSize:13,fontWeight:600,color:"#92400e"}}>Kaydedilmemis degisiklikler</span><div style={{display:"flex",gap:6}}><button onClick={discardChanges} style={{padding:"6px 14px",background:"#fff",color:"#64748b",border:"1px solid #d1d5db",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>Vazgec</button><button onClick={persistSave} style={{padding:"6px 20px",background:"#16a34a",color:"#fff",border:"none",borderRadius:7,fontSize:13,fontWeight:700,cursor:"pointer"}}>{saving?"...":"Kaydet"}</button></div></div></div>)}
{lastSaved&&!dirty&&<div style={{background:"#f0fdf4",borderBottom:"1px solid #bbf7d0",padding:"0 24px"}}><div style={{maxWidth:1100,margin:"0 auto",height:32,display:"flex",alignItems:"center"}}><span style={{fontSize:12,color:"#16a34a",fontWeight:600}}>Kaydedildi - {lastSaved.toLocaleTimeString("tr-TR",{hour:"2-digit",minute:"2-digit"})}</span></div></div>}

<div style={{background:"#fff",borderBottom:"1px solid #e2e8f0",padding:"0 24px"}}><div style={{maxWidth:1100,margin:"0 auto",display:"flex",justifyContent:"space-between",alignItems:"center",minHeight:44,flexWrap:"wrap",gap:6,padding:"4px 0"}}>
<div style={{display:"flex",alignItems:"center",gap:8,flexWrap:"wrap"}}>
<button onClick={function(){setShowHist(!showHist);}} style={{padding:"5px 10px",background:showHist?"#0f172a":"#f1f5f9",color:showHist?"#fff":"#475569",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>Gecmis {showHist?"^":"v"}</button>
<span style={{fontSize:14,fontWeight:700}}>{meta?meta.label:""}</span>
{isLocked?<span style={{fontSize:10,fontWeight:700,background:"#f1f5f9",color:"#94a3b8",padding:"2px 8px",borderRadius:16}}>Arsiv</span>:<span style={{fontSize:10,fontWeight:700,background:"#dbeafe",color:"#3b82f6",padding:"2px 8px",borderRadius:16}}>Aktif</span>}
</div>
<div style={{display:"flex",gap:6}}>
{showLockW&&!isLocked&&<button onClick={lockWeek} style={{padding:"5px 12px",background:"#fef3c7",color:"#92400e",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>Kilitle</button>}
{showCreateW&&<button onClick={function(){setShowNew(true);}} style={{padding:"5px 12px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:7,fontSize:12,fontWeight:600,cursor:"pointer"}}>+ Yeni Hafta</button>}
</div>
</div>
{showHist&&<div style={{paddingBottom:8,display:"flex",flexWrap:"wrap",gap:5}}>{weeks.map(function(w){return <button key={w.id} onClick={function(){loadWk(w.id);}} style={{padding:"6px 12px",borderRadius:7,border:w.id===aWk?"2px solid #3b82f6":"1px solid #e2e8f0",background:w.id===aWk?"#dbeafe":"#fff",cursor:"pointer",fontSize:12,fontWeight:w.id===aWk?700:400,color:w.id===aWk?"#1e40af":"#475569"}}>{w.locked?"[A] ":""}{w.label}</button>;})}</div>}
</div>

{showNew&&<div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.5)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:100}} onClick={function(){setShowNew(false);}}><div style={{background:"#fff",borderRadius:14,padding:28,width:400}} onClick={function(e){e.stopPropagation();}}><h3 style={{margin:"0 0 8px",fontSize:17,fontWeight:700}}>Yeni Hafta Olustur</h3><p style={{fontSize:13,color:"#64748b",margin:"0 0 16px"}}>Tamamlanmamis gorevler tasinacak.</p><div style={{display:"flex",gap:8,justifyContent:"flex-end"}}><button onClick={function(){setShowNew(false);}} style={{padding:"8px 18px",background:"#f1f5f9",color:"#475569",border:"none",borderRadius:7,fontSize:13,fontWeight:600,cursor:"pointer"}}>Iptal</button><button onClick={createWeek} style={{padding:"8px 18px",background:"#3b82f6",color:"#fff",border:"none",borderRadius:7,fontSize:13,fontWeight:600,cursor:"pointer"}}>Olustur</button></div></div></div>}

{showMailModal&&<div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.5)",display:"flex",alignItems:"center",justifyContent:"center",zIndex:100}} onClick={function(){setShowMailModal(false);}}>
<div style={{background:"#fff",borderRadius:16,padding:0,width:560,maxHeight:"90vh",overflow:"auto",boxShadow:"0 25px 60px rgba(0,0,0,0.3)"}} onClick={function(e){e.stopPropagation();}}>
<div style={{background:"linear-gradient(135deg,#7c3aed,#6366f1)",padding:"20px 24px",borderRadius:"16px 16px 0 0",color:"#fff",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
<div><h3 style={{margin:0,fontSize:18,fontWeight:800}}>Mail Gonder</h3>
<p style={{margin:"4px 0 0",fontSize:12,opacity:0.8}}>{meta?meta.label:""}</p></div>
<button onClick={function(){setShowMailModal(false);}} style={{background:"rgba(255,255,255,0.2)",border:"none",color:"#fff",width:30,height:30,borderRadius:8,fontSize:16,cursor:"pointer"}}>X</button>
</div>
<div style={{padding:"20px 24px"}}>

<div style={{display:"flex",gap:10,marginBottom:18}}>
<div style={{flex:1,background:"#f0fdf4",borderRadius:10,padding:"14px 16px",textAlign:"center",border:"2px solid #16a34a"}}>
<div style={{fontSize:28}}>1</div>
<div style={{fontSize:12,fontWeight:700,color:"#16a34a",marginTop:2}}>Excel Indir</div>
</div>
<div style={{flex:1,background:"#eff6ff",borderRadius:10,padding:"14px 16px",textAlign:"center",border:"2px solid #3b82f6"}}>
<div style={{fontSize:28}}>2</div>
<div style={{fontSize:12,fontWeight:700,color:"#3b82f6",marginTop:2}}>Kopyala ve Yapistir</div>
</div>
</div>

<button onClick={function(){exportXl();}} style={{width:"100%",padding:"12px",background:"#22c55e",color:"#fff",border:"none",borderRadius:10,fontSize:14,fontWeight:700,cursor:"pointer",marginBottom:16}}>Excel Dosyasini Indir</button>

<div style={{background:"#f8fafc",borderRadius:10,border:"1px solid #e2e8f0",padding:16,marginBottom:12}}>
<span style={{fontSize:12,fontWeight:700,color:"#475569",display:"block",marginBottom:6}}>Alici (tikla + Ctrl+C)</span>
<input readOnly value={settings.managerEmails||"Admin ayarlarindan giriniz"} onClick={selectAll} style={{width:"100%",background:"#fff",border:"1px solid #e2e8f0",borderRadius:6,padding:"8px 12px",fontSize:13,color:"#334155",boxSizing:"border-box",cursor:"text",outline:"none"}}/>
</div>

<div style={{background:"#f8fafc",borderRadius:10,border:"1px solid #e2e8f0",padding:16,marginBottom:12}}>
<span style={{fontSize:12,fontWeight:700,color:"#475569",display:"block",marginBottom:6}}>Konu (tikla + Ctrl+C)</span>
<input readOnly value={getMailSubject()} onClick={selectAll} style={{width:"100%",background:"#fff",border:"1px solid #e2e8f0",borderRadius:6,padding:"8px 12px",fontSize:13,color:"#334155",boxSizing:"border-box",cursor:"text",outline:"none"}}/>
</div>

<div style={{background:"#f8fafc",borderRadius:10,border:"1px solid #e2e8f0",padding:16,marginBottom:14}}>
<span style={{fontSize:12,fontWeight:700,color:"#475569",display:"block",marginBottom:6}}>Icerik (tikla + Ctrl+C)</span>
<textarea readOnly value={getMailBody()} onClick={selectAll} style={{width:"100%",background:"#fff",border:"1px solid #e2e8f0",borderRadius:6,padding:"10px 12px",fontSize:12,color:"#334155",boxSizing:"border-box",cursor:"text",outline:"none",resize:"none",minHeight:140,lineHeight:1.6,fontFamily:"inherit"}}/>
</div>

<div style={{background:"#eff6ff",borderRadius:10,border:"1px solid #bfdbfe",padding:16,marginBottom:14}}>
<span style={{fontSize:12,fontWeight:700,color:"#1e40af",display:"block",marginBottom:6}}>Tumunu Kopyala (tikla + Ctrl+C)</span>
<textarea readOnly value={"Alici: "+(settings.managerEmails||"")+"\nKonu: "+getMailSubject()+"\n\n"+getMailBody()} onClick={selectAll} style={{width:"100%",background:"#fff",border:"2px solid #3b82f6",borderRadius:6,padding:"10px 12px",fontSize:12,color:"#334155",boxSizing:"border-box",cursor:"text",outline:"none",resize:"none",minHeight:180,lineHeight:1.6,fontFamily:"inherit"}}/>
</div>

<p style={{fontSize:11,color:"#94a3b8",textAlign:"center",margin:"12px 0 0"}}>Kopyaladiginiz icerigi mail programiniza yapistirin ve Excel dosyasini ek olarak ekleyin</p>
</div>
</div>
</div>}

<div style={{background:"#fff",borderBottom:"1px solid #e2e8f0",padding:"0 24px"}}><div style={{maxWidth:1100,margin:"0 auto",display:"flex",gap:2,overflowX:"auto"}}>
{allTabs.map(function(t2){var isAdmTab=t2.id==="users"||t2.id==="perms"||t2.id==="settings";var isDash=t2.id==="dashboard";var ac=isAdmTab?"#dc2626":isDash?"#7c3aed":"#3b82f6";return <button key={t2.id} onClick={function(){setTab(t2.id);}} style={{padding:"10px 14px",background:"none",border:"none",borderBottom:activeTab===t2.id?"3px solid "+ac:"3px solid transparent",color:activeTab===t2.id?ac:"#64748b",fontWeight:activeTab===t2.id?700:500,fontSize:13,cursor:"pointer",whiteSpace:"nowrap"}}>{t2.label}</button>;})}
</div></div>

<div style={{maxWidth:1100,margin:"0 auto",padding:"16px 12px 50px"}}>
{(isMgr||isLocked)&&activeTab!=="users"&&activeTab!=="perms"&&<div style={{background:isLocked?"#f1f5f9":"#fef3c7",border:"1px solid "+(isLocked?"#cbd5e1":"#fbbf24"),borderRadius:9,padding:"8px 14px",marginBottom:16,fontSize:12,color:isLocked?"#475569":"#92400e"}}>{isLocked?"Arsiv - salt okunur":"Yonetici - salt okunur"}</div>}
{tabContent}
</div>
</div>);
}
