import React, { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { ResponsiveContainer, BarChart, Bar, XAxis, YAxis, Tooltip, Legend, PieChart, Pie } from "recharts";

const SHEET_NAME = "matrix milestone";
const toRows = (ws) => XLSX.utils.sheet_to_json(ws, { defval: "" });
const norm = (s) => String(s||"").trim().toLowerCase();
function parseDate(v){ if(!v) return null; if(v instanceof Date) return v;
 if(typeof v==="number"){ const epoch=new Date(Date.UTC(1899,11,30)); return new Date(epoch.getTime()+v*86400000); }
 const d=new Date(v); return isNaN(d)?null:d; }

export default function App(){
  const [rows,setRows]=useState([]); const [cols,setCols]=useState([]);
  const [map,setMap]=useState({label:"",assignee:"",status:"",start:"",due:""}); const [err,setErr]=useState("");

  const onFile=async(f)=>{
    setErr(""); const buf=await f.arrayBuffer(); const wb=XLSX.read(buf);
    const sh=wb.SheetNames.find(n=>norm(n)===SHEET_NAME);
    if(!sh){ setErr("Sheet 'Matrix Milestone' not found."); setRows([]); setCols([]); return; }
    const data=toRows(wb.Sheets[sh]); setRows(data); setCols(data[0]?Object.keys(data[0]):[]);
    const guess=(cand)=>{const lower=cols.map(c=>norm(c)); for(const c of cand){const i=lower.indexOf(norm(c)); if(i!==-1) return cols[i];} return "";};
    setMap({
      label: guess(["milestone","task","title","name"]),
      assignee: guess(["assignee","owner","drafter","pm"]),
      status: guess(["status","progress","phase"]),
      start: guess(["start","start date","begin"]),
      due: guess(["due","due date","end"])
    });
  };

  const byStatus=useMemo(()=>{ if(!map.status) return []; const t={}; for(const r of rows){const k=r[map.status]||"(none)"; t[k]=(t[k]||0)+1;} return Object.entries(t).map(([k,v])=>({status:k,count:v})); },[rows,map.status]);
  const byAssignee=useMemo(()=>{ if(!map.assignee) return []; const t={}; for(const r of rows){const k=r[map.assignee]||"(unassigned)"; t[k]=(t[k]||0)+1;} return Object.entries(t).map(([k,v])=>({assignee:k,count:v})); },[rows,map.assignee]);
  const gantt=useMemo(()=>{ if(!map.label||!map.start||!map.due) return []; const out=[]; for(const r of rows){const s=parseDate(r[map.start]); const d=parseDate(r[map.due]); if(!s||!d) continue; out.push({name:String(r[map.label]||""),start:s,end:d,duration:Math.max(1,(d-s)/86400000)});} return out; },[rows,map]);

  return <div style={{padding:20,fontFamily:"sans-serif"}}>
    <h2>Upload Excel (Matrix Milestone)</h2>
    <input type="file" onChange={e=>e.target.files&&onFile(e.target.files[0])}/>
    {err&&<div style={{color:"red"}}>{err}</div>}
    {rows.length>0 && <>
      <h3>By Status</h3>
      <ResponsiveContainer width="100%" height={250}><BarChart data={byStatus}><XAxis dataKey="status"/><YAxis/><Tooltip/><Legend/><Bar dataKey="count"/></BarChart></ResponsiveContainer>
      <h3>By Assignee</h3>
      <ResponsiveContainer width="100%" height={250}><PieChart><Pie data={byAssignee} dataKey="count" nameKey="assignee" label/><Tooltip/><Legend/></PieChart></ResponsiveContainer>
      <h3>Timeline</h3>
      <ResponsiveContainer width="100%" height={250}><BarChart data={gantt} layout="vertical"><XAxis type="number" hide/><YAxis dataKey="name" type="category" width={200}/><Tooltip/><Bar dataKey="duration"/></BarChart></ResponsiveContainer>
    </>}
  </div>;
}
