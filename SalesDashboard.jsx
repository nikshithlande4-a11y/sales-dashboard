import { useState, useCallback, useMemo } from "react";
import {
  LineChart, Line, BarChart, Bar, AreaChart, Area,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer, PieChart, Pie, Cell, RadialBarChart, RadialBar
} from "recharts";
import * as XLSX from "xlsx";
import Papa from "papaparse";

// ─── Sample seed data ──────────────────────────────────────────────────────
const SEED = [
  { date:"2024-01", product:"Laptop Pro",   category:"Electronics", region:"North", units:120, revenue:180000, cost:108000 },
  { date:"2024-01", product:"Desk Chair",   category:"Furniture",   region:"South", units:85,  revenue:42500,  cost:21250  },
  { date:"2024-01", product:"Headphones",   category:"Electronics", region:"East",  units:200, revenue:40000,  cost:18000  },
  { date:"2024-01", product:"Standing Desk",category:"Furniture",   region:"West",  units:40,  revenue:36000,  cost:20000  },
  { date:"2024-01", product:"Webcam 4K",    category:"Electronics", region:"North", units:160, revenue:24000,  cost:10400  },
  { date:"2024-02", product:"Laptop Pro",   category:"Electronics", region:"North", units:135, revenue:202500, cost:121500 },
  { date:"2024-02", product:"Desk Chair",   category:"Furniture",   region:"South", units:92,  revenue:46000,  cost:23000  },
  { date:"2024-02", product:"Headphones",   category:"Electronics", region:"East",  units:178, revenue:35600,  cost:16020  },
  { date:"2024-02", product:"Standing Desk",category:"Furniture",   region:"West",  units:55,  revenue:49500,  cost:27500  },
  { date:"2024-02", product:"Webcam 4K",    category:"Electronics", region:"North", units:210, revenue:31500,  cost:13650  },
  { date:"2024-03", product:"Laptop Pro",   category:"Electronics", region:"North", units:98,  revenue:147000, cost:88200  },
  { date:"2024-03", product:"Desk Chair",   category:"Furniture",   region:"South", units:110, revenue:55000,  cost:27500  },
  { date:"2024-03", product:"Headphones",   category:"Electronics", region:"East",  units:245, revenue:49000,  cost:22050  },
  { date:"2024-03", product:"Standing Desk",category:"Furniture",   region:"West",  units:62,  revenue:55800,  cost:31000  },
  { date:"2024-03", product:"Webcam 4K",    category:"Electronics", region:"North", units:190, revenue:28500,  cost:12350  },
  { date:"2024-04", product:"Laptop Pro",   category:"Electronics", region:"South", units:155, revenue:232500, cost:139500 },
  { date:"2024-04", product:"Desk Chair",   category:"Furniture",   region:"East",  units:78,  revenue:39000,  cost:19500  },
  { date:"2024-04", product:"Headphones",   category:"Electronics", region:"West",  units:310, revenue:62000,  cost:27900  },
  { date:"2024-04", product:"Standing Desk",category:"Furniture",   region:"North", units:48,  revenue:43200,  cost:24000  },
  { date:"2024-04", product:"Webcam 4K",    category:"Electronics", region:"South", units:225, revenue:33750,  cost:14625  },
  { date:"2024-05", product:"Laptop Pro",   category:"Electronics", region:"East",  units:142, revenue:213000, cost:127800 },
  { date:"2024-05", product:"Desk Chair",   category:"Furniture",   region:"West",  units:95,  revenue:47500,  cost:23750  },
  { date:"2024-05", product:"Headphones",   category:"Electronics", region:"North", units:280, revenue:56000,  cost:25200  },
  { date:"2024-05", product:"Standing Desk",category:"Furniture",   region:"South", units:71,  revenue:63900,  cost:35500  },
  { date:"2024-05", product:"Webcam 4K",    category:"Electronics", region:"East",  units:198, revenue:29700,  cost:12870  },
  { date:"2024-06", product:"Laptop Pro",   category:"Electronics", region:"West",  units:168, revenue:252000, cost:151200 },
  { date:"2024-06", product:"Desk Chair",   category:"Furniture",   region:"North", units:103, revenue:51500,  cost:25750  },
  { date:"2024-06", product:"Headphones",   category:"Electronics", region:"South", units:320, revenue:64000,  cost:28800  },
  { date:"2024-06", product:"Standing Desk",category:"Furniture",   region:"East",  units:58,  revenue:52200,  cost:29000  },
  { date:"2024-06", product:"Webcam 4K",    category:"Electronics", region:"West",  units:240, revenue:36000,  cost:15600  },
];

const PALETTE = {
  bg:      "#0a0e1a",
  surface: "#111827",
  card:    "#161d2e",
  border:  "#1e2d45",
  accent:  "#00d4ff",
  green:   "#00e5a0",
  amber:   "#ffb830",
  rose:    "#ff4d6d",
  purple:  "#a855f7",
  text:    "#e2e8f0",
  muted:   "#64748b",
};

const CHART_COLORS = ["#00d4ff","#00e5a0","#ffb830","#ff4d6d","#a855f7","#38bdf8"];

// ─── Helpers ───────────────────────────────────────────────────────────────
const fmt = (n) => n >= 1e6 ? `$${(n/1e6).toFixed(2)}M` : n >= 1e3 ? `$${(n/1e3).toFixed(1)}K` : `$${n}`;
const pct = (a,b) => b ? (((a-b)/b)*100).toFixed(1) : "—";

function normalizeRow(row) {
  const keys = Object.keys(row).map(k => k.toLowerCase().trim());
  const get = (...names) => {
    for (const n of names) {
      const k = keys.find(k => k.includes(n));
      if (k !== undefined) return row[Object.keys(row)[keys.indexOf(k)]];
    }
    return undefined;
  };
  return {
    date:     String(get("date","month","period") ?? "Unknown"),
    product:  String(get("product","item","name","sku") ?? "Unknown"),
    category: String(get("category","cat","type","segment") ?? "Other"),
    region:   String(get("region","area","zone","territory") ?? "Other"),
    units:    Number(get("units","qty","quantity","sold","count") ?? 0),
    revenue:  Number(get("revenue","sales","amount","total","income") ?? 0),
    cost:     Number(get("cost","expense","cogs") ?? 0),
  };
}

// ─── Custom Tooltip ────────────────────────────────────────────────────────
const CustomTooltip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:8,padding:"10px 14px",fontSize:12,color:PALETTE.text}}>
      <div style={{fontWeight:700,marginBottom:6,color:PALETTE.accent}}>{label}</div>
      {payload.map((p,i) => (
        <div key={i} style={{color:p.color,marginBottom:2}}>
          {p.name}: <strong>{typeof p.value === "number" && p.name?.toLowerCase().includes("revenue") ? fmt(p.value) : p.value?.toLocaleString()}</strong>
        </div>
      ))}
    </div>
  );
};

// ─── KPI Card ──────────────────────────────────────────────────────────────
const KPICard = ({ label, value, sub, color, icon }) => (
  <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:"20px 24px",flex:1,minWidth:160,position:"relative",overflow:"hidden"}}>
    <div style={{position:"absolute",top:-20,right:-20,fontSize:80,opacity:0.04,userSelect:"none"}}>{icon}</div>
    <div style={{fontSize:11,color:PALETTE.muted,letterSpacing:2,textTransform:"uppercase",marginBottom:8}}>{label}</div>
    <div style={{fontSize:28,fontWeight:800,color,fontFamily:"'Courier New',monospace",letterSpacing:-1}}>{value}</div>
    {sub && <div style={{fontSize:11,color:PALETTE.muted,marginTop:4}}>{sub}</div>}
  </div>
);

// ─── Pill Filter ───────────────────────────────────────────────────────────
const Pill = ({ label, active, onClick }) => (
  <button onClick={onClick} style={{
    padding:"4px 14px",borderRadius:999,fontSize:12,cursor:"pointer",fontWeight:600,
    border:`1px solid ${active ? PALETTE.accent : PALETTE.border}`,
    background: active ? `${PALETTE.accent}22` : "transparent",
    color: active ? PALETTE.accent : PALETTE.muted,
    transition:"all .2s",
  }}>{label}</button>
);

// ─── Main Dashboard ────────────────────────────────────────────────────────
export default function Dashboard() {
  const [data, setData]           = useState(SEED);
  const [regionFilter, setRegion] = useState("All");
  const [catFilter, setCat]       = useState("All");
  const [dateFilter, setDate]     = useState("All");
  const [activeTab, setTab]       = useState("overview");
  const [dragging, setDragging]   = useState(false);
  const [fileName, setFileName]   = useState("Sample Data (30 rows)");

  // ── File import ──────────────────────────────────────────────────────────
  const importFile = useCallback((file) => {
    if (!file) return;
    setFileName(file.name);
    const ext = file.name.split(".").pop().toLowerCase();

    if (ext === "csv") {
      Papa.parse(file, {
        header: true, skipEmptyLines: true,
        complete: ({ data: rows }) => setData(rows.map(normalizeRow)),
      });
    } else if (["xlsx","xls"].includes(ext)) {
      const reader = new FileReader();
      reader.onload = (e) => {
        const wb = XLSX.read(e.target.result, { type:"binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws);
        setData(rows.map(normalizeRow));
      };
      reader.readAsBinaryString(file);
    }
  }, []);

  const onDrop = useCallback((e) => {
    e.preventDefault(); setDragging(false);
    importFile(e.dataTransfer.files[0]);
  }, [importFile]);

  // ── Filtered data ────────────────────────────────────────────────────────
  const filtered = useMemo(() => data.filter(r =>
    (regionFilter === "All" || r.region === regionFilter) &&
    (catFilter    === "All" || r.category === catFilter) &&
    (dateFilter   === "All" || r.date === dateFilter)
  ), [data, regionFilter, catFilter, dateFilter]);

  const regions    = useMemo(() => ["All",...new Set(data.map(r=>r.region))], [data]);
  const categories = useMemo(() => ["All",...new Set(data.map(r=>r.category))], [data]);
  const dates      = useMemo(() => ["All",...[...new Set(data.map(r=>r.date))].sort()], [data]);

  // ── Aggregations ─────────────────────────────────────────────────────────
  const totalRevenue = useMemo(() => filtered.reduce((s,r)=>s+r.revenue,0), [filtered]);
  const totalUnits   = useMemo(() => filtered.reduce((s,r)=>s+r.units,0), [filtered]);
  const totalProfit  = useMemo(() => filtered.reduce((s,r)=>s+r.revenue-r.cost,0), [filtered]);
  const avgMargin    = useMemo(() => totalRevenue ? ((totalProfit/totalRevenue)*100).toFixed(1) : 0, [totalRevenue, totalProfit]);

  // Monthly trend
  const monthlyData = useMemo(() => {
    const map = {};
    filtered.forEach(r => {
      if (!map[r.date]) map[r.date] = { date:r.date, revenue:0, profit:0, units:0 };
      map[r.date].revenue += r.revenue;
      map[r.date].profit  += r.revenue - r.cost;
      map[r.date].units   += r.units;
    });
    return Object.values(map).sort((a,b)=>a.date.localeCompare(b.date));
  }, [filtered]);

  // Product ranking
  const productData = useMemo(() => {
    const map = {};
    filtered.forEach(r => {
      if (!map[r.product]) map[r.product] = { product:r.product, revenue:0, units:0, profit:0 };
      map[r.product].revenue += r.revenue;
      map[r.product].units   += r.units;
      map[r.product].profit  += r.revenue - r.cost;
    });
    return Object.values(map).sort((a,b)=>b.revenue-a.revenue);
  }, [filtered]);

  // Category pie
  const categoryData = useMemo(() => {
    const map = {};
    filtered.forEach(r => {
      if (!map[r.category]) map[r.category] = { name:r.category, value:0 };
      map[r.category].value += r.revenue;
    });
    return Object.values(map);
  }, [filtered]);

  // Region bar
  const regionData = useMemo(() => {
    const map = {};
    filtered.forEach(r => {
      if (!map[r.region]) map[r.region] = { region:r.region, revenue:0, units:0 };
      map[r.region].revenue += r.revenue;
      map[r.region].units   += r.units;
    });
    return Object.values(map).sort((a,b)=>b.revenue-a.revenue);
  }, [filtered]);

  const TABS = ["overview","trends","products","regions"];

  return (
    <div style={{background:PALETTE.bg,minHeight:"100vh",color:PALETTE.text,fontFamily:"'DM Sans',system-ui,sans-serif",padding:0}}>
      {/* ── Header ── */}
      <div style={{background:PALETTE.surface,borderBottom:`1px solid ${PALETTE.border}`,padding:"16px 32px",display:"flex",alignItems:"center",justifyContent:"space-between",gap:16,flexWrap:"wrap"}}>
        <div style={{display:"flex",alignItems:"center",gap:16}}>
          <div style={{width:36,height:36,borderRadius:8,background:`linear-gradient(135deg,${PALETTE.accent},${PALETTE.purple})`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:18}}>📊</div>
          <div>
            <div style={{fontWeight:800,fontSize:18,letterSpacing:-0.5}}>Sales Intelligence</div>
            <div style={{fontSize:11,color:PALETTE.muted}}>Revenue Analysis Dashboard</div>
          </div>
        </div>

        {/* File import */}
        <label
          onDragOver={e=>{e.preventDefault();setDragging(true)}}
          onDragLeave={()=>setDragging(false)}
          onDrop={onDrop}
          style={{
            display:"flex",alignItems:"center",gap:10,padding:"8px 18px",
            borderRadius:8,border:`1.5px dashed ${dragging ? PALETTE.accent : PALETTE.border}`,
            cursor:"pointer",transition:"all .2s",fontSize:12,color:dragging ? PALETTE.accent : PALETTE.muted,
            background: dragging ? `${PALETTE.accent}11` : "transparent",
          }}>
          <input type="file" accept=".csv,.xlsx,.xls" style={{display:"none"}} onChange={e=>importFile(e.target.files[0])} />
          <span style={{fontSize:18}}>📂</span>
          <span>{fileName}</span>
          <span style={{padding:"2px 8px",borderRadius:4,background:PALETTE.border,fontSize:10,color:PALETTE.muted}}>CSV / XLSX</span>
        </label>
      </div>

      <div style={{padding:"24px 32px",maxWidth:1400,margin:"0 auto"}}>

        {/* ── Filters ── */}
        <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:"14px 20px",marginBottom:24,display:"flex",gap:20,flexWrap:"wrap",alignItems:"center"}}>
          <span style={{fontSize:11,color:PALETTE.muted,letterSpacing:2,textTransform:"uppercase"}}>Filters</span>
          <div style={{display:"flex",gap:6,flexWrap:"wrap",alignItems:"center"}}>
            <span style={{fontSize:11,color:PALETTE.muted}}>Region:</span>
            {regions.map(r=><Pill key={r} label={r} active={regionFilter===r} onClick={()=>setRegion(r)} />)}
          </div>
          <div style={{display:"flex",gap:6,flexWrap:"wrap",alignItems:"center"}}>
            <span style={{fontSize:11,color:PALETTE.muted}}>Category:</span>
            {categories.map(c=><Pill key={c} label={c} active={catFilter===c} onClick={()=>setCat(c)} />)}
          </div>
          <div style={{display:"flex",gap:6,flexWrap:"wrap",alignItems:"center"}}>
            <span style={{fontSize:11,color:PALETTE.muted}}>Period:</span>
            <Pill label="All" active={dateFilter==="All"} onClick={()=>setDate("All")} />
            {dates.filter(d=>d!=="All").map(d=><Pill key={d} label={d} active={dateFilter===d} onClick={()=>setDate(d)} />)}
          </div>
        </div>

        {/* ── KPI Row ── */}
        <div style={{display:"flex",gap:16,marginBottom:24,flexWrap:"wrap"}}>
          <KPICard label="Total Revenue"  value={fmt(totalRevenue)} sub={`${filtered.length} transactions`} color={PALETTE.accent}  icon="💰" />
          <KPICard label="Total Units"    value={totalUnits.toLocaleString()} sub="units sold"             color={PALETTE.green}  icon="📦" />
          <KPICard label="Gross Profit"   value={fmt(totalProfit)}  sub="after cost of goods"              color={PALETTE.amber}  icon="📈" />
          <KPICard label="Profit Margin"  value={`${avgMargin}%`}   sub="margin on revenue"               color={PALETTE.purple} icon="🎯" />
        </div>

        {/* ── Tabs ── */}
        <div style={{display:"flex",gap:4,marginBottom:20,borderBottom:`1px solid ${PALETTE.border}`,paddingBottom:0}}>
          {TABS.map(t=>(
            <button key={t} onClick={()=>setTab(t)} style={{
              padding:"10px 20px",background:"transparent",border:"none",cursor:"pointer",
              fontSize:13,fontWeight:600,letterSpacing:.5,textTransform:"capitalize",
              color: activeTab===t ? PALETTE.accent : PALETTE.muted,
              borderBottom: activeTab===t ? `2px solid ${PALETTE.accent}` : "2px solid transparent",
              transition:"all .2s",marginBottom:-1,
            }}>{t}</button>
          ))}
        </div>

        {/* ── Overview Tab ── */}
        {activeTab === "overview" && (
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:20}}>
            {/* Revenue Trend */}
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24,gridColumn:"1/-1"}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Revenue & Profit Over Time</div>
              <div style={{fontSize:11,color:PALETTE.muted,marginBottom:20}}>Monthly performance trend</div>
              <ResponsiveContainer width="100%" height={220}>
                <AreaChart data={monthlyData}>
                  <defs>
                    <linearGradient id="gRev" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%"  stopColor={PALETTE.accent} stopOpacity={0.25}/>
                      <stop offset="95%" stopColor={PALETTE.accent} stopOpacity={0}/>
                    </linearGradient>
                    <linearGradient id="gProf" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%"  stopColor={PALETTE.green} stopOpacity={0.25}/>
                      <stop offset="95%" stopColor={PALETTE.green} stopOpacity={0}/>
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} />
                  <XAxis dataKey="date" tick={{fill:PALETTE.muted,fontSize:11}} />
                  <YAxis tickFormatter={v=>fmt(v)} tick={{fill:PALETTE.muted,fontSize:11}} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{fontSize:12,color:PALETTE.muted}} />
                  <Area type="monotone" dataKey="revenue" stroke={PALETTE.accent} fill="url(#gRev)" strokeWidth={2} name="Revenue" />
                  <Area type="monotone" dataKey="profit"  stroke={PALETTE.green}  fill="url(#gProf)" strokeWidth={2} name="Profit" />
                </AreaChart>
              </ResponsiveContainer>
            </div>

            {/* Category Pie */}
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Revenue by Category</div>
              <div style={{fontSize:11,color:PALETTE.muted,marginBottom:20}}>Share of total revenue</div>
              <ResponsiveContainer width="100%" height={200}>
                <PieChart>
                  <Pie data={categoryData} cx="50%" cy="50%" innerRadius={55} outerRadius={85} paddingAngle={3} dataKey="value">
                    {categoryData.map((_,i)=><Cell key={i} fill={CHART_COLORS[i%CHART_COLORS.length]} />)}
                  </Pie>
                  <Tooltip formatter={(v)=>fmt(v)} contentStyle={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:8,fontSize:12}} />
                  <Legend wrapperStyle={{fontSize:12,color:PALETTE.muted}} />
                </PieChart>
              </ResponsiveContainer>
            </div>

            {/* Top Products bar */}
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Top Products by Revenue</div>
              <div style={{fontSize:11,color:PALETTE.muted,marginBottom:20}}>Highest-grossing products</div>
              <ResponsiveContainer width="100%" height={200}>
                <BarChart data={productData.slice(0,5)} layout="vertical">
                  <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} horizontal={false} />
                  <XAxis type="number" tickFormatter={v=>fmt(v)} tick={{fill:PALETTE.muted,fontSize:10}} />
                  <YAxis type="category" dataKey="product" tick={{fill:PALETTE.muted,fontSize:11}} width={90} />
                  <Tooltip content={<CustomTooltip />} />
                  <Bar dataKey="revenue" name="Revenue" radius={[0,4,4,0]}>
                    {productData.slice(0,5).map((_,i)=><Cell key={i} fill={CHART_COLORS[i%CHART_COLORS.length]} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}

        {/* ── Trends Tab ── */}
        {activeTab === "trends" && (
          <div style={{display:"grid",gap:20}}>
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Units Sold Over Time</div>
              <div style={{fontSize:11,color:PALETTE.muted,marginBottom:20}}>Monthly unit volume</div>
              <ResponsiveContainer width="100%" height={260}>
                <LineChart data={monthlyData}>
                  <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} />
                  <XAxis dataKey="date" tick={{fill:PALETTE.muted,fontSize:11}} />
                  <YAxis tick={{fill:PALETTE.muted,fontSize:11}} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{fontSize:12,color:PALETTE.muted}} />
                  <Line type="monotone" dataKey="units" stroke={PALETTE.amber} strokeWidth={2.5} dot={{r:4,fill:PALETTE.amber}} name="Units" />
                </LineChart>
              </ResponsiveContainer>
            </div>

            {/* Month-over-Month table */}
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:16}}>Month-over-Month Comparison</div>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead>
                  <tr>
                    {["Period","Revenue","Units","Profit","MoM Revenue"].map(h=>(
                      <th key={h} style={{padding:"8px 12px",borderBottom:`1px solid ${PALETTE.border}`,textAlign:"left",color:PALETTE.muted,fontWeight:600,fontSize:11,letterSpacing:1,textTransform:"uppercase"}}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {monthlyData.map((row,i)=>{
                    const prev = monthlyData[i-1];
                    const change = prev ? pct(row.revenue, prev.revenue) : null;
                    const up = change && parseFloat(change) >= 0;
                    return (
                      <tr key={row.date} style={{borderBottom:`1px solid ${PALETTE.border}22`}}>
                        <td style={{padding:"10px 12px",fontWeight:700,color:PALETTE.accent}}>{row.date}</td>
                        <td style={{padding:"10px 12px"}}>{fmt(row.revenue)}</td>
                        <td style={{padding:"10px 12px"}}>{row.units.toLocaleString()}</td>
                        <td style={{padding:"10px 12px",color:PALETTE.green}}>{fmt(row.profit)}</td>
                        <td style={{padding:"10px 12px"}}>
                          {change
                            ? <span style={{color: up ? PALETTE.green : PALETTE.rose, fontWeight:700}}>{up ? "▲" : "▼"} {Math.abs(parseFloat(change))}%</span>
                            : <span style={{color:PALETTE.muted}}>—</span>}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* ── Products Tab ── */}
        {activeTab === "products" && (
          <div style={{display:"grid",gap:20}}>
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:16}}>Product Leaderboard</div>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
                <thead>
                  <tr>
                    {["#","Product","Revenue","Units","Profit","Margin"].map(h=>(
                      <th key={h} style={{padding:"8px 12px",borderBottom:`1px solid ${PALETTE.border}`,textAlign:"left",color:PALETTE.muted,fontWeight:600,fontSize:11,letterSpacing:1,textTransform:"uppercase"}}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {productData.map((row,i)=>{
                    const margin = row.revenue ? ((row.profit/row.revenue)*100).toFixed(1) : 0;
                    return (
                      <tr key={row.product} style={{borderBottom:`1px solid ${PALETTE.border}22`}}>
                        <td style={{padding:"12px 12px",color:i<3?PALETTE.amber:PALETTE.muted,fontWeight:800,fontSize:14}}>{i+1}</td>
                        <td style={{padding:"12px 12px",fontWeight:700}}>{row.product}</td>
                        <td style={{padding:"12px 12px",color:PALETTE.accent,fontWeight:700}}>{fmt(row.revenue)}</td>
                        <td style={{padding:"12px 12px"}}>{row.units.toLocaleString()}</td>
                        <td style={{padding:"12px 12px",color:PALETTE.green}}>{fmt(row.profit)}</td>
                        <td style={{padding:"12px 12px"}}>
                          <div style={{display:"flex",alignItems:"center",gap:8}}>
                            <div style={{width:60,height:6,borderRadius:3,background:PALETTE.border,overflow:"hidden"}}>
                              <div style={{width:`${Math.min(100,margin)}%`,height:"100%",background:PALETTE.purple,borderRadius:3}} />
                            </div>
                            <span style={{color:PALETTE.purple,fontWeight:600}}>{margin}%</span>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Revenue vs Units — Product Comparison</div>
              <div style={{fontSize:11,color:PALETTE.muted,marginBottom:20}}>Side-by-side product breakdown</div>
              <ResponsiveContainer width="100%" height={240}>
                <BarChart data={productData}>
                  <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} />
                  <XAxis dataKey="product" tick={{fill:PALETTE.muted,fontSize:10}} />
                  <YAxis yAxisId="left" tickFormatter={v=>fmt(v)} tick={{fill:PALETTE.muted,fontSize:10}} />
                  <YAxis yAxisId="right" orientation="right" tick={{fill:PALETTE.muted,fontSize:10}} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{fontSize:12,color:PALETTE.muted}} />
                  <Bar yAxisId="left"  dataKey="revenue" name="Revenue" fill={PALETTE.accent}  radius={[4,4,0,0]} />
                  <Bar yAxisId="right" dataKey="units"   name="Units"   fill={PALETTE.purple} radius={[4,4,0,0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}

        {/* ── Regions Tab ── */}
        {activeTab === "regions" && (
          <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:20}}>
            <div style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24,gridColumn:"1/-1"}}>
              <div style={{fontSize:13,fontWeight:700,marginBottom:4}}>Revenue by Region</div>
              <div style={{fontSize:11,color:PALETTE.muted,marginBottom:20}}>Geographic performance breakdown</div>
              <ResponsiveContainer width="100%" height={240}>
                <BarChart data={regionData}>
                  <CartesianGrid strokeDasharray="3 3" stroke={PALETTE.border} />
                  <XAxis dataKey="region" tick={{fill:PALETTE.muted,fontSize:12}} />
                  <YAxis tickFormatter={v=>fmt(v)} tick={{fill:PALETTE.muted,fontSize:11}} />
                  <Tooltip content={<CustomTooltip />} />
                  <Legend wrapperStyle={{fontSize:12,color:PALETTE.muted}} />
                  <Bar dataKey="revenue" name="Revenue" radius={[6,6,0,0]}>
                    {regionData.map((_,i)=><Cell key={i} fill={CHART_COLORS[i%CHART_COLORS.length]} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>

            {regionData.map((r,i)=>{
              const share = totalRevenue ? ((r.revenue/totalRevenue)*100).toFixed(1) : 0;
              return (
                <div key={r.region} style={{background:PALETTE.card,border:`1px solid ${PALETTE.border}`,borderRadius:12,padding:24}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:14}}>
                    <div>
                      <div style={{fontWeight:800,fontSize:16,color:CHART_COLORS[i%CHART_COLORS.length]}}>{r.region}</div>
                      <div style={{fontSize:11,color:PALETTE.muted}}>{r.units.toLocaleString()} units</div>
                    </div>
                    <div style={{fontSize:24,fontWeight:800,color:PALETTE.text}}>{fmt(r.revenue)}</div>
                  </div>
                  <div style={{width:"100%",height:8,borderRadius:4,background:PALETTE.border,overflow:"hidden"}}>
                    <div style={{width:`${share}%`,height:"100%",borderRadius:4,background:CHART_COLORS[i%CHART_COLORS.length],transition:"width .6s ease"}} />
                  </div>
                  <div style={{fontSize:11,color:PALETTE.muted,marginTop:6}}>{share}% of total revenue</div>
                </div>
              );
            })}
          </div>
        )}

        {/* ── Footer ── */}
        <div style={{textAlign:"center",marginTop:32,fontSize:11,color:PALETTE.muted,padding:"16px 0",borderTop:`1px solid ${PALETTE.border}`}}>
          Sales Intelligence Dashboard · {filtered.length} records loaded · Import your own CSV or XLSX to replace sample data
        </div>
      </div>
    </div>
  );
}
