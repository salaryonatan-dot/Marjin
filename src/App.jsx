import { useState, useEffect, useRef } from "react";
import { AreaChart, Area, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, BarChart, Bar } from "recharts";
import * as XLSX from "xlsx";

// ─── Config helpers ───────────────────────────────────────────────────────────
const cfgTarget = (cfg, key, fallback) => cfg?.targets?.[key] ?? fallback;

// ─── Constants ────────────────────────────────────────────────────────────────
const TODAY = new Date();
const YEAR = TODAY.getFullYear();
const MONTH = TODAY.getMonth();
const DAYS_IN_MONTH = new Date(YEAR, MONTH + 1, 0).getDate();
const DAY_OF_MONTH = TODAY.getDate();
const MONTH_STR = String(MONTH + 1).padStart(2, "0");
const TODAY_STR = `${YEAR}-${MONTH_STR}-${String(DAY_OF_MONTH).padStart(2, "0")}`;
const TODAY_DOW = TODAY.getDay(); // 0=ראשון ... 6=שבת

const RENT_PCT = 6.8;
const ROYALTY_PCT = 13;

const MONTH_NAMES = ["ינואר","פברואר","מרץ","אפריל","מאי","יוני","יולי","אוגוסט","ספטמבר","אוקטובר","נובמבר","דצמבר"];
// ─── נתוני שנה קודמת (ברירת מחדל — נטענים מ-Excel אם יש) ────────────────────
const LAST_YEAR_2025 = [
  { month:0,  sales:694847, foodCostPct:33.2, laborCostPct:30.0, networkPct:13.2, fixedExpenses:114970, financePct:3.1, grossProfitPct:3.9,   profitPct:3.9  }, // ינואר
  { month:1,  sales:632000, foodCostPct:34.0, laborCostPct:29.0, networkPct:13.1, fixedExpenses:102500, financePct:3.5, grossProfitPct:4.1,   profitPct:4.1  }, // פברואר
  { month:2,  sales:664562, foodCostPct:32.6, laborCostPct:28.0, networkPct:13.1, fixedExpenses:106503, financePct:2.9, grossProfitPct:7.4,   profitPct:7.4  }, // מרץ
  { month:3,  sales:637403, foodCostPct:37.3, laborCostPct:29.4, networkPct:13.2, fixedExpenses:95959,  financePct:3.0, grossProfitPct:2.2,   profitPct:2.2  }, // אפריל
  { month:4,  sales:651698, foodCostPct:34.2, laborCostPct:26.5, networkPct:13.2, fixedExpenses:100047, financePct:4.4, grossProfitPct:6.3,   profitPct:6.3  }, // מאי
  { month:5,  sales:550300, foodCostPct:34.6, laborCostPct:30.8, networkPct:12.2, fixedExpenses:104516, financePct:4.2, grossProfitPct:-0.8,  profitPct:-0.8 }, // יוני
  { month:6,  sales:681465, foodCostPct:37.2, laborCostPct:33.5, networkPct:13.2, fixedExpenses:131868, financePct:4.4, grossProfitPct:-7.6,  profitPct:-7.6 }, // יולי
  { month:7,  sales:719614, foodCostPct:33.0, laborCostPct:30.7, networkPct:13.0, fixedExpenses:114584, financePct:3.7, grossProfitPct:3.6,   profitPct:3.6  }, // אוגוסט
  { month:8,  sales:627903, foodCostPct:39.3, laborCostPct:37.1, networkPct:13.1, fixedExpenses:116407, financePct:3.3, grossProfitPct:-11.4, profitPct:-11.4}, // ספטמבר
  { month:9,  sales:667742, foodCostPct:32.3, laborCostPct:33.3, networkPct:13.2, fixedExpenses:104122, financePct:4.1, grossProfitPct:1.6,   profitPct:1.6  }, // אוקטובר
  { month:10, sales:663133, foodCostPct:33.2, laborCostPct:30.7, networkPct:13.1, fixedExpenses:107161, financePct:4.2, grossProfitPct:2.5,   profitPct:2.5  }, // נובמבר
  { month:11, sales:683358, foodCostPct:33.5, laborCostPct:29.4, networkPct:13.2, fixedExpenses:104946, financePct:4.3, grossProfitPct:4.2,   profitPct:4.2  }, // דצמבר
];



const DOW_NAMES = ["ראשון","שני","שלישי","רביעי","חמישי","שישי","שבת"];

const FIXED_EXPENSES_DEFAULT = [
  { id: 1,  name: "הוצאות מימון",             amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 2,  name: "שכר דירה (6.8% ממחזור)",  amount: 0, dueDay: 1,  rentPct: true,  royaltyPct: false },
  { id: 18, name: "תמלוגים לרשת (13% ממחזור)", amount: 0, dueDay: 1,  rentPct: false, royaltyPct: true  },
  { id: 3,  name: "דמי ניהול",               amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 4,  name: "חשמל",                    amount: 0, dueDay: 10, rentPct: false, royaltyPct: false },
  { id: 5,  name: "מים",                     amount: 0, dueDay: 10, rentPct: false, royaltyPct: false },
  { id: 6,  name: "ארנונה",                  amount: 0, dueDay: 5,  rentPct: false, royaltyPct: false },
  { id: 7,  name: "ביטוח עסקי",              amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 8,  name: "תיקונים",                 amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 9,  name: "אינטרנט",                 amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 10, name: "הנהלת חשבונות",           amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 11, name: "רואה חשבון",              amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 12, name: "מוסיקה",                  amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 13, name: "דמי תפעול",               amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 14, name: "משפטיות",                 amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 15, name: "קניות כלים",              amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 16, name: "טלפון סלולרי",            amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
  { id: 17, name: "הוצאות רכב",              amount: 0, dueDay: 1,  rentPct: false, royaltyPct: false },
];

// ─── יעדים עסקיים 2026 ───────────────────────────────────────────────────────
// ─── ברירות מחדל — יוחלפו ע"י businessConfig לאחר אשף הגדרות ─────────────────
const TARGETS = {
  salesGrowthPct: 5,
  foodCostPct:    33,
  laborCostPct:   27,
  fixedExpenses:  120000,
};
const EMPTY_ENTRY = {
  date: TODAY_STR, sales: "", deliveries: "", other_income: "",
  supplier_payments: {}, payroll: "", other_expense: "", notes: "",
};

// ─── Helpers ──────────────────────────────────────────────────────────────────
const fmt = n => new Intl.NumberFormat("he-IL", { style:"currency", currency:"ILS", maximumFractionDigits:0 }).format(n||0);
const fmtPct = n => `${Number(n).toFixed(1)}%`;
const getDateDOW = dateStr => { const [y,m,d]=dateStr.split("-").map(Number); return new Date(y,m-1,d).getDay(); };
const suppliersOnDay = (dow, sups=[]) => sups.filter(s => s.days.includes(dow));
const fcColor = (v, t) => v > t+3 ? "#EF4444" : v > t ? "#F59E0B" : "#22C55E";

function calcMetrics(entries, fixedList, cfg={}) {
  const rentPct    = cfg.rentPct    ?? RENT_PCT;
  const royaltyPct = cfg.royaltyPct ?? ROYALTY_PCT;
  const totalSales = entries.reduce((a,e)=>a+(Number(e.sales)||0)+(Number(e.deliveries)||0)+(Number(e.other_income)||0),0);
  const totalPayroll = entries.reduce((a,e)=>a+(Number(e.payroll)||0),0);
  const totalOtherExpense = entries.reduce((a,e)=>a+(Number(e.other_expense)||0),0);
  const supplierTotals = {};
  (cfg.suppliers||[]).forEach(s => { supplierTotals[s.id]=0; });
  entries.forEach(e => {
    if (e.supplier_payments) Object.entries(e.supplier_payments).forEach(([sid,amt])=>{
      supplierTotals[sid]=(supplierTotals[sid]||0)+(Number(amt)||0);
    });
  });
  const totalFood = Object.values(supplierTotals).reduce((a,b)=>a+b,0);
  const resolvedFixed = fixedList.map(f => {
    if (f.rentPct) {
      if(cfg.rentType==="fixed") return {...f, amount: cfg.rentFixed||0};
      return {...f, amount: Math.round(totalSales * rentPct / 100)};
    }
    if (f.royaltyPct) return {...f, amount: Math.round(totalSales * royaltyPct / 100)};
    return f;
  });
  const TOTAL_FIXED = resolvedFixed.reduce((a,b)=>a+b.amount,0);
  const fixedSoFar = resolvedFixed.filter(f=>f.dueDay<=DAY_OF_MONTH).reduce((a,b)=>a+b.amount,0);
  const totalExpenses = totalFood+totalPayroll+totalOtherExpense+fixedSoFar;
  const lc = totalSales-totalExpenses;
  const fc = totalSales-totalFood-totalPayroll-totalOtherExpense-TOTAL_FIXED;
  const foodCostPct = totalSales>0?(totalFood/totalSales)*100:0;
  const dailyAvg = DAY_OF_MONTH>0?lc/DAY_OF_MONTH:0;
  const forecast = lc+(dailyAvg*(DAYS_IN_MONTH-DAY_OF_MONTH))-(TOTAL_FIXED-fixedSoFar);
  return { totalSales, totalPayroll, totalOtherExpense, totalFood, fixedSoFar, totalExpenses, lc, fc, foodCostPct, forecast, dailyAvg, resolvedFixed, TOTAL_FIXED, supplierTotals };
}

function buildChart(entries) {
  const byDay={};
  entries.forEach(e=>{
    const d=parseInt(e.date.split("-")[2]);
    if(!byDay[d]) byDay[d]={income:0,expense:0};
    byDay[d].income+=(Number(e.sales)||0)+(Number(e.deliveries)||0)+(Number(e.other_income)||0);
    const s=e.supplier_payments?Object.values(e.supplier_payments).reduce((a,b)=>a+(Number(b)||0),0):0;
    byDay[d].expense+=s+(Number(e.payroll)||0)+(Number(e.other_expense)||0);
  });
  let running=0;
  return Array.from({length:DAY_OF_MONTH},(_,i)=>{
    const d=i+1;
    running+=(byDay[d]?.income||0)-(byDay[d]?.expense||0);
    return {day:d, הכנסות:byDay[d]?.income||0, הוצאות:byDay[d]?.expense||0, יתרה:running};
  });
}


// ─── Login Screen ─────────────────────────────────────────────────────────────
const ROLES = {
  super_owner: { label:"בעלים ראשי",  color:"#7C3AED", bg:"#F5F3FF" },
  owner:       { label:"בעלים",        color:"#2563EB", bg:"#EFF6FF" },
  manager:     { label:"מנהל מסעדה",  color:"#0891B2", bg:"#ECFEFF" },
  staff:       { label:"אחמש",         color:"#6B7280", bg:"#F9FAFB" },
};

function LoginScreen({ onLogin, users }) {
  const [username, setUsername] = useState("");
  const [password, setPassword] = useState("");
  const [err, setErr]           = useState(false);
  const [showPass, setShowPass] = useState(false);

  const tryLogin = () => {
    const u = users.find(u => u.username===username.trim() && u.password===password);
    if(u){ setErr(false); onLogin(u); }
    else { setErr(true); setPassword(""); }
  };

  const L = {
    root:{minHeight:"100vh",background:"#F1F5F9",display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",padding:"24px",fontFamily:"inherit",direction:"rtl"},
    box:{background:"#FFFFFF",borderRadius:20,padding:"32px 28px",width:"100%",maxWidth:380,boxShadow:"0 4px 24px #0000001A",border:"1px solid #E5E7EB"},
    logo:{textAlign:"center",marginBottom:28},
    logoIcon:{fontSize:48,marginBottom:8},
    logoTitle:{fontSize:22,fontWeight:900,color:"#111827",margin:0},
    logoSub:{fontSize:13,color:"#9CA3AF",marginTop:4},
    lbl:{fontSize:13,color:"#6B7280",marginBottom:6,display:"block",fontWeight:600},
    inp:{width:"100%",border:"1px solid #D1D5DB",borderRadius:10,padding:"13px 14px",color:"#111827",fontSize:15,fontFamily:"inherit",outline:"none",boxSizing:"border-box",marginBottom:14,background:"#FFFFFF"},
    inpFocus:{borderColor:"#2563EB"},
    passWrap:{position:"relative",marginBottom:14},
    passInp:{width:"100%",border:"1px solid #D1D5DB",borderRadius:10,padding:"13px 40px 13px 14px",color:"#111827",fontSize:15,fontFamily:"inherit",outline:"none",boxSizing:"border-box",background:"#FFFFFF"},
    eyeBtn:{position:"absolute",left:12,top:"50%",transform:"translateY(-50%)",background:"none",border:"none",cursor:"pointer",color:"#9CA3AF",fontSize:18,padding:4},
    btn:{width:"100%",padding:"15px",background:"#2563EB",border:"none",borderRadius:12,color:"#FFFFFF",fontWeight:800,fontSize:16,cursor:"pointer",fontFamily:"inherit",letterSpacing:0.2},
    err:{color:"#EF4444",fontSize:13,textAlign:"center",marginBottom:12,fontWeight:600},
    foot:{textAlign:"center",marginTop:20,fontSize:12,color:"#9CA3AF"},
  };

  return (
    <div style={L.root}>
      <div style={L.box}>
        <div style={L.logo}>
          <div style={L.logoIcon}>📊</div>
          <h1 style={L.logoTitle}>לוח בקרה</h1>
          <p style={L.logoSub}>מערכת ניהול מסעדות</p>
        </div>
        <label style={L.lbl}>שם משתמש</label>
        <input style={L.inp} placeholder="username" value={username}
          onChange={e=>{setUsername(e.target.value);setErr(false);}}
          onKeyDown={e=>e.key==="Enter"&&tryLogin()}
          autoCapitalize="none" autoCorrect="off"/>
        <label style={L.lbl}>סיסמה</label>
        <div style={L.passWrap}>
          <input style={L.passInp} type={showPass?"text":"password"} placeholder="••••••"
            value={password} onChange={e=>{setPassword(e.target.value);setErr(false);}}
            onKeyDown={e=>e.key==="Enter"&&tryLogin()}/>
          <button style={L.eyeBtn} onClick={()=>setShowPass(p=>!p)}>{showPass?"🙈":"👁"}</button>
        </div>
        {err && <div style={L.err}>שם משתמש או סיסמה שגויים</div>}
        <button style={L.btn} onClick={tryLogin}>כניסה</button>
        <div style={L.foot}>גרסת פיילוט · כל הזכויות שמורות</div>
      </div>
    </div>
  );
}

// ─── User Management Panel ────────────────────────────────────────────────────
function UserManagement({ users, saveUsers }) {
  const [showAdd, setShowAdd] = useState(false);
  const [editId,  setEditId]  = useState(null);
  const [form, setForm] = useState({name:"",username:"",password:"",role:"manager"});
  const [err,  setErr]  = useState("");

  const resetForm = () => { setForm({name:"",username:"",password:"",role:"manager"}); setErr(""); setShowAdd(false); setEditId(null); };

  const save = () => {
    if(!form.name.trim()||!form.username.trim()||(!editId&&!form.password)) return setErr("יש למלא שם, שם משתמש וסיסמה");
    if(users.find(u=>u.username===form.username.trim()&&u.id!==editId)) return setErr("שם משתמש כבר קיים");
    if(editId) {
      saveUsers(users.map(u=>u.id===editId?{...u,...form,password:form.password||u.password}:u));
    } else {
      saveUsers([...users,{id:Date.now(),...form,username:form.username.trim()}]);
    }
    resetForm();
  };

  const startEdit = (u) => { setEditId(u.id); setForm({name:u.name,username:u.username,password:"",role:u.role}); setShowAdd(true); };
  const deleteUser = (id) => { if(users.find(u=>u.id===id)?.role==="super_owner") return; saveUsers(users.filter(u=>u.id!==id)); };

  const UM = {
    wrap:{},
    card:{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:14,padding:"14px 16px",marginBottom:8,display:"flex",alignItems:"center",gap:12,boxShadow:"0 1px 3px #0000000A"},
    roleBadge:{fontSize:11,fontWeight:700,padding:"3px 10px",borderRadius:20},
    addForm:{background:"#F9FAFB",border:"1px solid #E5E7EB",borderRadius:14,padding:"18px",marginBottom:12},
    lbl:{fontSize:13,color:"#6B7280",marginBottom:5,display:"block",fontWeight:600},
    inp:{width:"100%",border:"1px solid #D1D5DB",borderRadius:9,padding:"11px 13px",color:"#111827",fontSize:14,fontFamily:"inherit",outline:"none",boxSizing:"border-box",marginBottom:10,background:"#FFFFFF"},
    sel:{width:"100%",border:"1px solid #D1D5DB",borderRadius:9,padding:"11px 13px",color:"#111827",fontSize:14,fontFamily:"inherit",outline:"none",boxSizing:"border-box",marginBottom:10,background:"#FFFFFF"},
    saveBtn:{flex:1,padding:"12px",background:"#2563EB",border:"none",borderRadius:10,color:"#FFFFFF",fontWeight:700,fontSize:14,cursor:"pointer",fontFamily:"inherit"},
    cancelBtn:{padding:"12px 16px",background:"#F1F5F9",border:"1px solid #E5E7EB",borderRadius:10,color:"#6B7280",fontWeight:600,fontSize:14,cursor:"pointer",fontFamily:"inherit"},
    addBtn:{width:"100%",padding:"13px",background:"#EFF6FF",border:"1px solid #BFDBFE",borderRadius:12,color:"#2563EB",fontWeight:700,fontSize:14,cursor:"pointer",fontFamily:"inherit",marginTop:4},
    delBtn:{background:"none",border:"none",color:"#D1D5DB",cursor:"pointer",fontSize:18,padding:"4px 6px"},
    editBtn:{background:"#F1F5F9",border:"1px solid #E5E7EB",borderRadius:8,padding:"5px 10px",color:"#6B7280",cursor:"pointer",fontFamily:"inherit",fontSize:12,fontWeight:600},
    err:{color:"#EF4444",fontSize:12,marginBottom:8,fontWeight:600},
  };

  return (
    <div style={UM.wrap}>
      {/* User list */}
      {users.map(u=>(
        <div key={u.id} style={UM.card}>
          <div style={{flex:1}}>
            <div style={{fontWeight:700,color:"#111827",fontSize:14}}>{u.name}</div>
            <div style={{fontSize:12,color:"#9CA3AF",marginTop:2}}>@{u.username}</div>
          </div>
          <span style={{...UM.roleBadge,color:ROLES[u.role]?.color||"#6B7280",background:ROLES[u.role]?.bg||"#F9FAFB"}}>
            {ROLES[u.role]?.label||u.role}
          </span>
          <button style={UM.editBtn} onClick={()=>startEdit(u)}>עריכה</button>
          {u.role!=="super_owner" && <button style={UM.delBtn} onClick={()=>deleteUser(u.id)}>✕</button>}
        </div>
      ))}

      {/* Add/Edit form */}
      {showAdd ? (
        <div style={UM.addForm}>
          <div style={{fontWeight:700,color:"#111827",fontSize:15,marginBottom:14}}>{editId?"עריכת משתמש":"הוספת משתמש"}</div>
          {err && <div style={UM.err}>{err}</div>}
          <label style={UM.lbl}>שם מלא</label>
          <input style={UM.inp} placeholder="ישראל ישראלי" value={form.name} onChange={e=>setForm(f=>({...f,name:e.target.value}))}/>
          <label style={UM.lbl}>שם משתמש</label>
          <input style={UM.inp} placeholder="username" autoCapitalize="none" value={form.username} onChange={e=>setForm(f=>({...f,username:e.target.value}))}/>
          <label style={UM.lbl}>{editId?"סיסמה חדשה (ריק = לא לשנות)":"סיסמה"}</label>
          <input style={UM.inp} type="password" placeholder="••••••" value={form.password} onChange={e=>setForm(f=>({...f,password:e.target.value}))}/>
          <label style={UM.lbl}>תפקיד</label>
          <select style={UM.sel} value={form.role} onChange={e=>setForm(f=>({...f,role:e.target.value}))}>
            <option value="owner">בעלים — גישה מלאה לכל</option>
            <option value="manager">מנהל מסעדה — לוח בקרה מלא</option>
            <option value="staff">אחמש — צ׳קליסט משמרות בלבד</option>
          </select>
          <div style={{display:"flex",gap:8,marginTop:4}}>
            <button style={UM.saveBtn} onClick={save}>שמור</button>
            <button style={UM.cancelBtn} onClick={resetForm}>ביטול</button>
          </div>
        </div>
      ) : (
        <button style={UM.addBtn} onClick={()=>{setShowAdd(true);setEditId(null);}}>+ הוסף משתמש</button>
      )}
    </div>
  );
}

// ─── Setup Wizard ─────────────────────────────────────────────────────────────
const DOW_LABELS = ["א׳","ב׳","ג׳","ד׳","ה׳","ו׳","ש׳"];
const DOW_FULL   = ["ראשון","שני","שלישי","רביעי","חמישי","שישי","שבת"];

function SetupWizard({ initial, initialSuppliers, initialFixed, onComplete, onCancel }) {
  const [step, setStep] = useState(1);
  // Step 1 — פרטי עסק
  const [bizName,      setBizName]      = useState(initial.businessName || "");
  const [rentType,     setRentType]     = useState(initial.rentType || "pct"); // "pct" | "fixed"
  const [rentPct,      setRentPct]      = useState(initial.rentPct || "");
  const [rentFixed,    setRentFixed]    = useState(initial.rentFixed || "");
  const [hasRoyalty,   setHasRoyalty]   = useState(initial.hasRoyalty || false);
  const [royaltyPct,   setRoyaltyPct]   = useState(initial.royaltyPct || "");

  // Step 2 — יעדים
  const [tFood,  setTFood]  = useState(initial.targets?.foodCostPct  || 33);
  const [tLabor, setTLabor] = useState(initial.targets?.laborCostPct || 27);
  const [tGrowth,setTGrowth]= useState(initial.targets?.salesGrowthPct || 5);

  // Step 3 — ספקים
  const [suppliers, setSuppliers] = useState(
    initialSuppliers.length > 0 ? initialSuppliers :
    [{ id: Date.now().toString(), name: "", category: "כללי", days: [] }]
  );
  const [newSupName, setNewSupName] = useState("");
  const [newSupCat,  setNewSupCat]  = useState("כללי");
  const [newSupDays, setNewSupDays] = useState([]);

  // Step 4 — קבועות
  const [fixedList, setFixedList] = useState(initialFixed);

  const W = {
    root:{position:"fixed",inset:0,background:"#F1F5F9",overflowY:"auto",zIndex:1000,fontFamily:"inherit",direction:"rtl"},
    wrap:{maxWidth:480,margin:"0 auto",padding:"24px 20px 80px"},
    header:{textAlign:"center",padding:"32px 0 28px"},
    step:{fontSize:12,color:"#9CA3AF",marginBottom:8,fontWeight:600,letterSpacing:1},
    progress:{height:3,background:"#F1F5F9",borderRadius:2,marginBottom:32,overflow:"hidden"},
    bar:{height:"100%",background:"#2563EB",borderRadius:2,transition:"width 0.4s"},
    title:{fontSize:22,fontWeight:900,color:"#111827",margin:"0 0 6px"},
    sub:{fontSize:14,color:"#9CA3AF",margin:0},
    card:{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:16,padding:"18px",marginBottom:12,boxShadow:"0 1px 3px #0000000A"},
    lbl:{fontSize:13,color:"#6B7280",marginBottom:6,display:"block",fontWeight:500},
    inp:{width:"100%",background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:10,padding:"12px 14px",color:"#111827",fontSize:15,fontFamily:"inherit",outline:"none",boxSizing:"border-box"},
    inpSm:{width:"80px",background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:10,padding:"11px 12px",color:"#111827",fontSize:15,fontFamily:"inherit",outline:"none",textAlign:"center"},
    row:{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10},
    rowLabel:{fontSize:14,color:"#111827",fontWeight:500},
    rowSub:{fontSize:12,color:"#9CA3AF"},
    bigBtn:{width:"100%",padding:"18px",background:"#2563EB",border:"none",borderRadius:14,color:"#0A0A0A",fontWeight:800,fontSize:16,cursor:"pointer",fontFamily:"inherit",marginTop:8},
    outBtn:{width:"100%",padding:"14px",background:"transparent",border:"1px solid #D1D5DB",borderRadius:14,color:"#6B7280",fontWeight:600,fontSize:14,cursor:"pointer",fontFamily:"inherit",marginTop:8},
    dayBtn:{width:36,height:36,borderRadius:8,border:"1px solid #D1D5DB",background:"#F8FAFC",color:"#6B7280",cursor:"pointer",fontFamily:"inherit",fontSize:13,fontWeight:700,display:"flex",alignItems:"center",justifyContent:"center"},
    dayBtnA:{background:"#EFF6FF",border:"1px solid #BFDBFE",color:"#2563EB"},
    supRow:{display:"flex",alignItems:"center",gap:8,padding:"10px 14px",background:"#F8FAFC",borderRadius:10,marginBottom:6},
    delBtn:{background:"none",border:"none",color:"#9CA3AF",cursor:"pointer",fontSize:16,padding:"2px 6px",fontFamily:"inherit"},
    toggle:{width:44,height:24,borderRadius:12,border:"none",cursor:"pointer",position:"relative",flexShrink:0,transition:"background 0.2s"},
    toggleKnob:{position:"absolute",top:3,width:18,height:18,borderRadius:"50%",background:"#F5F5F5",transition:"left 0.2s"},
  };

  const toggleDay = (d) => setNewSupDays(prev => prev.includes(d) ? prev.filter(x=>x!==d) : [...prev, d]);

  const addSupplier = () => {
    if(!newSupName.trim()) return;
    setSuppliers(prev => [...prev, { id: Date.now().toString(), name: newSupName.trim(), category: newSupCat, days: [...newSupDays] }]);
    setNewSupName(""); setNewSupCat("כללי"); setNewSupDays([]);
  };

  const removeSupplier = (id) => setSuppliers(prev => prev.filter(s=>s.id!==id));

  const updateFixed = (id, field, val) => setFixedList(prev => prev.map(f => f.id===id ? {...f, [field]:field==="amount"?Number(val)||0:val} : f));

  // Step 5 — owner account
  const [ownerName,     setOwnerName]     = useState("");
  const [ownerUsername, setOwnerUsername] = useState("");
  const [ownerPassword, setOwnerPassword] = useState("");
  const [ownerPass2,    setOwnerPass2]    = useState("");
  const [ownerErr,      setOwnerErr]      = useState("");

  const TOTAL_STEPS = 5;

  const finish = () => {
    if(!ownerName.trim()||!ownerUsername.trim()||!ownerPassword) return setOwnerErr("יש למלא את כל השדות");
    if(ownerPassword!==ownerPass2) return setOwnerErr("הסיסמאות אינן תואמות");
    setOwnerErr("");
    const cfg = {
      businessName: bizName.trim() || "המסעדה שלי",
      rentType,
      rentPct:   rentType==="pct"   ? Number(rentPct)||0   : 0,
      rentFixed: rentType==="fixed" ? Number(rentFixed)||0 : 0,
      hasRoyalty,
      royaltyPct: hasRoyalty ? Number(royaltyPct)||0 : 0,
      targets: { salesGrowthPct:Number(tGrowth)||5, foodCostPct:Number(tFood)||33, laborCostPct:Number(tLabor)||27 }
    };
    const updatedFixed = fixedList.map(f => {
      if(f.rentPct) return {...f, name:`שכר דירה (${cfg.rentPct}% ממחזור)`};
      if(f.royaltyPct) return hasRoyalty ? {...f, name:`תמלוגים (${cfg.royaltyPct}% ממחזור)`} : {...f, amount:0};
      return f;
    });
    const firstOwner = { name:ownerName.trim(), username:ownerUsername.trim(), password:ownerPassword };
    onComplete(cfg, suppliers.filter(s=>s.name), updatedFixed, firstOwner);
  };

  return (
    <div style={W.root}>
      <div style={W.wrap}>
        <div style={W.header}>
          <div style={W.step}>שלב {step} מתוך {TOTAL_STEPS}</div>
          <div style={W.progress}><div style={{...W.bar, width:`${(step/TOTAL_STEPS)*100}%`}}/></div>
          {step===1 && <><h2 style={W.title}>ברוכים הבאים 👋</h2><p style={W.sub}>נגדיר את העסק שלך — לוקח 3 דקות</p></>}
          {step===2 && <><h2 style={W.title}>יעדים עסקיים 🎯</h2><p style={W.sub}>מה אתה מכוון להשיג?</p></>}
          {step===3 && <><h2 style={W.title}>רשימת ספקים 🏭</h2><p style={W.sub}>הוסף ספקים וימי אספקה</p></>}
          {step===4 && <><h2 style={W.title}>הוצאות קבועות 🔒</h2><p style={W.sub}>סכומים חודשיים קבועים</p></>}
          {step===5 && <><h2 style={W.title}>יצירת חשבון 🔐</h2><p style={W.sub}>פרטי כניסה לבעלים הראשי</p></>}
        </div>

        {/* ── STEP 1 ── */}
        {step===1 && (
          <>
            <div style={W.card}>
              <label style={W.lbl}>שם העסק</label>
              <input style={W.inp} placeholder="למשל: קפה ירושלמי" value={bizName} onChange={e=>setBizName(e.target.value)}/>
            </div>
            <div style={W.card}>
              <label style={W.lbl}>שכר דירה</label>
              {/* toggle: % מחזור / קבוע */}
              <div style={{display:"flex",gap:6,marginBottom:14}}>
                {[["pct","% ממחזור"],["fixed","סכום קבוע"]].map(([t,l])=>(
                  <button key={t} style={{flex:1,padding:"10px",borderRadius:10,border:"1px solid",cursor:"pointer",fontFamily:"inherit",fontSize:13,fontWeight:700,
                    background:rentType===t?"#22C55E15":"#0A0A0A",
                    borderColor:rentType===t?"#22C55E40":"#2A2A2A",
                    color:rentType===t?"#22C55E":"#737373"}}
                    onClick={()=>setRentType(t)}>{l}</button>
                ))}
              </div>
              {rentType==="pct" ? (
                <div style={{display:"flex",alignItems:"center",gap:10}}>
                  <input style={W.inpSm} type="number" placeholder="0" value={rentPct} onChange={e=>setRentPct(e.target.value)}/>
                  <span style={{color:"#9CA3AF",fontSize:14}}>% מההכנסות החודשיות</span>
                </div>
              ) : (
                <div style={{display:"flex",alignItems:"center",gap:10}}>
                  <input style={{...W.inpSm,width:110}} type="number" placeholder="0" value={rentFixed} onChange={e=>setRentFixed(e.target.value)}/>
                  <span style={{color:"#9CA3AF",fontSize:14}}>₪ בחודש</span>
                </div>
              )}
            </div>
            <div style={W.card}>
              <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:hasRoyalty?14:0}}>
                <div>
                  <div style={{fontSize:14,color:"#111827",fontWeight:600}}>תמלוגים לרשת</div>
                  <div style={{fontSize:12,color:"#9CA3AF",marginTop:2}}>רלוונטי לזיכיון / רשת</div>
                </div>
                <button style={{...W.toggle, background:hasRoyalty?"#22C55E":"#2A2A2A"}} onClick={()=>setHasRoyalty(p=>!p)}>
                  <div style={{...W.toggleKnob, left:hasRoyalty?23:3}}/>
                </button>
              </div>
              {hasRoyalty && (
                <div style={{display:"flex",alignItems:"center",gap:10}}>
                  <input style={W.inpSm} type="number" placeholder="0" value={royaltyPct} onChange={e=>setRoyaltyPct(e.target.value)}/>
                  <span style={{color:"#9CA3AF",fontSize:14}}>% ממחזור</span>
                </div>
              )}
            </div>
            <button style={W.bigBtn} onClick={()=>setStep(2)}>המשך ←</button>
            {onCancel && <button style={W.outBtn} onClick={onCancel}>ביטול</button>}
          </>
        )}

        {/* ── STEP 2 ── */}
        {step===2 && (
          <>
            {[
              {label:"יעד פוד קוסט",sub:"% מהמחזור — סטנדרט ענפי 28-35%",val:tFood,set:setTFood,color:"#22C55E"},
              {label:"יעד לייבור",sub:"% מהמחזור — סטנדרט ענפי 25-30%",val:tLabor,set:setTLabor,color:"#F59E0B"},
              {label:"יעד צמיחה",sub:"% גידול מול שנה שעברה",val:tGrowth,set:setTGrowth,color:"#6B7280"},
            ].map(({label,sub,val,set,color})=>(
              <div key={label} style={W.card}>
                <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
                  <div>
                    <div style={{fontSize:14,color:"#111827",fontWeight:600}}>{label}</div>
                    <div style={{fontSize:11,color:"#9CA3AF",marginTop:2}}>{sub}</div>
                  </div>
                  <div style={{display:"flex",alignItems:"center",gap:8}}>
                    <button style={{...W.dayBtn,width:32,height:32,fontSize:16}} onClick={()=>set(v=>Math.max(0,Number(v)-1))}>−</button>
                    <span style={{fontSize:20,fontWeight:900,color,minWidth:42,textAlign:"center"}}>{val}%</span>
                    <button style={{...W.dayBtn,width:32,height:32,fontSize:16}} onClick={()=>set(v=>Number(v)+1)}>+</button>
                  </div>
                </div>
              </div>
            ))}
            <button style={W.bigBtn} onClick={()=>setStep(3)}>המשך ←</button>
            <button style={W.outBtn} onClick={()=>setStep(1)}>→ חזרה</button>
          </>
        )}

        {/* ── STEP 3 ── */}
        {step===3 && (
          <>
            {/* רשימת ספקים קיימים */}
            {suppliers.filter(s=>s.name).map(sup=>(
              <div key={sup.id} style={W.supRow}>
                <button style={W.delBtn} onClick={()=>removeSupplier(sup.id)}>✕</button>
                <div style={{flex:1}}>
                  <div style={{fontSize:14,color:"#111827",fontWeight:600}}>{sup.name}</div>
                  <div style={{fontSize:11,color:"#9CA3AF",marginTop:1}}>
                    {sup.category} · {sup.days.length>0 ? sup.days.map(d=>DOW_LABELS[d]).join(" ") : "ללא ימים קבועים"}
                  </div>
                </div>
              </div>
            ))}

            {/* הוספת ספק */}
            <div style={{...W.card,marginTop:8}}>
              <label style={W.lbl}>שם ספק חדש</label>
              <input style={{...W.inp,marginBottom:12}} placeholder="למשל: תנובה" value={newSupName} onChange={e=>setNewSupName(e.target.value)}/>
              <label style={W.lbl}>קטגוריה</label>
              <select style={{...W.inp,marginBottom:12}} value={newSupCat} onChange={e=>setNewSupCat(e.target.value)}>
                {["כללי","ירקות","בשר","חלב","מאפים","שתייה","ביצים","דגים","קפה","סלטים","כבושים"].map(c=><option key={c}>{c}</option>)}
              </select>
              <label style={W.lbl}>ימי אספקה</label>
              <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap"}}>
                {DOW_LABELS.map((d,i)=>(
                  <button key={i} style={{...W.dayBtn,...(newSupDays.includes(i)?W.dayBtnA:{})}} onClick={()=>toggleDay(i)}>{d}</button>
                ))}
              </div>
              <button style={{...W.bigBtn,marginTop:0,background:newSupName.trim()?"#22C55E":"#1C1C1C",color:newSupName.trim()?"#0A0A0A":"#525252"}}
                onClick={addSupplier}>+ הוסף ספק</button>
            </div>

            {suppliers.filter(s=>s.name).length===0 && (
              <p style={{color:"#9CA3AF",fontSize:13,textAlign:"center",marginTop:8}}>אפשר להוסיף ספקים גם אחרי ההגדרה</p>
            )}
            <button style={W.bigBtn} onClick={()=>setStep(4)}>המשך ←</button>
            <button style={W.outBtn} onClick={()=>setStep(2)}>→ חזרה</button>
          </>
        )}

        {/* ── STEP 4 ── */}
        {step===4 && (
          <>
            <p style={{color:"#9CA3AF",fontSize:13,marginBottom:16,textAlign:"center"}}>הזן סכומים חודשיים קבועים — אפס = לא רלוונטי</p>
            {fixedList.filter(f=>!f.rentPct&&!f.royaltyPct).map(f=>(
              <div key={f.id} style={{...W.row,...{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:12,padding:"12px 14px",marginBottom:8}}}>
                <div>
                  <div style={W.rowLabel}>{f.name}</div>
                </div>
                <div style={{display:"flex",alignItems:"center",gap:6}}>
                  <input style={{...W.inpSm,width:90}} type="number" placeholder="0" value={f.amount||""} onChange={e=>updateFixed(f.id,"amount",e.target.value)}/>
                  <span style={{color:"#9CA3AF",fontSize:12}}>₪</span>
                </div>
              </div>
            ))}
            <div style={{background:"#FFFFFF",border:"1px solid #22C55E25",borderRadius:12,padding:"14px",marginTop:8,marginBottom:16}}>
              <div style={{display:"flex",justifyContent:"space-between"}}>
                <span style={{color:"#6B7280",fontSize:13}}>סה״כ קבועות חודשיות</span>
                <span style={{color:"#111827",fontWeight:800,fontSize:15}}>
                  ₪{fixedList.filter(f=>!f.rentPct&&!f.royaltyPct).reduce((a,f)=>a+(Number(f.amount)||0),0).toLocaleString()}
                </span>
              </div>
            </div>
            <button style={W.bigBtn} onClick={()=>setStep(5)}>המשך ←</button>
            <button style={W.outBtn} onClick={()=>setStep(3)}>→ חזרה</button>
          </>
        )}
        {/* ── STEP 5 ── */}
        {step===5 && (
          <>
            <div style={W.card}>
              <label style={W.lbl}>שם מלא של הבעלים</label>
              <input style={{...W.inp,marginBottom:12}} placeholder="ישראל ישראלי" value={ownerName} onChange={e=>setOwnerName(e.target.value)}/>
              <label style={W.lbl}>שם משתמש לכניסה</label>
              <input style={{...W.inp,marginBottom:12}} placeholder="username" autoCapitalize="none" value={ownerUsername} onChange={e=>setOwnerUsername(e.target.value)}/>
              <label style={W.lbl}>סיסמה</label>
              <input style={{...W.inp,marginBottom:12}} type="password" placeholder="לפחות 4 תווים" value={ownerPassword} onChange={e=>setOwnerPassword(e.target.value)}/>
              <label style={W.lbl}>אימות סיסמה</label>
              <input style={{...W.inp,marginBottom:0}} type="password" placeholder="הכנס שוב" value={ownerPass2} onChange={e=>setOwnerPass2(e.target.value)}/>
            </div>
            {ownerErr && <p style={{color:"#EF4444",fontSize:13,textAlign:"center",margin:"0 0 12px",fontWeight:600}}>{ownerErr}</p>}
            <button style={W.bigBtn} onClick={finish}>✅ סיום — כניסה ללוח הבקרה</button>
            <button style={W.outBtn} onClick={()=>setStep(4)}>→ חזרה</button>
          </>
        )}
      </div>
    </div>
  );
}

// ─── Main ─────────────────────────────────────────────────────────────────────
export default function PilotDashboard() {
  const [entries, setEntries] = useState([]);
  const [screen, setScreen] = useState("dashboard");
  const [form, setForm] = useState({...EMPTY_ENTRY});
  const [editingId, setEditingId] = useState(null);
  const [fixedList, setFixedList] = useState(FIXED_EXPENSES_DEFAULT);
  const [lastYear, setLastYear] = useState(LAST_YEAR_2025);
  const [saved, setSaved] = useState(false);
  const [loaded, setLoaded] = useState(false);
  const [fcTab, setFcTab] = useState("summary");
  // ── הרשאות: null = בעלים, { name, role:"manager", permissions:[] } = אחמש מחובר
  const [currentUser, setCurrentUser] = useState(null);
  const [masterTasks, setMasterTasks] = useState([]);
  const [loggedInUser, setLoggedInUser] = useState(null);
  const [appUsers, setAppUsers]     = useState([]);
  const [setupDone, setSetupDone] = useState(false);
  const [showSetup, setShowSetup] = useState(false);
  const [businessConfig, setBusinessConfig] = useState({
    businessName: "",
    rentPct: 0, royaltyPct: 0, hasRoyalty: false,
    targets: { salesGrowthPct:5, foodCostPct:33, laborCostPct:27 }
  });
  const [suppliers, setSuppliers] = useState([]);

  useEffect(()=>{
    (async()=>{
      try {
        const r = await window.storage.get("pilot-v3-entries");
        if(r) setEntries(JSON.parse(r.value));
        const rf = await window.storage.get("pilot-v3-fixed");
        if(rf) {
          let loaded = JSON.parse(rf.value);
          // migration: וודא שפריטים קריטיים קיימים
          const REQUIRED = [
            { id:2,  name:"שכר דירה (6.8% ממחזור)",    amount:0, dueDay:1, rentPct:true,  royaltyPct:false },
            { id:18, name:"תמלוגים לרשת (13% ממחזור)", amount:0, dueDay:1, rentPct:false, royaltyPct:true  },
          ];
          REQUIRED.forEach(req => {
            if (!loaded.find(f => f.id === req.id)) {
              loaded = [req, ...loaded];
            }
          });
          setFixedList(loaded);
        }
        const rly = await window.storage.get("pilot-v3-lastyear");
        if(rly) setLastYear(JSON.parse(rly.value));
        // else keep LAST_YEAR_2025 default
        const rt = await window.storage.get("shift-tasks", true);
        if(rt) setMasterTasks(JSON.parse(rt.value));
        const rbc = await window.storage.get("biz-config");
        if(rbc){ setBusinessConfig(JSON.parse(rbc.value)); setSetupDone(true); }
        const rsp = await window.storage.get("biz-suppliers");
        if(rsp) setSuppliers(JSON.parse(rsp.value));
        const rau = await window.storage.get("app-users");
        if(rau) {
          const users = JSON.parse(rau.value);
          setAppUsers(users);
          // שחזור session שמור
          try {
            const saved = localStorage.getItem("marjin-session");
            if(saved) {
              const s = JSON.parse(saved);
              const valid = users.find(u => u.id===s.id && u.password===s.password);
              if(valid) setLoggedInUser(valid);
            }
          } catch(_){}
        }
      } catch(_){}
      setLoaded(true);
    })();
  },[]);

  const persist = async (e, f) => {
    try {
      await window.storage.set("pilot-v3-entries", JSON.stringify(e));
      if(f) await window.storage.set("pilot-v3-fixed", JSON.stringify(f));
    } catch(_){}
  };
  const saveLastYear = async (ly) => {
    setLastYear(ly);
    try { await window.storage.set("pilot-v3-lastyear", JSON.stringify(ly)); } catch(_){}
  };
  const saveBusinessConfig = async (cfg) => {
    setBusinessConfig(cfg);
    try { await window.storage.set("biz-config", JSON.stringify(cfg)); } catch(_){}
  };
  const saveSuppliers = async (sups) => {
    setSuppliers(sups);
    try { await window.storage.set("biz-suppliers", JSON.stringify(sups)); } catch(_){}
  };
  const completeSetup = async (cfg, sups, firstOwner) => {
    await saveBusinessConfig(cfg);
    await saveSuppliers(sups);
    if(firstOwner) {
      const users = [{id:Date.now(), ...firstOwner, role:"super_owner"}];
      setAppUsers(users);
      try { await window.storage.set("app-users", JSON.stringify(users)); } catch(_){}
      setLoggedInUser(users[0]);
    }
    setSetupDone(true);
    setShowSetup(false);
  };
  const saveAppUsers = async (users) => {
    setAppUsers(users);
    try { await window.storage.set("app-users", JSON.stringify(users)); } catch(_){}
  };
  const saveMasterTasks = async (t) => {
    setMasterTasks(t);
    try { await window.storage.set("shift-tasks", JSON.stringify(t), true); } catch(_){}
  };

  const setSupPay = (sid, val) => setForm(f=>({...f, supplier_payments:{...f.supplier_payments,[sid]:val}}));

  const saveEntry = () => {
    let updated = editingId!==null
      ? entries.map((e,i)=>i===editingId?{...form}:e)
      : [...entries,{...form}];
    updated.sort((a,b)=>a.date.localeCompare(b.date));
    setEntries(updated); persist(updated,null);
    setForm({...EMPTY_ENTRY}); setEditingId(null); setSaved(true);
    setTimeout(()=>{setSaved(false);setScreen("dashboard");},1100);
  };

  const deleteEntry = i => { const u=entries.filter((_,idx)=>idx!==i); setEntries(u); persist(u,null); };

  const metrics = calcMetrics(entries, fixedList, {...businessConfig, suppliers});
  const chart = buildChart(entries);
  const todayEntry = entries.find(e=>e.date===TODAY_STR);
  const monthLabel = TODAY.toLocaleDateString("he-IL",{month:"long",year:"numeric"});

  // Supplier alerts
  const supplierAlerts = [];
  for(let d=1; d<=DAY_OF_MONTH; d++){
    const ds=`${YEAR}-${MONTH_STR}-${String(d).padStart(2,"0")}`;
    const entry=entries.find(e=>e.date===ds);
    const dow=getDateDOW(ds);
    if(dow===6) continue; // שבת — לא עובדים
    suppliersOnDay(dow, suppliers).forEach(sup=>{
      const paid=Number(entry?.supplier_payments?.[sup.id]||0);
      if(!paid) supplierAlerts.push({date:ds,day:d,dow,supplier:sup});
    });
  }
  const todayExpected = suppliersOnDay(TODAY_DOW, suppliers);
  const todayMissing = todayExpected.filter(s=>!Number(todayEntry?.supplier_payments?.[s.id]||0));

  if(!loaded) return <div style={S.root}><div style={{padding:40,color:"#6B7280"}}>טוען...</div></div>;

  // Show login screen if setup done but not logged in
  if(setupDone && !showSetup && !loggedInUser) {
    // Auto-login if no users defined yet (migration)
    if(appUsers.length===0) {
      const defaultUser = {id:1,name:"בעלים",username:"admin",password:"admin",role:"super_owner"};
      saveAppUsers([defaultUser]);
      setLoggedInUser(defaultUser);
    }
    return (
      <LoginScreen
        users={appUsers}
        onLogin={(user)=>{
          setLoggedInUser(user);
          try { localStorage.setItem("marjin-session", JSON.stringify({id:user.id, password:user.password})); } catch(_){}
          if(user.role==="staff") setScreen("shifts");
        }}
      />
    );
  }

  if(!setupDone || showSetup) return (
    <SetupWizard
      initial={businessConfig}
      initialSuppliers={suppliers}
      initialFixed={fixedList}
      onComplete={(cfg, sups, fixed, firstOwner) => {
        completeSetup(cfg, sups, firstOwner);
        const newFixed = [...fixed];
        setFixedList(newFixed);
        try { window.storage.set("pilot-v3-fixed", JSON.stringify(newFixed)); } catch(_){}
      }}
      onCancel={setupDone ? ()=>setShowSetup(false) : null}
    />
  );

  // אם אחמש מחובר ונמצא במסך שאין לו גישה — הפנה למשמרות
  if(currentUser && screen !== "shifts" && !(currentUser.permissions||[]).includes(screen)) {
    // use effect-like redirect without hooks violation: just render shifts
    return (
      <div dir="rtl" style={S.root}>
        <div style={S.amb1}/><div style={S.amb2}/>
        <header style={S.header}>
          <div>
            <div style={S.badge}>עסק א׳ · פיילוט</div>
            <h1 style={S.title}>לוח בקרה יומי</h1>
          </div>
          <div style={{fontSize:12,color:"#6B7280",background:"#40404022",padding:"5px 12px",borderRadius:8,border:"1px solid #40404044"}}>
            ⚡ {currentUser.name}
          </div>
        </header>
        <nav style={S.nav}>
          <button style={{...S.navBtn,...S.navShift}} onClick={()=>setScreen("shifts")}>⚡ משמרות</button>
          {(currentUser.permissions||[]).map(s=>{
            const lbl={"dashboard":"📊 סקירה","forecast":"🔮 תחזית","foodcost":"🥗 פוד קוסט","history":"📋 היסטוריה","fixed":"🔒 קבועות"}[s];
            return lbl ? <button key={s} style={{...S.navBtn,...(screen===s?S.navActive:{})}} onClick={()=>setScreen(s)}>{lbl}</button> : null;
          })}
        </nav>
        <ShiftManagerEmbed currentUser={currentUser} setCurrentUser={setCurrentUser} onNavigate={s=>setScreen(s)} appUsers={appUsers} saveAppUsers={saveAppUsers}/>
      </div>
    );
  }

  return (
    <div dir="rtl" style={S.root}>
      <div style={S.amb1}/><div style={S.amb2}/>

      {/* Header */}
      <header style={S.header}>
        <div>
          <div style={S.badge}>{businessConfig.businessName||"עסק א׳"} · פיילוט</div>
          <h1 style={S.title}>לוח בקרה יומי</h1>
          <p style={S.sub}>{monthLabel} · {DOW_NAMES[TODAY_DOW]} {DAY_OF_MONTH}/{DAYS_IN_MONTH}</p>
        </div>
        <div style={{display:"flex",flexDirection:"column",gap:6,alignItems:"flex-end"}}>
          {!currentUser && (<>
            <button style={{...S.addBtn,background:"transparent",border:"1px solid #D1D5DB",color:"#6B7280",padding:"9px 14px",fontSize:18}} onClick={()=>setShowSetup(true)} title="הגדרות">⚙️</button>
            <button style={S.addBtn} onClick={()=>{setForm({...EMPTY_ENTRY,date:TODAY_STR});setEditingId(null);setScreen("entry");}}>
              <span style={{fontSize:18}}>+</span> הזנת יום
            </button>
          </>)}
          {currentUser && (
            <div style={{fontSize:13,color:"#6B7280",background:"#F1F5F9",padding:"8px 14px",borderRadius:12,border:"1px solid #E5E7EB",fontWeight:700}}>
              ⚡ {currentUser.name}
            </div>
          )}
          {loggedInUser && !currentUser && (
            <div style={{display:"flex",alignItems:"center",gap:8,marginTop:4}}>
              <div style={{textAlign:"left"}}>
                <div style={{fontSize:12,color:"#111827",fontWeight:700}}>{loggedInUser.name}</div>
                <div style={{fontSize:10,color:"#9CA3AF"}}>{ROLES[loggedInUser.role]?.label||loggedInUser.role}</div>
              </div>
              <button style={{padding:"7px 12px",background:"#FEF2F2",border:"1px solid #FECACA",borderRadius:8,color:"#EF4444",cursor:"pointer",fontFamily:"inherit",fontSize:12,fontWeight:700}}
                onClick={()=>{
                  setLoggedInUser(null);
                  try{localStorage.removeItem("marjin-session");}catch(_){}
                }}>יציאה</button>
            </div>
          )}
        </div>
      </header>

      {/* Nav — שורה ראשונה: 4 טאבים ראשיים | שורה שניה: היסטוריה, קבועות, משימות */}
      <nav style={{borderBottom:"1px solid #E5E7EB",position:"relative",zIndex:1}}>
        {/* שורה 1 */}
        <div style={{display:"flex",padding:"14px 20px 0",gap:2}}>
          <button style={{...S.navBtn,flex:1,textAlign:"center",...(screen==="shifts"?S.navShift:{})}} onClick={()=>setScreen("shifts")}>⚡ משמרות</button>
          {[["dashboard","📊 סקירה"],["forecast","🔮 תחזית"],["foodcost","🥗 פוד קוסט"]].map(([s,l])=>{
            const allowed = !currentUser || (currentUser.permissions||[]).includes(s);
            if(!allowed) return null;
            return <button key={s} style={{...S.navBtn,flex:1,textAlign:"center",...(screen===s?S.navActive:{})}} onClick={()=>setScreen(s)}>{l}</button>;
          })}
        </div>
        {/* שורה 2 — היסטוריה, קבועות, משימות */}
        {(!currentUser && loggedInUser?.role!=="staff") && (
          <div style={{display:"flex",padding:"0 20px",gap:2,borderTop:"1px solid #E5E7EB"}}>
            {[["history","📋 היסטוריה"],["fixed","🔒 קבועות"]].map(([s,l])=>(
              <button key={s} style={{...S.navBtn,flex:1,textAlign:"center",fontSize:12,...(screen===s?S.navActive:{})}} onClick={()=>setScreen(s)}>{l}</button>
            ))}
            {(loggedInUser?.role==="super_owner"||loggedInUser?.role==="owner") && (
              <button style={{...S.navBtn,flex:1,textAlign:"center",fontSize:12,...(screen==="tasks"?S.navTasks:{})}} onClick={()=>setScreen("tasks")}>✅ משימות</button>
            )}
          </div>
        )}
      </nav>

      {/* ═══ DASHBOARD ═══ */}
      {screen==="dashboard" && (
        <div style={S.content}>
          <div style={{...S.banner,...(todayEntry?S.bannerOk:S.bannerWarn)}}>
            {todayEntry ? `✅ הוזן — הכנסות ${fmt((Number(todayEntry.sales)||0)+(Number(todayEntry.deliveries)||0))}` : `⏰ טרם הוזנו נתוני היום (${DOW_NAMES[TODAY_DOW]})`}
          </div>
          {todayMissing.length>0 && (
            <div style={S.alertBox}>
              <div style={S.alertTitle}>⚠️ ספקים צפויים היום שלא הוזנו</div>
              <div style={{display:"flex",flexWrap:"wrap",gap:6,marginTop:8}}>
                {todayMissing.map(s=><span key={s.id} style={S.atag}>{s.name}</span>)}
              </div>
            </div>
          )}

          {/* KPIs */}
          {(()=>{
            const tSales  = Math.round((lastYear[MONTH]?.sales||650000)*(1+(cfgTarget(businessConfig,"salesGrowthPct",TARGETS.salesGrowthPct)/100)));
            const tFood   = cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct);
            const tLabor  = cfgTarget(businessConfig,"laborCostPct",TARGETS.laborCostPct);
            const tFixed  = cfgTarget(businessConfig,"fixedExpenses",TARGETS.fixedExpenses);
            // רווח נקי חזוי = הכנסות - פוד - לייבור - רשת - קבועות
            const fSalesFull = metrics.totalSales + (DAY_OF_MONTH>0 ? (metrics.totalSales/DAY_OF_MONTH)*(DAYS_IN_MONTH-DAY_OF_MONTH) : 0);
            const estProfit  = fSalesFull * (1 - tFood/100 - tLabor/100 - ((businessConfig.rentPct||0)+(businessConfig.hasRoyalty?businessConfig.royaltyPct||0:0))/100) - tFixed;
            const salesPct   = tSales>0 ? Math.round((metrics.totalSales/tSales)*100) : 0;
            const laborPct   = metrics.totalSales>0 ? (metrics.totalPayroll/metrics.totalSales)*100 : 0;
            return (<>
              {/* Target progress bar */}
              <div style={{...S.card,marginBottom:14,borderTop:"2px solid #22C55E"}}>
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
                  <span style={{fontSize:12,fontWeight:700,color:"#3D5068",textTransform:"uppercase",letterSpacing:1}}>🎯 יעד {MONTH_NAMES[MONTH]}</span>
                  <span style={{fontSize:16,color:salesPct>=100?"#22C55E":salesPct>=70?"#F59E0B":"#EF4444",fontWeight:900}}>{salesPct}%</span>
                </div>
                <div style={{height:10,background:"#F8FAFC",borderRadius:6,overflow:"hidden",marginBottom:8}}>
                  <div style={{height:"100%",width:`${Math.min(salesPct,100)}%`,
                    background:salesPct>=100?"linear-gradient(90deg,#22C55E,#22C55E)":salesPct>=70?"linear-gradient(90deg,#D97706,#F59E0B)":"linear-gradient(90deg,#EF4444,#EF4444)",
                    borderRadius:6,transition:"width 0.7s cubic-bezier(0.4,0,0.2,1)"}}/>
                </div>
                <div style={{display:"flex",justifyContent:"space-between",fontSize:13}}>
                  <span style={{color:"#6B7280",fontWeight:500}}>כיום: <b style={{color:"#111827",fontWeight:700}}>{fmt(metrics.totalSales)}</b></span>
                  <span style={{color:"#3D5068",fontWeight:500}}>יעד: <b style={{color:"#6B7280",fontWeight:700}}>{fmt(tSales)}</b></span>
                </div>
              </div>

              {/* KPI grid */}
              <div style={S.kpiGrid}>
                <KPI icon="💵" label="הכנסות מול יעד"
                  value={fmt(metrics.totalSales)}
                  color={salesPct>=100?"#22C55E":salesPct>=70?"#F59E0B":"#EF4444"}
                  sub={`יעד ${fmt(tSales)} · ${salesPct}%`}/>
                <KPI icon="🏦" label="LC יתרת קופה"
                  value={fmt(metrics.lc)}
                  color={metrics.lc>=0?"#22C55E":"#EF4444"}/>
                <KPI icon="🥗" label="פוד קוסט"
                  value={fmtPct(metrics.foodCostPct)}
                  color={fcColor(metrics.foodCostPct,tFood)}
                  sub={`יעד ${tFood}%`}/>
                <KPI icon="👷" label="לייבור קוסט"
                  value={fmtPct(laborPct)}
                  color={fcColor(laborPct,tLabor)}
                  sub={`יעד ${tLabor}% · ${fmt(metrics.totalPayroll)}`}/>
                <KPI icon="🔮" label="תחזית סוף חודש"
                  value={fmt(metrics.forecast)}
                  color="#A3A3A3"
                  sub={`${DAYS_IN_MONTH-DAY_OF_MONTH} ימים נותרו`}/>
                <KPI icon="💰" label="רווח נקי חזוי"
                  value={fmt(Math.round(estProfit))}
                  color={estProfit>0?"#22C55E":"#EF4444"}
                  sub={`${fSalesFull>0?fmtPct((estProfit/fSalesFull)*100):"—"} מהמחזור`}/>
              </div>
            </>);
          })()}

          {chart.length>0 && <>
            <div style={S.card}>
              <h3 style={S.ct}>יתרה מצטברת</h3>
              <ResponsiveContainer width="100%" height={160}>
                <AreaChart data={chart}>
                  <defs><linearGradient id="g" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#22C55E" stopOpacity={0.2}/>
                    <stop offset="95%" stopColor="#22C55E" stopOpacity={0}/>
                  </linearGradient></defs>
                  <CartesianGrid strokeDasharray="3 3" stroke="#2A2A2A"/>
                  <XAxis dataKey="day" stroke="#404040" tick={{fill:"#737373",fontSize:11}}/>
                  <YAxis stroke="#404040" tick={{fill:"#737373",fontSize:11}} tickFormatter={v=>`₪${(v/1000).toFixed(0)}k`}/>
                  <Tooltip contentStyle={TT} formatter={v=>[fmt(v),""]}/>
                  <Area type="monotone" dataKey="יתרה" stroke="#22C55E" fill="url(#g)" strokeWidth={2} dot={false}/>
                </AreaChart>
              </ResponsiveContainer>
            </div>
            <div style={S.card}>
              <h3 style={S.ct}>הכנסות vs הוצאות</h3>
              <ResponsiveContainer width="100%" height={140}>
                <BarChart data={chart}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#2A2A2A"/>
                  <XAxis dataKey="day" stroke="#404040" tick={{fill:"#737373",fontSize:11}}/>
                  <YAxis stroke="#404040" tick={{fill:"#737373",fontSize:11}} tickFormatter={v=>`₪${(v/1000).toFixed(0)}k`}/>
                  <Tooltip contentStyle={TT} formatter={v=>[fmt(v),""]}/>
                  <Bar dataKey="הכנסות" fill="#22C55E" radius={[3,3,0,0]}/>
                  <Bar dataKey="הוצאות" fill="#EF4444" radius={[3,3,0,0]}/>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </>}

          <div style={S.card}>
            <h3 style={S.ct}>פירוט הוצאות</h3>
            <ExpRow label="רכש ספקים" value={metrics.totalFood} total={metrics.totalExpenses} color="#A3A3A3"/>
            <ExpRow label="שכר" value={metrics.totalPayroll} total={metrics.totalExpenses} color="#A3A3A3"/>
            {businessConfig.hasRoyalty && <ExpRow label={`תמלוגים ${businessConfig.royaltyPct}%`} value={Math.round(metrics.totalSales*(businessConfig.royaltyPct||0)/100)} total={metrics.totalExpenses} color="#A3A3A3"/>}
            {businessConfig.rentPct>0 && <ExpRow label={`שכ״ד ${businessConfig.rentPct}%`} value={Math.round(metrics.totalSales*(businessConfig.rentPct||0)/100)} total={metrics.totalExpenses} color="#22C55E"/>}
              {businessConfig.rentType==="fixed" && businessConfig.rentFixed>0 && <ExpRow label={`שכ״ד קבוע`} value={businessConfig.rentFixed} total={metrics.totalExpenses} color="#22C55E"/>}
            <ExpRow label="הוצאות קבועות" value={metrics.fixedSoFar} total={metrics.totalExpenses} color="#737373"/>
            <ExpRow label="שונות" value={metrics.totalOtherExpense} total={metrics.totalExpenses} color="#737373"/>
          </div>
        </div>
      )}

      {/* ═══ FOOD COST ═══ */}
      {screen==="foodcost" && (
        <div style={S.content}>
          <div style={{display:"flex",gap:6,marginBottom:14}}>
            {[["summary","📊 סיכום"],["by_supplier","🏭 לפי ספק"],["alerts","🔔 התראות"]].map(([t,l])=>(
              <button key={t} style={{...S.subBtn,...(fcTab===t?S.subBtnActive:{}),position:"relative"}} onClick={()=>setFcTab(t)}>
                {l}
                {t==="alerts"&&supplierAlerts.length>0&&<span style={S.badge2}>{supplierAlerts.length}</span>}
              </button>
            ))}
          </div>

          {fcTab==="summary" && <>
            <div style={S.kpiGrid}>
              <KPI icon="🥗" label="פוד קוסט" value={fmtPct(metrics.foodCostPct)} color={fcColor(metrics.foodCostPct,cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct))} sub={`יעד ${cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)}%`}/>
              <KPI icon="🛒" label="סה״כ רכש" value={fmt(metrics.totalFood)} color="#A3A3A3"/>
            </div>
            <div style={S.card}>
              <div style={{display:"flex",justifyContent:"space-between",marginBottom:10}}>
                <h3 style={{...S.ct,margin:0}}>מד פוד קוסט</h3>
                <span style={{color:fcColor(metrics.foodCostPct,cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)),fontWeight:800,fontSize:24}}>{fmtPct(metrics.foodCostPct)}</span>
              </div>
              <div style={S.gaugeTrack}>
                <div style={{...S.gaugeFill,width:`${Math.min(metrics.foodCostPct*2,100)}%`,background:fcColor(metrics.foodCostPct,cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct))}}/>
                <div style={{...S.gaugeMarker,left:`${cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)*2}%`}}/>
              </div>
              <div style={{display:"flex",justifyContent:"space-between",marginTop:5}}>
                <span style={{color:"#9CA3AF",fontSize:11}}>0%</span>
                <span style={{color:"#6B7280",fontSize:11}}>יעד {cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)}% ▲</span>
                <span style={{color:"#9CA3AF",fontSize:11}}>50%+</span>
              </div>
              <p style={{margin:"8px 0 0",fontSize:13,color:fcColor(metrics.foodCostPct,cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct))}}>
                {metrics.foodCostPct===0?"אין נתוני רכש עדיין":metrics.foodCostPct>cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)+3?`⚠️ חריגה של ${(metrics.foodCostPct-cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)).toFixed(1)}%`:metrics.foodCostPct>cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)?`⚡ סטייה קלה`:  `✅ ${(cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)-metrics.foodCostPct).toFixed(1)}% מתחת ליעד`}
              </p>
            </div>
          </>}

          {fcTab==="by_supplier" && suppliers.length>0 && (
            <div style={S.card}>
              <h3 style={S.ct}>רכש לפי ספק — {monthLabel}</h3>
              {suppliers.map(sup=>{
                const amt=metrics.supplierTotals[sup.id]||0;
                const pct=metrics.totalFood>0?(amt/metrics.totalFood)*100:0;
                return (
                  <div key={sup.id} style={{marginBottom:14}}>
                    <div style={{display:"flex",justifyContent:"space-between",marginBottom:4,alignItems:"center"}}>
                      <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                        <span style={{fontSize:14,color:amt>0?"#F5F5F5":"#404040"}}>{sup.name}</span>
                        <span style={S.catTag}>{sup.category}</span>
                        <span style={{fontSize:11,color:"#1C1C1C"}}>{sup.days.map(d=>DOW_NAMES[d]).join(", ")}</span>
                      </div>
                      <span style={{color:amt>0?"#A3A3A3":"#404040",fontWeight:600,fontSize:14,flexShrink:0}}>{fmt(amt)}</span>
                    </div>
                    <div style={{height:5,background:"#F8FAFC",borderRadius:3,overflow:"hidden"}}>
                      <div style={{width:`${pct}%`,height:"100%",background:amt>0?"#A3A3A355":"#2A2A2A",borderRadius:3,transition:"width 0.5s"}}/>
                    </div>
                  </div>
                );
              })}
              <div style={{borderTop:"1px solid #0A0A0A",paddingTop:10,display:"flex",justifyContent:"space-between"}}>
                <span style={{color:"#6B7280"}}>סה״כ</span>
                <span style={{color:"#6B7280",fontWeight:700}}>{fmt(metrics.totalFood)}</span>
              </div>
            </div>
          )}

          {fcTab==="alerts" && (
            supplierAlerts.length===0
              ? <div style={S.empty}><div style={{fontSize:36,marginBottom:8}}>✅</div><p style={{color:"#9CA3AF"}}>הכל מוזן — אין ספקים חסרים!</p></div>
              : <div style={S.card}>
                  <h3 style={S.ct}>ספקים חסרים — {supplierAlerts.length} התראות</h3>
                  <p style={{color:"#9CA3AF",fontSize:13,margin:"0 0 14px"}}>לחץ על ספק כדי לעבור להזנה</p>
                  {(()=>{
                    const grp={};
                    supplierAlerts.forEach(a=>{
                      if(!grp[a.date]) grp[a.date]={day:a.day,dow:a.dow,sups:[]};
                      grp[a.date].sups.push(a.supplier);
                    });
                    return Object.entries(grp).sort(([a],[b])=>b.localeCompare(a)).map(([date,{day,dow,sups}])=>(
                      <div key={date} style={{marginBottom:10,padding:"10px 12px",background:"#F8FAFC",borderRadius:10,border:"1px solid #D1D5DB"}}>
                        <div style={{fontSize:12,color:"#9CA3AF",marginBottom:7}}>{date} · {DOW_NAMES[dow]}</div>
                        <div style={{display:"flex",flexWrap:"wrap",gap:6}}>
                          {sups.map(s=>(
                            <span key={s.id} style={{...S.atag,cursor:"pointer"}}
                              onClick={()=>{
                                const existing=entries.find(e=>e.date===date);
                                setForm(existing?{...existing}:{...EMPTY_ENTRY,date});
                                setEditingId(existing?entries.indexOf(existing):null);
                                setScreen("entry");
                              }}>
                              {s.name} ←
                            </span>
                          ))}
                        </div>
                      </div>
                    ));
                  })()}
                </div>
          )}
        </div>
      )}

      {/* ═══ ENTRY FORM ═══ */}
      {screen==="entry" && (
        <div style={S.content}>
          <div style={S.formCard}>
            <h2 style={S.formTitle}>{saved?"✅ נשמר!":editingId!==null?"✏️ עריכת יום":"הזנת נתוני יום"}</h2>

            <label style={S.lbl}>תאריך</label>
            <input style={S.inp} type="date" value={form.date} onChange={e=>setForm(f=>({...f,date:e.target.value}))}/>

            <div style={S.sec}>💵 הכנסות</div>
            <label style={S.lbl}>מכירות בקופה (₪)</label>
            <input style={S.inp} type="number" inputMode="numeric" placeholder="0" value={form.sales} onChange={e=>setForm(f=>({...f,sales:e.target.value}))}/>
            <label style={S.lbl}>משלוחים / Wolt / Ten Bis (₪)</label>
            <input style={S.inp} type="number" inputMode="numeric" placeholder="0" value={form.deliveries} onChange={e=>setForm(f=>({...f,deliveries:e.target.value}))}/>
            <label style={S.lbl}>הכנסה אחרת (₪)</label>
            <input style={S.inp} type="number" inputMode="numeric" placeholder="0" value={form.other_income} onChange={e=>setForm(f=>({...f,other_income:e.target.value}))}/>

            <div style={S.sec}>🏭 תשלומי ספקים</div>
            {(()=>{
              const dow=getDateDOW(form.date);
              const expected=suppliersOnDay(dow, suppliers);
              const others=suppliers.filter(s=>!s.days.includes(dow));
              return (<>
                {expected.length>0 && <>
                  <p style={{color:"#22C55E",fontSize:12,margin:"0 0 10px",padding:"6px 10px",background:"#16653422",borderRadius:8}}>
                    ✅ {expected.length} ספקים צפויים ביום {DOW_NAMES[dow]}
                  </p>
                  {expected.map(sup=>(
                    <div key={sup.id} style={{marginBottom:6}}>
                      <label style={{...S.lbl,color:Number(form.supplier_payments[sup.id]||0)>0?"#F5F5F5":"#737373"}}>
                        {sup.name} <span style={S.catTag}>{sup.category}</span>
                      </label>
                      <input style={{...S.inp,borderColor:Number(form.supplier_payments[sup.id]||0)>0?"#15803D":"#2A2A2A"}}
                        type="number" inputMode="numeric" placeholder="0 — לא שולם"
                        value={form.supplier_payments[sup.id]||""} onChange={e=>setSupPay(sup.id,e.target.value)}/>
                    </div>
                  ))}
                </>}
                <details style={{marginTop:6}}>
                  <summary style={{color:"#9CA3AF",fontSize:12,cursor:"pointer",marginBottom:8,userSelect:"none"}}>
                    + ספקים שאינם צפויים היום ({others.length})
                  </summary>
                  {others.map(sup=>(
                    <div key={sup.id} style={{marginBottom:6}}>
                      <label style={S.lbl}>{sup.name} <span style={S.catTag}>{sup.category}</span></label>
                      <input style={S.inp} type="number" inputMode="numeric" placeholder="0"
                        value={form.supplier_payments[sup.id]||""} onChange={e=>setSupPay(sup.id,e.target.value)}/>
                    </div>
                  ))}
                </details>
              </>);
            })()}

            <div style={S.sec}>💸 הוצאות נוספות</div>
            <label style={S.lbl}>עלות שכר (₪)</label>
            <input style={S.inp} type="number" inputMode="numeric" placeholder="0" value={form.payroll} onChange={e=>setForm(f=>({...f,payroll:e.target.value}))}/>
            <label style={S.lbl}>הוצאה אחרת (₪)</label>
            <input style={S.inp} type="number" inputMode="numeric" placeholder="0" value={form.other_expense} onChange={e=>setForm(f=>({...f,other_expense:e.target.value}))}/>
            <label style={S.lbl}>הערות</label>
            <textarea style={{...S.inp,minHeight:60,resize:"vertical"}} placeholder="חריגות, אירועים..." value={form.notes} onChange={e=>setForm(f=>({...f,notes:e.target.value}))}/>

            {(()=>{
              const inc=(Number(form.sales)||0)+(Number(form.deliveries)||0)+(Number(form.other_income)||0);
              const suppSum=Object.values(form.supplier_payments).reduce((a,b)=>a+(Number(b)||0),0);
              const exp=suppSum+(Number(form.payroll)||0)+(Number(form.other_expense)||0);
              if(!inc&&!exp) return null;
              return (
                <div style={S.preview}>
                  <div style={S.pr}><span>הכנסות</span><span style={{color:"#22C55E"}}>{fmt(inc)}</span></div>
                  <div style={S.pr}><span>ספקים</span><span style={{color:"#6B7280"}}>{fmt(suppSum)}</span></div>
                  <div style={S.pr}><span>שונות</span><span style={{color:"#EF4444"}}>{fmt(exp-suppSum)}</span></div>
                  <div style={{...S.pr,borderTop:"1px solid #D1D5DB",paddingTop:7,marginTop:4}}>
                    <span style={{fontWeight:700}}>נטו</span>
                    <span style={{color:inc-exp>=0?"#22C55E":"#EF4444",fontWeight:700}}>{fmt(inc-exp)}</span>
                  </div>
                  {inc>0&&suppSum>0&&<div style={S.pr}><span>פוד קוסט יומי</span><span style={{color:"#F59E0B"}}>{fmtPct((suppSum/inc)*100)}</span></div>}
                </div>
              );
            })()}

            <div style={{display:"flex",gap:10,marginTop:8}}>
              <button style={S.saveBtn} onClick={saveEntry}>{saved?"✅":"שמור"}</button>
              <button style={S.cancelBtn} onClick={()=>{setForm({...EMPTY_ENTRY});setEditingId(null);setScreen("dashboard");}}>ביטול</button>
            </div>
          </div>
        </div>
      )}

      {/* ═══ HISTORY ═══ */}
      {screen==="history" && (
        <div style={S.content}>
          {entries.length===0
            ? <div style={S.empty}><div style={{fontSize:44,marginBottom:10}}>📋</div><p style={{color:"#9CA3AF"}}>אין רשומות עדיין</p><button style={S.saveBtn} onClick={()=>{setForm({...EMPTY_ENTRY,date:TODAY_STR});setEditingId(null);setScreen("entry");}}>הזן יום ראשון</button></div>
            : [...entries].reverse().map((e,ri)=>{
                const i=entries.length-1-ri;
                const inc=(Number(e.sales)||0)+(Number(e.deliveries)||0)+(Number(e.other_income)||0);
                const supp=e.supplier_payments?Object.values(e.supplier_payments).reduce((a,b)=>a+(Number(b)||0),0):0;
                const exp=supp+(Number(e.payroll)||0)+(Number(e.other_expense)||0);
                return (
                  <div key={i} style={S.histRow}>
                    <div style={{flex:1}}>
                      <div style={{fontSize:13,color:"#6B7280",marginBottom:5}}>{e.date} · {DOW_NAMES[getDateDOW(e.date)]}</div>
                      <div style={{display:"flex",gap:14,fontSize:13,flexWrap:"wrap"}}>
                        <span style={{color:"#22C55E"}}>⬆ {fmt(inc)}</span>
                        <span style={{color:"#EF4444"}}>⬇ {fmt(exp)}</span>
                        <span style={{color:inc-exp>=0?"#22C55E":"#EF4444",fontWeight:700}}>{fmt(inc-exp)}</span>
                      </div>
                      {supp>0&&<div style={{fontSize:12,color:"#9CA3AF",marginTop:3}}>🏭 ספקים: {fmt(supp)}</div>}
                      {e.notes&&<p style={{margin:"4px 0 0",color:"#9CA3AF",fontSize:12,fontStyle:"italic"}}>{e.notes}</p>}
                    </div>
                    <div style={{display:"flex",flexDirection:"column",gap:5}}>
                      <button style={S.iconBtn} onClick={()=>{setForm({...e});setEditingId(i);setScreen("entry");}}>✏️</button>
                      <button style={S.iconBtn} onClick={()=>deleteEntry(i)}>🗑</button>
                    </div>
                  </div>
                );
              })
          }
        </div>
      )}

      {/* ═══ FORECAST ═══ */}
      {screen==="forecast" && (
        <div style={S.content}>
          <ForecastScreen metrics={metrics} lastYear={lastYear} saveLastYear={saveLastYear} currentMonth={MONTH} />
        </div>
      )}

      {/* ═══ SHIFTS ═══ */}
      {screen==="shifts" && (
        <ShiftManagerEmbed
          currentUser={currentUser}
          setCurrentUser={setCurrentUser}
          onNavigate={s=>setScreen(s)}
          appUsers={appUsers}
          saveAppUsers={saveAppUsers}
        />
      )}

      {/* ═══ TASKS (בעלים בלבד) ═══ */}
      {screen==="tasks" && !currentUser && (
        <div style={S.content}>
          <MasterTasksScreen
            tasks={masterTasks}
            saveTasks={saveMasterTasks}
          />
        </div>
      )}

      {/* ═══ FIXED ═══ */}
      {screen==="fixed" && (
        <div style={S.content}>
          <div style={S.card}>
            <h2 style={{...S.ct,fontSize:15,color:"#111827",marginBottom:8}}>הוצאות קבועות חודשיות</h2>
            <p style={{color:"#9CA3AF",fontSize:13,margin:"0 0 14px"}}>שכ״ד מחושב אוטומטית לפי {businessConfig.rentType==="fixed" ? `${(businessConfig.rentFixed||0).toLocaleString()} ₪ קבוע` : `${businessConfig.rentPct||0}% ממחזור`}.</p>
            {fixedList.map((f,i)=>(
              <div key={f.id} style={{marginBottom:8,padding:"10px 12px",background:"#F8FAFC",borderRadius:10,border:"1px solid #0A0A0A"}}>
                <div style={{display:"flex",gap:8,alignItems:"center",marginBottom:6}}>
                  {f.rentPct&&<span style={{fontSize:10,color:"#22C55E",background:"#16653444",padding:"1px 7px",borderRadius:8,flexShrink:0}}>🔗 {businessConfig.rentType==="fixed"?`${(businessConfig.rentFixed||0).toLocaleString()}₪`:`${businessConfig.rentPct||0}%`}</span>}
                  {f.royaltyPct&&businessConfig.hasRoyalty&&<span style={{fontSize:10,color:"#6B7280",background:"#40404044",padding:"1px 7px",borderRadius:8,flexShrink:0}}>🔗 {businessConfig.royaltyPct||0}%</span>}
                  <input style={{...S.inp,marginBottom:0,flex:1,padding:"6px 10px",fontSize:13}} value={f.name}
                    onChange={e=>{const u=fixedList.map((x,j)=>j===i?{...x,name:e.target.value}:x);setFixedList(u);persist(entries,u);}}/>
                </div>
                <div style={{display:"flex",gap:8,alignItems:"center"}}>
                  {f.rentPct
                    ? <div style={{...S.inp,padding:"6px 10px",flex:1,marginBottom:0,color:"#22C55E",fontSize:13}}>≈ {businessConfig.rentType==="fixed"?fmt(businessConfig.rentFixed||0):fmt(Math.round(metrics.totalSales*(businessConfig.rentPct||0)/100))}</div>
                    : f.royaltyPct
                    ? <div style={{...S.inp,padding:"6px 10px",flex:1,marginBottom:0,color:"#6B7280",fontSize:13}}>≈ {fmt(Math.round(metrics.totalSales*(businessConfig.royaltyPct||0)/100))}</div>
                    : <input style={{...S.inp,padding:"6px 10px",flex:1,marginBottom:0}} type="number" placeholder="₪" value={f.amount||""}
                        onChange={e=>{const u=fixedList.map((x,j)=>j===i?{...x,amount:Number(e.target.value)}:x);setFixedList(u);persist(entries,u);}}/>
                  }
                  <div style={{display:"flex",alignItems:"center",gap:4,flexShrink:0}}>
                    <span style={{color:"#9CA3AF",fontSize:12}}>יום</span>
                    <input style={{...S.inp,padding:"6px 8px",width:50,marginBottom:0,textAlign:"center"}} type="number" min={1} max={31} value={f.dueDay}
                      onChange={e=>{const u=fixedList.map((x,j)=>j===i?{...x,dueDay:Number(e.target.value)}:x);setFixedList(u);persist(entries,u);}}/>
                  </div>
                </div>
              </div>
            ))}
            <button style={{...S.saveBtn,marginTop:6}} onClick={()=>{const u=[...fixedList,{id:Date.now(),name:"הוצאה חדשה",amount:0,dueDay:1,rentPct:false}];setFixedList(u);persist(entries,u);}}>+ הוסף</button>
            <div style={{borderTop:"1px solid #0A0A0A",marginTop:14,paddingTop:12,display:"flex",justifyContent:"space-between"}}>
              <span style={{color:"#6B7280"}}>סה״כ חודשי (משוער)</span>
              <span style={{color:"#111827",fontWeight:700,fontSize:18}}>{fmt(metrics.TOTAL_FIXED)}</span>
            </div>
          </div>
        </div>
      )}

    </div>
  );
}


// ─── Master Tasks Screen (בעלים ישיר) ────────────────────────────────────────
function MasterTasksScreen({ tasks, saveTasks }) {
  const [adding, setAdding]   = useState(false);
  const [editing, setEditing] = useState(null); // task id being edited
  const [form, setForm]       = useState({ title:"", category:"פתיחה", shift:"כל המשמרות", note:"" });
  const [filterShift, setFilterShift] = useState("הכל");
  const [filterCat,   setFilterCat]   = useState("הכל");

  const openAdd = () => { setForm({ title:"", category:"פתיחה", shift:"כל המשמרות", note:"", proof:"check" }); setEditing(null); setAdding(true); };
  const openEdit = (t) => { setForm({ title:t.title, category:t.category, shift:t.shift, note:t.note||"", proof:t.proof||"check" }); setEditing(t.id); setAdding(true); };
  const cancel = () => { setAdding(false); setEditing(null); };

  const save = () => {
    if (!form.title.trim()) return;
    if (editing !== null) {
      saveTasks(tasks.map(t => t.id===editing ? {...t,...form} : t));
    } else {
      saveTasks([...tasks, {...form, id:Date.now()}]);
    }
    setAdding(false); setEditing(null);
  };

  const remove = (id) => saveTasks(tasks.filter(t => t.id !== id));

  const moveUp   = (i, arr) => { if(i===0) return arr; const a=[...arr]; [a[i-1],a[i]]=[a[i],a[i-1]]; return a; };
  const moveDown = (i, arr) => { if(i===arr.length-1) return arr; const a=[...arr]; [a[i],a[i+1]]=[a[i+1],a[i]]; return a; };

  const filtered = tasks.filter(t =>
    (filterShift==="הכל" || t.shift===filterShift) &&
    (filterCat==="הכל"   || t.category===filterCat)
  );

  const CAT_COLOR = {"פתיחה":"#22C55E","שוטף":"#F59E0B","סגירה":"#EF4444"};
  const CAT_BG    = {"פתיחה":"#16653433","שוטף":"#78350F33","סגירה":"#7F1D1D33"};

  return (
    <div>
      {/* Summary bar */}
      <div style={{display:"flex",gap:8,marginBottom:14,flexWrap:"wrap",alignItems:"center"}}>
        <div style={{flex:1}}>
          <h2 style={{margin:0,fontSize:17,fontWeight:800,color:"#111827"}}>✅ ניהול משימות</h2>
          <p style={{margin:"2px 0 0",fontSize:12,color:"#9CA3AF"}}>
            {tasks.length} משימות · בוקר: {tasks.filter(t=>t.shift==="בוקר"||t.shift==="כל המשמרות").length} · ערב: {tasks.filter(t=>t.shift==="ערב"||t.shift==="כל המשמרות").length}
          </p>
        </div>
        <button style={{...S.addBtn, fontSize:13, padding:"8px 14px"}} onClick={openAdd}>+ הוסף משימה</button>
      </div>

      {/* Filters */}
      <div style={{display:"flex",gap:6,marginBottom:12,flexWrap:"wrap"}}>
        {["הכל","כל המשמרות","בוקר","ערב"].map(s=>(
          <button key={s} style={{...S.subBtn,...(filterShift===s?S.subBtnActive:{})}} onClick={()=>setFilterShift(s)}>{s}</button>
        ))}
        <div style={{width:1,background:"#2A2A2A",margin:"0 2px"}}/>
        {["הכל","פתיחה","שוטף","סגירה"].map(c=>(
          <button key={c} style={{...S.subBtn,...(filterCat===c?{...S.subBtnActive,color:c==="הכל"?"#F5F5F5":CAT_COLOR[c]}:{})}} onClick={()=>setFilterCat(c)}>{c}</button>
        ))}
      </div>

      {/* Add / Edit form */}
      {adding && (
        <div style={{...S.card, border:"1px solid #15803D44", marginBottom:14}}>
          <h3 style={{margin:"0 0 12px", fontSize:14, fontWeight:700, color:"#111827"}}>
            {editing ? "✏️ עריכת משימה" : "➕ משימה חדשה"}
          </h3>
          <label style={S.lbl}>שם המשימה</label>
          <input style={S.inp} autoFocus placeholder="למשל: ניקוי מכונת קפה" value={form.title}
            onChange={e=>setForm(f=>({...f,title:e.target.value}))}
            onKeyDown={e=>e.key==="Enter"&&save()}/>
          <div style={{display:"flex",gap:8,marginBottom:8}}>
            <div style={{flex:1}}>
              <label style={S.lbl}>קטגוריה</label>
              <select style={{...S.inp,marginBottom:0}} value={form.category} onChange={e=>setForm(f=>({...f,category:e.target.value}))}>
                {["פתיחה","שוטף","סגירה"].map(c=><option key={c}>{c}</option>)}
              </select>
            </div>
            <div style={{flex:1}}>
              <label style={S.lbl}>משמרת</label>
              <select style={{...S.inp,marginBottom:0}} value={form.shift} onChange={e=>setForm(f=>({...f,shift:e.target.value}))}>
                {["כל המשמרות","בוקר","ערב"].map(s=><option key={s}>{s}</option>)}
              </select>
            </div>
          </div>
          <label style={S.lbl}>הערה / הוראות</label>
          <input style={S.inp} placeholder="פרטים נוספים לאחמש..." value={form.note}
            onChange={e=>setForm(f=>({...f,note:e.target.value}))}/>

          <label style={{...S.lbl, marginBottom:6}}>אישור ביצוע</label>
          <div style={{display:"flex",gap:8,marginBottom:12}}>
            {[
              {val:"check", icon:"✅", label:"סימון בלבד"},
              {val:"photo", icon:"📸", label:"חובה לצלם"},
            ].map(opt=>(
              <button key={opt.val} onClick={()=>setForm(f=>({...f,proof:opt.val}))}
                style={{flex:1,padding:"10px 8px",borderRadius:10,border:"none",cursor:"pointer",fontFamily:"inherit",
                  background:form.proof===opt.val?"#15803D":"#0A0A0A",
                  border:form.proof===opt.val?"2px solid #22C55E":"2px solid #D1D5DB",
                  color:form.proof===opt.val?"#fff":"#525252",fontWeight:700,fontSize:13,transition:"all 0.15s"}}>
                <div style={{fontSize:20,marginBottom:3}}>{opt.icon}</div>
                {opt.label}
              </button>
            ))}
          </div>
          <div style={{display:"flex",gap:8,marginTop:4}}>
            <button style={S.saveBtn} onClick={save}>{editing?"עדכן":"הוסף"}</button>
            <button style={S.cancelBtn} onClick={cancel}>ביטול</button>
          </div>
        </div>
      )}

      {/* Tasks list grouped by category */}
      {filtered.length === 0 && !adding && (
        <div style={S.empty}>
          <div style={{fontSize:40,marginBottom:10}}>✅</div>
          <p style={{color:"#9CA3AF"}}>אין משימות — לחץ + הוסף משימה</p>
        </div>
      )}

      {["פתיחה","שוטף","סגירה"].map(cat => {
        const catTasks = filtered.filter(t => t.category===cat);
        if (!catTasks.length) return null;
        return (
          <div key={cat} style={{marginBottom:16}}>
            {/* Category header */}
            <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:8}}>
              <span style={{fontSize:12,fontWeight:700,padding:"3px 12px",borderRadius:20,color:CAT_COLOR[cat],background:CAT_BG[cat]}}>
                {cat}
              </span>
              <span style={{fontSize:11,color:"#9CA3AF"}}>{catTasks.length} משימות</span>
            </div>
            {/* Task rows */}
            {catTasks.map((t, ci) => {
              const globalIdx = tasks.indexOf(t);
              return (
                <div key={t.id} style={{
                  display:"flex", alignItems:"flex-start", gap:10,
                  padding:"11px 13px", marginBottom:7,
                  background:"#FFFFFF", border:"1px solid #0A0A0A", borderRadius:11,
                  borderRight:`3px solid ${CAT_COLOR[cat]}44`
                }}>
                  {/* Drag order */}
                  <div style={{display:"flex",flexDirection:"column",gap:2,paddingTop:2}}>
                    <button style={{...S.iconBtn,padding:"2px 6px",fontSize:10,color:"#9CA3AF"}}
                      onClick={()=>saveTasks(moveUp(globalIdx,tasks))}>▲</button>
                    <button style={{...S.iconBtn,padding:"2px 6px",fontSize:10,color:"#9CA3AF"}}
                      onClick={()=>saveTasks(moveDown(globalIdx,tasks))}>▼</button>
                  </div>
                  {/* Content */}
                  <div style={{flex:1,minWidth:0}}>
                    <div style={{fontSize:14,color:"#111827",fontWeight:600,marginBottom:3}}>{t.title}</div>
                    <div style={{display:"flex",gap:6,flexWrap:"wrap",alignItems:"center"}}>
                      <span style={{fontSize:11,color:"#9CA3AF",background:"#F8FAFC",padding:"1px 7px",borderRadius:8}}>{t.shift}</span>
                      {t.proof==="photo" && <span style={{fontSize:11,color:"#6B7280",background:"#1C1C1C44",padding:"1px 7px",borderRadius:8}}>📸 חובה לצלם</span>}
                      {t.note && <span style={{fontSize:11,color:"#9CA3AF",fontStyle:"italic"}}>{t.note}</span>}
                    </div>
                  </div>
                  {/* Actions */}
                  <div style={{display:"flex",gap:5,flexShrink:0}}>
                    <button style={{...S.iconBtn,fontSize:12}} onClick={()=>openEdit(t)}>✏️</button>
                    <button style={{...S.iconBtn,fontSize:12}} onClick={()=>remove(t.id)}>🗑</button>
                  </div>
                </div>
              );
            })}
          </div>
        );
      })}

      {/* Shift preview */}
      {tasks.length > 0 && (
        <div style={{...S.card, marginTop:8, borderTop:"1px solid #D1D5DB"}}>
          <div style={{fontSize:11,fontWeight:700,color:"#9CA3AF",textTransform:"uppercase",letterSpacing:1,marginBottom:10}}>
            👁 כך יראה האחמש
          </div>
          <div style={{display:"flex",gap:8}}>
            {["בוקר","ערב"].map(shift=>(
              <div key={shift} style={{flex:1,background:"#F8FAFC",borderRadius:10,padding:"10px 12px"}}>
                <div style={{fontSize:12,fontWeight:700,color:"#6B7280",marginBottom:8}}>{shift}</div>
                {tasks.filter(t=>t.shift===shift||t.shift==="כל המשמרות").length === 0
                  ? <div style={{fontSize:11,color:"#1C1C1C"}}>אין משימות</div>
                  : tasks.filter(t=>t.shift===shift||t.shift==="כל המשמרות").map(t=>(
                    <div key={t.id} style={{display:"flex",alignItems:"center",gap:7,marginBottom:5}}>
                      <div style={{width:14,height:14,borderRadius:4,border:`2px solid ${CAT_COLOR[t.category]}55`,flexShrink:0}}/>
                      <span style={{fontSize:12,color:"#6B7280"}}>{t.title}</span>
                    </div>
                  ))
                }
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

// ─── Shift Manager (Inline Tab) ───────────────────────────────────────────────
const SM_SHIFTS    = ["בוקר","ערב"];
const SM_CATS      = ["פתיחה","שוטף","סגירה"];
const SM_CAT_COLOR = {"פתיחה":"#22C55E","שוטף":"#F5F5F5","סגירה":"#EF4444"};
const SM_CAT_BG    = {"פתיחה":"#22C55E12","שוטף":"#F5F5F508","סגירה":"#EF444412"};

// PERMISSIONS — מה כל תפקיד יכול לגשת
// בעתיד: להוסיף { id, name, permissions:["dashboard","forecast",...] } לכל מנהל
// כרגע: מנהלים רואים רק ⚡ משמרות. בעלים רואה הכל.

function ShiftManagerEmbed({ currentUser, setCurrentUser, onNavigate, appUsers=[], saveAppUsers }) {
  const [subScreen,  setSubScreen]  = useState("home");
  const [tasks,      setTasks]      = useState([]);
  const [logs,       setLogs]       = useState([]);
  const [activeLog,  setActiveLog]  = useState(null);
  const [ownerPin,   setOwnerPin]   = useState("0000");
  const [ownerTab,   setOwnerTab]   = useState("tasks");
  const [ownerPinIn, setOwnerPinIn] = useState("");
  const [ownerErr,   setOwnerErr]   = useState(false);
  const [incText,    setIncText]    = useState("");
  const [smLoaded,   setSmLoaded]   = useState(false);

  const appUsersRef = appUsers;
  const saveAppUsersRef = saveAppUsers || (()=>{});

  useEffect(()=>{
    (async()=>{
      try {
        const r1=await window.storage.get("shift-tasks",true);     if(r1) setTasks(JSON.parse(r1.value));
        const r2=await window.storage.get("shift-logs",true);      if(r2) setLogs(JSON.parse(r2.value));
        const r4=await window.storage.get("shift-owner-pin",true); if(r4) setOwnerPin(r4.value);
        const r5=await window.storage.get("shift-active-log",true);if(r5) setActiveLog(JSON.parse(r5.value));
      } catch(_){}
      setSmLoaded(true);
    })();
  },[]);

  const saveTasks  = async t => { setTasks(t);    try{await window.storage.set("shift-tasks",JSON.stringify(t),true);}catch(_){} };
  const saveLogs   = async l => { setLogs(l);     try{await window.storage.set("shift-logs",JSON.stringify(l),true);}catch(_){} };
  const saveActive = async l => { setActiveLog(l);try{await window.storage.set("shift-active-log",JSON.stringify(l),true);}catch(_){} };

  const openShift = async (shiftType) => {
    const log = { id:Date.now(), date:TODAY_S, shiftType, managerName:"", completedTasks:[], incidents:[], proofs:{},
      openedAt:new Date().toLocaleTimeString("he-IL",{hour:"2-digit",minute:"2-digit"}), closedAt:null };
    await saveActive(log);
    setSubScreen("shift");
  };

  const closeShift = async () => {
    if(!activeLog) return;
    const closed = {...activeLog, closedAt:new Date().toLocaleTimeString("he-IL",{hour:"2-digit",minute:"2-digit"})};
    await saveLogs([closed,...logs]);
    await saveActive(null);
    setSubScreen("home");
  };

  const tryOwnerLogin = () => {
    if(ownerPinIn===ownerPin){ setOwnerErr(false); setOwnerPinIn(""); setSubScreen("owner"); }
    else { setOwnerErr(true); setOwnerPinIn(""); }
  };

  const toggleTask = async (task) => {
    if(!activeLog) return;
    if(task.proof==="photo" && !activeLog.completedTasks.includes(task.id)) return;
    const proofs = {...(activeLog.proofs||{})};
    const done = activeLog.completedTasks.includes(task.id)
      ? (delete proofs[task.id], activeLog.completedTasks.filter(x=>x!==task.id))
      : [...activeLog.completedTasks, task.id];
    await saveActive({...activeLog, completedTasks:done, proofs});
  };

  const completeWithPhoto = async (taskId, base64) => {
    if(!activeLog) return;
    const done = activeLog.completedTasks.includes(taskId) ? activeLog.completedTasks : [...activeLog.completedTasks, taskId];
    const proofs = {...(activeLog.proofs||{}), [taskId]: base64};
    await saveActive({...activeLog, completedTasks:done, proofs});
  };

  const addInc = async () => {
    if(!incText.trim()||!activeLog) return;
    const inc = {text:incText.trim(), time:new Date().toLocaleTimeString("he-IL",{hour:"2-digit",minute:"2-digit"})};
    await saveActive({...activeLog, incidents:[...(activeLog.incidents||[]),inc]});
    setIncText("");
  };

  const shiftTasks = (log) => tasks.filter(t => t.shift==="כל המשמרות" || t.shift===(log?.shiftType||""));

  const SS = {
    wrap:{padding:"18px 20px 100px"},
    bigBtn:{width:"100%",padding:"20px",background:"#2563EB",border:"none",borderRadius:16,color:"#0A0A0A",fontWeight:800,fontSize:18,cursor:"pointer",fontFamily:"inherit",display:"flex",alignItems:"center",justifyContent:"center",gap:10,marginBottom:12,letterSpacing:0.2},
    ghostBtn:{width:"100%",padding:"15px",background:"transparent",border:"1px solid #D1D5DB",borderRadius:16,color:"#6B7280",cursor:"pointer",fontFamily:"inherit",fontSize:15,fontWeight:600,marginBottom:10},
    center:{maxWidth:380,margin:"0 auto"},
    lbl:{fontSize:14,color:"#6B7280",marginBottom:6,display:"block",fontWeight:500},
    inp:{width:"100%",background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:12,padding:"13px 14px",color:"#111827",fontSize:16,fontFamily:"inherit",outline:"none",boxSizing:"border-box",marginBottom:10},
    pinInp:{width:"100%",background:"#FFFFFF",border:"2px solid #D1D5DB",borderRadius:14,padding:"16px",color:"#111827",fontSize:28,fontFamily:"inherit",outline:"none",textAlign:"center",letterSpacing:14,boxSizing:"border-box",marginBottom:10},
    card:{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:16,padding:"16px",marginBottom:12},
    taskRow:{display:"flex",alignItems:"flex-start",gap:13,padding:"14px",background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:14,marginBottom:8},
    taskDone:{background:"#F0FDF4",borderColor:"#BBF7D0"},
    cb:{width:26,height:26,borderRadius:8,border:"2px solid #D1D5DB",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0,marginTop:1,fontSize:14},
    cbDone:{background:"#22C55E",border:"2px solid #22C55E",color:"#0A0A0A"},
    saveBtn2:{width:"100%",padding:"16px",background:"#2563EB",border:"none",borderRadius:14,color:"#0A0A0A",fontWeight:800,fontSize:16,cursor:"pointer",fontFamily:"inherit",letterSpacing:0.2},
    oNavBtn:{padding:"9px 13px",background:"transparent",border:"none",color:"#9CA3AF",cursor:"pointer",fontSize:13,fontWeight:600,borderRadius:"10px 10px 0 0",fontFamily:"inherit",borderBottom:"2px solid transparent",whiteSpace:"nowrap"},
    oNavA:{color:"#111827",background:"#FFFFFF",borderBottom:"2px solid #F59E0B"},
    iconBtn2:{background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:10,padding:"8px 11px",cursor:"pointer",fontSize:14},
    logoutBtn:{padding:"9px 16px",background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:10,color:"#6B7280",cursor:"pointer",fontFamily:"inherit",fontSize:13,fontWeight:600},
  };

  if(!smLoaded) return <div style={{...SS.wrap,textAlign:"center",color:"#9CA3AF",paddingTop:40}}>טוען...</div>;

  // ── HOME — בחירת משמרת ──
  if(subScreen==="home") return (
    <div style={SS.wrap}>
      <div style={SS.center}>
        <div style={{textAlign:"center",padding:"28px 0 24px"}}>
          <div style={{fontSize:48,marginBottom:10}}>⚡</div>
          <h2 style={{margin:0,fontSize:22,fontWeight:900,color:"#111827"}}>התחלת משמרת</h2>
          <p style={{color:"#9CA3AF",fontSize:14,margin:"6px 0 0"}}>יום {DOW_NOW} · {TODAY_S}</p>
        </div>
        {activeLog ? (
          <>
            <div style={{background:"#FFFFFF",border:"1px solid #22C55E25",borderRadius:14,padding:"14px 16px",marginBottom:16,textAlign:"center"}}>
              <div style={{fontSize:12,color:"#6B7280",marginBottom:4}}>משמרת פעילה</div>
              <div style={{fontWeight:800,color:"#111827",fontSize:18}}>{activeLog.shiftType}</div>
              <div style={{fontSize:12,color:"#9CA3AF",marginTop:2}}>נפתחה {activeLog.openedAt}</div>
            </div>
            <button style={SS.saveBtn2} onClick={()=>setSubScreen("shift")}>המשך משמרת ←</button>
          </>
        ) : (
          <>
            <button style={SS.bigBtn} onClick={()=>openShift("בוקר")}>☀️ פתח משמרת בוקר</button>
            <button style={{...SS.bigBtn,background:"#F1F5F9",color:"#111827",border:"1px solid #D1D5DB"}} onClick={()=>openShift("ערב")}>🌙 פתח משמרת ערב</button>
          </>
        )}
        <div style={{textAlign:"center",marginTop:32}}>
          <button style={{background:"none",border:"none",color:"#2A2A2A",fontSize:12,cursor:"pointer",fontFamily:"inherit"}}
            onClick={()=>setSubScreen("ownerLogin")}>כניסת בעלים</button>
        </div>
      </div>
    </div>
  );

  // ── OWNER LOGIN ──
  if(subScreen==="ownerLogin") return (
    <div style={SS.wrap}>
      <div style={SS.center}>
        <button style={{...SS.logoutBtn,marginBottom:20}} onClick={()=>setSubScreen("home")}>← חזרה</button>
        <h3 style={{margin:"0 0 20px",color:"#111827",fontWeight:800,fontSize:18}}>כניסת בעלים</h3>
        <label style={SS.lbl}>קוד גישה</label>
        <input style={SS.pinInp} type="password" inputMode="numeric" maxLength={6} placeholder="••••••"
          value={ownerPinIn} onChange={e=>setOwnerPinIn(e.target.value)}
          onKeyDown={e=>e.key==="Enter"&&tryOwnerLogin()}/>
        {ownerErr && <p style={{color:"#EF4444",fontSize:13,margin:"0 0 10px",textAlign:"center"}}>קוד שגוי</p>}
        <button style={SS.saveBtn2} onClick={tryOwnerLogin}>כניסה</button>
        <p style={{color:"#2A2A2A",fontSize:11,textAlign:"center",marginTop:10}}>ברירת מחדל: 0000</p>
      </div>
    </div>
  );

  // ── ACTIVE SHIFT ──
  if(subScreen==="shift") {
    const log = activeLog;
    if(!log) { setSubScreen("home"); return null; }
    const myTasks = shiftTasks(log);
    const done    = myTasks.filter(t=>log.completedTasks.includes(t.id)).length;
    const pct     = myTasks.length>0 ? Math.round((done/myTasks.length)*100) : 0;
    return (
      <div style={SS.wrap}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
          <div>
            <div style={{fontSize:13,color:"#22C55E",fontWeight:700,marginBottom:2}}>{log.shiftType} · נפתחה {log.openedAt}</div>
            <div style={{fontSize:11,color:"#9CA3AF"}}>{done}/{myTasks.length} משימות</div>
          </div>
          <div style={{fontSize:32,fontWeight:900,color:pct===100?"#22C55E":"#F5F5F5",lineHeight:1}}>{pct}%</div>
        </div>
        <div style={{height:6,background:"#F1F5F9",borderRadius:4,marginBottom:18,overflow:"hidden"}}>
          <div style={{height:"100%",width:`${pct}%`,background:pct===100?"#22C55E":pct>60?"#F59E0B":"#EF4444",borderRadius:4,transition:"width 0.5s"}}/>
        </div>
        {SM_CATS.map(cat=>{
          const ct = myTasks.filter(t=>t.category===cat);
          if(!ct.length) return null;
          const catDone = ct.filter(t=>log.completedTasks.includes(t.id)).length;
          return (
            <div key={cat} style={{marginBottom:18}}>
              <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:8}}>
                <span style={{fontSize:12,fontWeight:700,padding:"4px 12px",borderRadius:20,color:SM_CAT_COLOR[cat],background:SM_CAT_BG[cat]}}>{cat}</span>
                <span style={{color:"#9CA3AF",fontSize:12}}>{catDone}/{ct.length}</span>
              </div>
              {ct.map(task=>{
                const isDone     = log.completedTasks.includes(task.id);
                const isPhoto    = task.proof==="photo";
                const photoProof = (log.proofs||{})[task.id];
                return (
                  <div key={task.id} style={{...SS.taskRow,...(isDone?SS.taskDone:{}),flexDirection:"column",cursor:"default"}}>
                    <div style={{display:"flex",alignItems:"flex-start",gap:11,width:"100%"}}>
                      <div style={{...SS.cb,...(isDone?SS.cbDone:{})}}
                        onClick={()=>{ if(isDone) toggleTask(task); else if(!isPhoto) toggleTask(task); }}>
                        {isDone?"✓":isPhoto?"📸":""}
                      </div>
                      <div style={{flex:1}}>
                        <div style={{fontSize:15,color:isDone?"#525252":"#F5F5F5",textDecoration:isDone?"line-through":"none",fontWeight:500}}>{task.title}</div>
                        {task.note&&<div style={{fontSize:12,color:"#9CA3AF",marginTop:3}}>{task.note}</div>}
                      </div>
                      {isPhoto&&!isDone&&(
                        <label style={{flexShrink:0,padding:"8px 14px",background:"#F1F5F9",border:"1px solid #D1D5DB",borderRadius:10,color:"#6B7280",fontSize:13,cursor:"pointer",fontFamily:"inherit",fontWeight:600}}>
                          📸 צלם
                          <input type="file" accept="image/*" capture="environment" style={{display:"none"}}
                            onChange={e=>{const f=e.target.files[0];if(!f)return;const r=new FileReader();r.onload=ev=>completeWithPhoto(task.id,ev.target.result);r.readAsDataURL(f);e.target.value="";}}/>
                        </label>
                      )}
                      {isPhoto&&isDone&&(
                        <button style={{flexShrink:0,padding:"4px 8px",background:"transparent",border:"none",color:"#9CA3AF",fontSize:12,cursor:"pointer"}}
                          onClick={()=>toggleTask(task)}>✕</button>
                      )}
                    </div>
                    {photoProof&&(
                      <div style={{marginTop:8,width:"100%"}}>
                        <img src={photoProof} alt="הוכחה" style={{width:"100%",maxHeight:180,objectFit:"cover",borderRadius:10,border:"1px solid #D1D5DB"}} onClick={()=>window.open(photoProof,"_blank")}/>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          );
        })}
        {myTasks.length===0&&<div style={{textAlign:"center",padding:"32px 0",color:"#9CA3AF",fontSize:14}}>אין משימות מוגדרות עדיין</div>}
        <div style={SS.card}>
          <div style={{fontSize:11,fontWeight:700,color:"#9CA3AF",marginBottom:10,textTransform:"uppercase",letterSpacing:1}}>📋 אירועים</div>
          {(log.incidents||[]).map((inc,i)=>(
            <div key={i} style={{padding:"8px 10px",background:"#F8FAFC",borderRadius:10,marginBottom:6}}>
              <div style={{fontSize:13,color:"#374151"}}>{inc.text}</div>
              <div style={{fontSize:11,color:"#9CA3AF",marginTop:2}}>{inc.time}</div>
            </div>
          ))}
          <div style={{display:"flex",gap:8,marginTop:8}}>
            <input style={{...SS.inp,flex:1,marginBottom:0}} placeholder="תאר אירוע..." value={incText} onChange={e=>setIncText(e.target.value)} onKeyDown={e=>e.key==="Enter"&&addInc()}/>
            <button style={{...SS.iconBtn2,padding:"10px 14px"}} onClick={addInc}>הוסף</button>
          </div>
        </div>
        {pct===100
          ? <button style={SS.saveBtn2} onClick={closeShift}>✅ סגור משמרת</button>
          : <button style={{...SS.saveBtn2,background:"#F1F5F9",color:"#6B7280"}} onClick={closeShift}>סגור משמרת ({myTasks.length-done} פתוחות)</button>
        }
      </div>
    );
  }
  // ── OWNER PANEL ──
  if(subScreen==="owner") return (
    <div style={SS.wrap}>
      <nav style={{display:"flex",gap:2,borderBottom:"1px solid #E5E7EB",marginBottom:12}}>
        {[["tasks","✅ משימות"],["logs","📋 יומן"],["users","👥 משתמשים"]].map(([t,l])=>(
          <button key={t} style={{...SS.oNavBtn,...(ownerTab===t?SS.oNavA:{})}} onClick={()=>setOwnerTab(t)}>{l}</button>
        ))}
        <div style={{flex:1}}/>
        <button style={{...SS.logoutBtn,margin:"2px 0"}} onClick={()=>setSubScreen("home")}>← יציאה</button>
      </nav>

      {ownerTab==="tasks"    && <SMTasksPanel tasks={tasks} saveTasks={saveTasks} SS={SS}/>}
      {ownerTab==="users"    && <div style={{padding:"0 4px"}}><UserManagement users={appUsersRef} saveUsers={saveAppUsersRef}/></div>}
      {ownerTab==="logs" && (
        <div>
          <div style={{fontSize:11,fontWeight:700,color:"#6B7280",textTransform:"uppercase",letterSpacing:1,marginBottom:12}}>יומן משמרות</div>
          {logs.length===0 && <p style={{color:"#9CA3AF",textAlign:"center",paddingTop:24}}>אין משמרות עדיין</p>}
          {logs.map((log,i)=>{
            const lt=tasks.filter(t=>t.shift==="כל המשמרות"||t.shift===log.shiftType);
            const dp=lt.length>0?Math.round(((log.completedTasks?.length||0)/lt.length)*100):0;
            return (
              <div key={i} style={SS.card}>
                <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
                  <div><div style={{fontWeight:700,color:"#111827"}}>{log.managerName}</div><div style={{fontSize:11,color:"#9CA3AF"}}>{log.date} · {log.shiftType}</div></div>
                  <div style={{textAlign:"left"}}><div style={{fontWeight:800,color:dp===100?"#22C55E":"#F59E0B",fontSize:18}}>{dp}%</div><div style={{fontSize:10,color:"#9CA3AF"}}>{log.completedTasks?.length||0}/{lt.length}</div></div>
                </div>
                <div style={{fontSize:11,color:"#9CA3AF"}}>{log.openedAt} {log.closedAt?`— ${log.closedAt}`:"(פתוח)"}</div>
                {log.incidents?.length>0&&<div style={{marginTop:8,padding:"7px 10px",background:"#F8FAFC",borderRadius:8}}>
                  {log.incidents.map((inc,j)=><div key={j} style={{fontSize:11,color:"#374151"}}>{inc.time} — {inc.text}</div>)}
                </div>}
                {/* Photo proofs */}
                {log.proofs && Object.keys(log.proofs).length>0 && (
                  <div style={{marginTop:8}}>
                    <div style={{fontSize:10,color:"#9CA3AF",marginBottom:5}}>📸 תמונות הוכחה ({Object.keys(log.proofs).length})</div>
                    <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                      {Object.entries(log.proofs).map(([tid, src])=>{
                        const t = tasks.find(x=>String(x.id)===String(tid));
                        return (
                          <div key={tid} style={{position:"relative"}}>
                            <img src={src} alt={t?.title||""}
                              style={{width:70,height:70,objectFit:"cover",borderRadius:8,border:"1px solid #15803D44",cursor:"pointer"}}
                              onClick={()=>window.open(src,"_blank")}/>
                            <div style={{fontSize:9,color:"#9CA3AF",textAlign:"center",marginTop:2,maxWidth:70,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{t?.title||tid}</div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );

  return null;
}

function SMTasksPanel({tasks,saveTasks,SS}) {
  const [form,setForm]=useState({title:"",category:"פתיחה",shift:"כל המשמרות",note:""});
  const [adding,setAdding]=useState(false);
  const add=()=>{ if(!form.title.trim()) return; saveTasks([...tasks,{...form,id:Date.now()}]); setForm({title:"",category:"פתיחה",shift:"כל המשמרות",note:""}); setAdding(false); };
  return (
    <div>
      <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12}}>
        <div style={{fontSize:11,fontWeight:700,color:"#6B7280",textTransform:"uppercase",letterSpacing:1}}>משימות ({tasks.length})</div>
        <button style={{...SS.iconBtn2,padding:"5px 12px",fontSize:12}} onClick={()=>setAdding(a=>!a)}>{adding?"ביטול":"+ חדשה"}</button>
      </div>
      {adding&&(
        <div style={SS.card}>
          <label style={SS.lbl}>שם משימה</label>
          <input style={SS.inp} placeholder="למשל: ניקוי מדחסים" value={form.title} onChange={e=>setForm(f=>({...f,title:e.target.value}))} autoFocus/>
          <div style={{display:"flex",gap:8,marginBottom:8}}>
            <div style={{flex:1}}><label style={SS.lbl}>קטגוריה</label><select style={{...SS.inp,marginBottom:0}} value={form.category} onChange={e=>setForm(f=>({...f,category:e.target.value}))}>{SM_CATS.map(c=><option key={c}>{c}</option>)}</select></div>
            <div style={{flex:1}}><label style={SS.lbl}>משמרת</label><select style={{...SS.inp,marginBottom:0}} value={form.shift} onChange={e=>setForm(f=>({...f,shift:e.target.value}))}>{["כל המשמרות","בוקר","ערב"].map(s=><option key={s}>{s}</option>)}</select></div>
          </div>
          <label style={SS.lbl}>הערה</label>
          <input style={SS.inp} placeholder="הוראות נוספות..." value={form.note} onChange={e=>setForm(f=>({...f,note:e.target.value}))}/>
          <button style={SS.saveBtn2} onClick={add}>הוסף</button>
        </div>
      )}
      {SM_CATS.map(cat=>{
        const ct=tasks.filter(t=>t.category===cat);
        if(!ct.length) return null;
        return (
          <div key={cat} style={{marginBottom:12}}>
            <span style={{fontSize:11,fontWeight:700,padding:"2px 10px",borderRadius:16,color:SM_CAT_COLOR[cat],background:SM_CAT_BG[cat],display:"inline-block",marginBottom:7}}>{cat}</span>
            {ct.map(t=>(
              <div key={t.id} style={{display:"flex",alignItems:"center",gap:10,padding:"9px 12px",background:"#FFFFFF",border:"1px solid #0A0A0A",borderRadius:9,marginBottom:6}}>
                <div style={{flex:1}}>
                  <div style={{fontSize:13,color:"#111827"}}>{t.title}</div>
                  <div style={{fontSize:11,color:"#9CA3AF"}}>{t.shift}{t.note&&` · ${t.note}`}</div>
                </div>
                <button style={SS.iconBtn2} onClick={()=>saveTasks(tasks.filter(x=>x.id!==t.id))}>🗑</button>
              </div>
            ))}
          </div>
        );
      })}
      {tasks.length===0&&<p style={{color:"#9CA3AF",textAlign:"center",paddingTop:24,fontSize:13}}>אין משימות — הוסף את הראשונה</p>}
    </div>
  );
}

// ─── Forecast Screen ──────────────────────────────────────────────────────────
// ─── Month name → index map ───────────────────────────────────────────────────
const MONTH_IDX = {
  "ינואר":0,"פברואר":1,"מרץ":2,"אפריל":3,"מאי":4,"יוני":5,
  "יולי":6,"אוגוסט":7,"ספטמבר":8,"אוקטובר":9,"נובמבר":10,"דצמבר":11,
  "jan":0,"feb":1,"mar":2,"apr":3,"may":4,"jun":5,
  "jul":6,"aug":7,"sep":8,"oct":9,"nov":10,"dec":11,
  "1":0,"2":1,"3":2,"4":3,"5":4,"6":5,"7":6,"8":7,"9":8,"10":9,"11":10,"12":11,
};

function ForecastScreen({ metrics, lastYear, saveLastYear, currentMonth }) {
  const fileRef = useRef();
  const [mode, setMode] = useState("view"); // view | manual | mapCols
  const [lyDraft, setLyDraft] = useState(() => lastYear.map(m=>({...m})));
  const [headers, setHeaders] = useState([]);
  const [rawRows, setRawRows] = useState([]);
  const [colMap, setColMap] = useState({ month:"", sales:"", food:"", labor:"", gross:"", fixed:"" });
  const [uploadError, setUploadError] = useState("");

  const ly = lastYear[currentMonth];

  // ── Forecast math (ממוצע יומי בלבד) ──
  const rem  = DAYS_IN_MONTH - DAY_OF_MONTH;
  const dSales = DAY_OF_MONTH > 0 ? metrics.totalSales  / DAY_OF_MONTH : 0;
  const dFood  = DAY_OF_MONTH > 0 ? metrics.totalFood   / DAY_OF_MONTH : 0;
  const dLabor = DAY_OF_MONTH > 0 ? metrics.totalPayroll/ DAY_OF_MONTH : 0;

  const fSales = metrics.totalSales   + dSales * rem;
  const fFood  = metrics.totalFood    + dFood  * rem;
  const fLabor = metrics.totalPayroll + dLabor * rem;

  const fFoodPct  = fSales > 0 ? (fFood  / fSales) * 100 : 0;
  const fLaborPct = fSales > 0 ? (fLabor / fSales) * 100 : 0;
  const fGross    = 100 - fFoodPct - fLaborPct - (businessConfig.rentPct||0) - (businessConfig.hasRoyalty?(businessConfig.royaltyPct||0):0);

  const fcColor = (v,t) => v > t+3 ? "#EF4444" : v > t ? "#F59E0B" : "#22C55E";
  const dlt  = (cur,prv,inv) => { const d=cur-prv; const good=inv?d<0:d>0; return { str:`${d>=0?"+":""}${d.toFixed(1)}%`, good }; };
  const dltA = (cur,prv,inv) => { const d=cur-prv; const good=inv?d<0:d>0; return { str:`${d>=0?"+":""}${fmt(Math.round(d))}`, good }; };

  // ── Excel parse ──
  const handleFile = (file) => {
    setUploadError("");
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb   = XLSX.read(new Uint8Array(ev.target.result), { type:"array" });
        const ws   = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header:1, defval:"" });
        if (rows.length < 2) { setUploadError("הקובץ ריק"); return; }
        const hdrs = rows[0].map(h => String(h).trim());
        setHeaders(hdrs);
        setRawRows(rows.slice(1).filter(r => r.some(c => c !== "")));
        // auto-detect columns
        const cm = { month:"", sales:"", food:"", labor:"", gross:"", fixed:"" };
        hdrs.forEach(h => {
          const l = h.toLowerCase();
          if (!cm.month  && (l.includes("חוד")  || l.includes("month")))            cm.month  = h;
          if (!cm.sales  && (l.includes("מכיר") || l.includes("הכנסות") || l.includes("sales"))) cm.sales = h;
          if (!cm.food   && (l.includes("פוד")  || l.includes("food")   || l.includes("סחורה"))) cm.food  = h;
          if (!cm.labor  && (l.includes("שכר")  || l.includes("labor")  || l.includes("עובד")))  cm.labor = h;
          if (!cm.gross  && (l.includes("רווח") || l.includes("gross")))             cm.gross  = h;
          if (!cm.fixed  && (l.includes("קבוע") || l.includes("fixed")))             cm.fixed  = h;
        });
        setColMap(cm);
        setMode("mapCols");
      } catch(e) { setUploadError("שגיאה בקריאת הקובץ"); }
    };
    reader.readAsArrayBuffer(file);
  };

  const confirmImport = () => {
    const hIdx = h => headers.indexOf(h);
    const num  = (row, col) => col ? Number(String(row[hIdx(col)]||"0").replace(/[%,₪\s]/g,"")) || 0 : 0;
    const updated = lastYear.map(m=>({...m}));
    rawRows.forEach(row => {
      if (!colMap.month) return;
      const raw = String(row[hIdx(colMap.month)]||"").trim().toLowerCase().replace(/['\s]/g,"");
      const mi  = MONTH_IDX[raw] ?? MONTH_IDX[raw.slice(0,3)];
      if (mi === undefined) return;
      updated[mi] = { month:mi, sales:num(row,colMap.sales), foodCostPct:num(row,colMap.food), laborCostPct:num(row,colMap.labor), grossProfitPct:num(row,colMap.gross), fixedExpenses:num(row,colMap.fixed) };
    });
    saveLastYear(updated);
    setLyDraft(updated);
    setMode("view");
  };

  return (
    <div>

      {/* ── Forecast card ── */}
      {(()=>{
        const tSales  = Math.round((lastYear[currentMonth]?.sales||650000)*(1+(cfgTarget(businessConfig,"salesGrowthPct",TARGETS.salesGrowthPct)/100)));
        const tNet    = fSales > 0 ? (fSales*(1-cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)/100-cfgTarget(businessConfig,"laborCostPct",TARGETS.laborCostPct)/100-((businessConfig.rentPct||0)+(businessConfig.hasRoyalty?businessConfig.royaltyPct||0:0))/100)-cfgTarget(businessConfig,"fixedExpenses",TARGETS.fixedExpenses)) : 0;
        const tNetPct = fSales > 0 ? (tNet/fSales)*100 : 0;
        return (
          <div style={{...S.card, borderTop:"2px solid #A3A3A3", marginBottom:10}}>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:10}}>
              <div style={{fontSize:11,fontWeight:700,color:"#6B7280",textTransform:"uppercase",letterSpacing:1}}>
                🔮 תחזית סוף חודש — ממוצע יומי × {rem} ימים
              </div>
              <div style={{fontSize:11,color:"#9CA3AF"}}>יום {DAY_OF_MONTH}/{DAYS_IN_MONTH}</div>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(2,1fr)",gap:6}}>
              <MetricBox label="הכנסות חזויות"
                value={fmt(Math.round(fSales))}
                color={fSales>=tSales?"#22C55E":"#F59E0B"}
                sub={`יעד: ${fmt(tSales)}`} />
              <MetricBox label="פוד קוסט"
                value={fmtPct(fFoodPct)}
                color={fcColor(fFoodPct, cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct))}
                sub={`יעד ${cfgTarget(businessConfig,"foodCostPct",TARGETS.foodCostPct)}%`} />
              <MetricBox label="לייבור קוסט"
                value={fmtPct(fLaborPct)}
                color={fcColor(fLaborPct, cfgTarget(businessConfig,"laborCostPct",TARGETS.laborCostPct))}
                sub={`יעד ${cfgTarget(businessConfig,"laborCostPct",TARGETS.laborCostPct)}%`} />
              <MetricBox label="רווח נקי חזוי"
                value={fmt(Math.round(tNet))}
                color={tNet>0?"#22C55E":"#EF4444"}
                sub={`${fmtPct(tNetPct)} מהמחזור`} />
            </div>
          </div>
        );
      })()}

      {/* ── Progress bars ── */}
      <div style={S.card}>
        <div style={{fontSize:11,fontWeight:700,color:"#6B7280",textTransform:"uppercase",letterSpacing:1,marginBottom:12}}>
          ⏱ התקדמות מול תחזית
        </div>
        <ProgressBar label="הכנסות"   current={metrics.totalSales}   target={fSales} color="#22C55E" />
        <ProgressBar label="פוד קוסט" current={metrics.totalFood}    target={fFood}  color="#A3A3A3" />
        <ProgressBar label="שכר"      current={metrics.totalPayroll} target={fLabor} color="#A3A3A3" />
      </div>

      {/* ── Last year comparison ── */}
      <div style={S.card}>
        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:12}}>
          <div style={{fontSize:11,fontWeight:700,color:"#6B7280",textTransform:"uppercase",letterSpacing:1}}>
            📅 {MONTH_NAMES[currentMonth]} {YEAR-1} — השוואה
          </div>
          <div style={{display:"flex",gap:6}}>
            <button style={{...S.iconBtn,color:"#6B7280",borderColor:"#40404033",padding:"4px 10px",fontSize:12}}
              onClick={()=>setMode(m=>m==="manual"?"view":"manual")}>✏️ ידני</button>
            <button style={{...S.iconBtn,color:"#22C55E",borderColor:"#15803D33",padding:"4px 10px",fontSize:12}}
              onClick={()=>fileRef.current?.click()}>
              ⬆ Excel
            </button>
            <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" style={{display:"none"}}
              onChange={e=>{ if(e.target.files[0]){ handleFile(e.target.files[0]); e.target.value=""; }}}/>
          </div>
        </div>

        {/* Manual input */}
        {mode==="manual" && (
          <div>
            <p style={{color:"#9CA3AF",fontSize:12,margin:"0 0 10px"}}>הזן נתוני {MONTH_NAMES[currentMonth]} {YEAR-1}:</p>
            {[["sales","הכנסות (₪)"],["foodCostPct","פוד קוסט (%)"],["laborCostPct","לייבור קוסט (%)"],["grossProfitPct","רווח גולמי (%)"],["fixedExpenses","הוצ׳ קבועות (₪)"]].map(([f,lbl])=>(
              <div key={f} style={{marginBottom:7}}>
                <label style={{...S.lbl,fontSize:12}}>{lbl}</label>
                <input style={{...S.inp,marginBottom:0}} type="number" inputMode="decimal" placeholder="0"
                  value={lyDraft[currentMonth][f]||""}
                  onChange={e=>setLyDraft(d=>d.map((m,i)=>i===currentMonth?{...m,[f]:Number(e.target.value)}:m))}/>
              </div>
            ))}
            <div style={{display:"flex",gap:8,marginTop:8}}>
              <button style={S.saveBtn} onClick={()=>{saveLastYear(lyDraft);setMode("view");}}>שמור</button>
              <button style={{...S.iconBtn,padding:"10px 16px"}} onClick={()=>setMode("view")}>ביטול</button>
            </div>
          </div>
        )}

        {/* Column mapping */}
        {mode==="mapCols" && (
          <div>
            <p style={{color:"#6B7280",fontSize:13,margin:"0 0 10px"}}>נמצאו {rawRows.length} שורות — התאם עמודות:</p>
            {uploadError && <p style={{color:"#EF4444",fontSize:12}}>{uploadError}</p>}
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:6,marginBottom:12}}>
              {[["month","חודש"],["sales","הכנסות (₪)"],["food","פוד קוסט (%)"],["labor","לייבור (%)"],["gross","רווח גולמי (%)"],["fixed","הוצ׳ קבועות (₪)"]].map(([k,l])=>(
                <div key={k}>
                  <label style={{...S.lbl,fontSize:11}}>{l}</label>
                  <select style={{...S.inp,padding:"6px 8px",fontSize:12,marginBottom:0}}
                    value={colMap[k]} onChange={e=>setColMap(c=>({...c,[k]:e.target.value}))}>
                    <option value="">— לא רלוונטי —</option>
                    {headers.map(h=><option key={h} value={h}>{h}</option>)}
                  </select>
                </div>
              ))}
            </div>
            {/* Preview */}
            <div style={{overflowX:"auto",marginBottom:10,borderRadius:8,border:"1px solid #0A0A0A"}}>
              <table style={{width:"100%",borderCollapse:"collapse",fontSize:11}}>
                <thead>
                  <tr>{[colMap.month,colMap.sales,colMap.food,colMap.labor].filter(Boolean).map(h=>(
                    <th key={h} style={{padding:"6px 8px",color:"#6B7280",textAlign:"right",background:"#F8FAFC",borderBottom:"1px solid #E5E7EB"}}>{h}</th>
                  ))}</tr>
                </thead>
                <tbody>
                  {rawRows.slice(0,5).map((row,i)=>(
                    <tr key={i}>{[colMap.month,colMap.sales,colMap.food,colMap.labor].filter(Boolean).map(h=>(
                      <td key={h} style={{padding:"5px 8px",color:"#374151",borderBottom:"1px solid #E5E7EB"}}>{row[headers.indexOf(h)]}</td>
                    ))}</tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div style={{display:"flex",gap:8}}>
              <button style={S.saveBtn} onClick={confirmImport}>✅ ייבא נתונים</button>
              <button style={{...S.iconBtn,padding:"10px 16px"}} onClick={()=>setMode("view")}>ביטול</button>
            </div>
          </div>
        )}

        {/* Comparison table */}
        {(mode==="view") && (
          ly.sales===0
            ? <div style={{textAlign:"center",padding:"16px 0",color:"#9CA3AF",fontSize:13}}>
                העלה קובץ Excel ⬆ או הזן ידנית ✏️ נתוני {MONTH_NAMES[currentMonth]} {YEAR-1}
              </div>
            : <>
                <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:2,padding:"5px 0",borderBottom:"1px solid #D1D5DB",marginBottom:4}}>
                  <span style={{fontSize:10,color:"#9CA3AF"}}>מדד</span>
                  <span style={{fontSize:10,color:"#9CA3AF",textAlign:"center"}}>{YEAR-1}</span>
                  <span style={{fontSize:10,color:"#9CA3AF",textAlign:"center"}}>תחזית {YEAR}</span>
                </div>
                <CompRow label="הכנסות"        lyVal={fmt(ly.sales)}              fVal={fmt(Math.round(fSales))}   d={dltA(fSales,ly.sales,false)} />
                <CompRow label="פוד קוסט %"    lyVal={`${ly.foodCostPct}%`}       fVal={fmtPct(fFoodPct)}          d={dlt(fFoodPct,ly.foodCostPct,true)} />
                <CompRow label="לייבור %"      lyVal={`${ly.laborCostPct}%`}      fVal={fmtPct(fLaborPct)}         d={dlt(fLaborPct,ly.laborCostPct,true)} />
                {ly.networkPct && (() => {
                  const netPct = (businessConfig.rentPct||0)+(businessConfig.hasRoyalty?(businessConfig.royaltyPct||0):0);
                  return <CompRow label="רשת %"  lyVal={`${ly.networkPct}%`}  fVal={fmtPct(netPct)} d={dlt(netPct,ly.networkPct,true)} />;
                })()}
                <CompRow label="הוצ׳ קבועות"  lyVal={fmt(ly.fixedExpenses)}       fVal={fmt(metrics.TOTAL_FIXED)}  d={dltA(metrics.TOTAL_FIXED,ly.fixedExpenses,true)} />
                <CompRow label="רווח נקי %"   lyVal={`${ly.grossProfitPct}%`}    fVal={fmtPct(fGross)}            d={dlt(fGross,ly.grossProfitPct,false)} />
              </>
        )}
      </div>

      {/* 12-month bar chart */}
      <div style={S.card}>
        <div style={{fontSize:11,fontWeight:700,color:"#6B7280",textTransform:"uppercase",letterSpacing:1,marginBottom:10}}>
          📆 הכנסות {YEAR-1} — כל החודשים
        </div>
        {lastYear.some(m=>m.sales>0) ? (
          <ResponsiveContainer width="100%" height={130}>
            <BarChart data={lastYear.map((m,i)=>({ n:MONTH_NAMES[i].slice(0,3), v:m.sales, cur:i===currentMonth }))}>
              <CartesianGrid strokeDasharray="3 3" stroke="#2A2A2A"/>
              <XAxis dataKey="n" stroke="#404040" tick={{fill:"#525252",fontSize:10}}/>
              <YAxis stroke="#404040" tick={{fill:"#525252",fontSize:10}} tickFormatter={v=>`${(v/1000).toFixed(0)}k`}/>
              <Tooltip contentStyle={TT} formatter={v=>[fmt(v),""]}/>
              <Bar dataKey="v" radius={[3,3,0,0]}
                fill="#A3A3A3"
                shape={(props)=>{
                  const {x,y,width,height,cur} = props;
                  return <rect x={x} y={y} width={width} height={height} rx={3} fill={props.cur?"#22C55E":"#A3A3A355"}/>;
                }}
              />
            </BarChart>
          </ResponsiveContainer>
        ) : (
          <div style={{textAlign:"center",padding:"16px 0",color:"#1C1C1C",fontSize:13}}>
            נתונים יופיעו כאן לאחר ייבוא קובץ שנה שעברה
          </div>
        )}
        {/* mini grid */}
        <div style={{display:"flex",gap:3,marginTop:8,flexWrap:"wrap"}}>
          {lastYear.map((m,i)=>{
            const profitColor = m.grossProfitPct > 5 ? "#22C55E" : m.grossProfitPct > 0 ? "#F59E0B" : "#EF4444";
            return (
              <div key={i} style={{flex:"0 0 calc(8.33% - 3px)",textAlign:"center",padding:"5px 2px",background:i===currentMonth?"#1C1C1C44":"#0A0A0A",borderRadius:6,border:i===currentMonth?"1px solid #73737355":"1px solid #0A0A0A"}}>
                <div style={{fontSize:9,color:i===currentMonth?"#D4D4D4":"#404040"}}>{MONTH_NAMES[i].slice(0,3)}</div>
                <div style={{fontSize:10,fontWeight:700,color:m.sales>0?"#F5F5F5":"#2A2A2A",marginTop:2}}>
                  {m.sales>0?`${Math.round(m.sales/1000)}k`:"—"}
                </div>
                {m.sales>0 && <div style={{fontSize:9,color:profitColor,marginTop:1}}>{m.grossProfitPct > 0 ? "+" : ""}{m.grossProfitPct}%</div>}
              </div>
            );
          })}
        </div>
      </div>

    </div>
  );
}

function MetricBox({ label, value, color, sub }) {
  return (
    <div style={{background:"#F8FAFC",borderRadius:16,padding:"16px",border:`1px solid ${color}25`,position:"relative",overflow:"hidden"}}>
      <div style={{position:"absolute",top:-10,left:-10,width:60,height:60,borderRadius:"50%",background:color,opacity:0.08,filter:"blur(16px)",pointerEvents:"none"}}/>
      <div style={{fontSize:12,color:"#3D5068",marginBottom:7,fontWeight:700,textTransform:"uppercase",letterSpacing:0.8}}>{label}</div>
      <div style={{fontSize:24,fontWeight:900,color,letterSpacing:-0.8,lineHeight:1}}>{value}</div>
      {sub && <div style={{fontSize:12,color:"#3D5068",marginTop:6,fontWeight:500}}>{sub}</div>}
    </div>
  );
}

function ProgressBar({ label, current, target, color }) {
  const pct    = target > 0 ? Math.min((current/target)*100, 100) : 0;
  const dayPct = Math.round((DAY_OF_MONTH/DAYS_IN_MONTH)*100);
  return (
    <div style={{marginBottom:16}}>
      <div style={{display:"flex",justifyContent:"space-between",marginBottom:6}}>
        <span style={{fontSize:13,color:"#6B7280",fontWeight:600}}>{label}</span>
        <span style={{fontSize:13,color,fontWeight:700}}>{fmt(current)} / {fmt(Math.round(target))}</span>
      </div>
      <div style={{height:8,background:"#F8FAFC",borderRadius:5,position:"relative",overflow:"hidden"}}>
        <div style={{width:`${pct}%`,height:"100%",background:`linear-gradient(90deg,${color}88,${color})`,borderRadius:5,transition:"width 0.6s cubic-bezier(0.4,0,0.2,1)"}}/>
        <div style={{position:"absolute",top:0,bottom:0,left:`${Math.min(dayPct,99)}%`,width:2,background:"#73737340",borderRadius:1}}/>
      </div>
      <div style={{fontSize:11,color:"#3D5068",marginTop:4,fontWeight:500}}>{Math.round(pct)}% מהיעד · יום {DAY_OF_MONTH} = {dayPct}% מהחודש</div>
    </div>
  );
}

function CompRow({ label, lyVal, fVal, d }) {
  return (
    <div style={{display:"flex",alignItems:"center",gap:8,padding:"11px 0",borderBottom:"1px solid #E5E7EB"}}>
      <span style={{width:105,fontSize:13,color:"#6B7280",flexShrink:0,fontWeight:500}}>{label}</span>
      <span style={{flex:1,fontSize:14,color:"#3D5068",textAlign:"center"}}>{lyVal}</span>
      <span style={{fontSize:12,color:"#2A2A2A"}}>→</span>
      <span style={{flex:1,fontSize:14,fontWeight:700,color:"#111827",textAlign:"center"}}>{fVal}</span>
      {d && <span style={{fontSize:13,fontWeight:800,color:d.good?"#22C55E":"#EF4444",flexShrink:0,minWidth:58,textAlign:"left"}}>{d.str}</span>}
    </div>
  );
}


function KPI({ icon, label, value, color, sub }) {
  return (
    <div style={{...S.kpiCard, borderRight:`3px solid ${color}`}}>
      <div style={{position:"absolute",top:-10,left:-10,width:60,height:60,borderRadius:"50%",background:color,opacity:0.07,filter:"blur(16px)",pointerEvents:"none"}}/>
      <div style={{fontSize:22,marginBottom:8,lineHeight:1}}>{icon}</div>
      <div style={{fontSize:22,fontWeight:900,color,letterSpacing:-0.8,lineHeight:1,marginBottom:5}}>{value}</div>
      <div style={{color:"#6B7280",fontSize:13,fontWeight:600,marginBottom:sub?2:0}}>{label}</div>
      {sub && <div style={{color:"#3D5068",fontSize:12,fontWeight:500,marginTop:1}}>{sub}</div>}
    </div>
  );
}
function ExpRow({ label, value, total, color }) {
  const pct = total>0 ? Math.min((value/total)*100, 100) : 0;
  return (
    <div style={{marginBottom:12}}>
      <div style={{display:"flex",justifyContent:"space-between",marginBottom:5}}>
        <span style={{fontSize:12,color:"#6B7280",fontWeight:500}}>{label}</span>
        <span style={{fontSize:13,fontWeight:700,color}}>{fmt(value)}</span>
      </div>
      <div style={{height:6,background:"#F8FAFC",borderRadius:4,overflow:"hidden"}}>
        <div style={{width:`${pct}%`,height:"100%",background:`linear-gradient(90deg,${color}99,${color})`,borderRadius:4,transition:"width 0.5s cubic-bezier(0.4,0,0.2,1)"}}/>
      </div>
    </div>
  );
}

const TT={background:"#F1F5F9",border:"1px solid #D1D5DB",borderRadius:10,color:"#374151",fontSize:13,padding:"8px 12px"};
const S={
  // ─── Layout ───
  root:{minHeight:"100vh",background:"#F1F5F9",color:"#111827",fontFamily:"'Heebo','Rubik',sans-serif",position:"relative"},
  amb1:{display:"none"},
  amb2:{display:"none"},

  // ─── Header ───
  header:{display:"flex",justifyContent:"space-between",alignItems:"flex-start",padding:"20px 20px 0",gap:12,background:"#FFFFFF"},
  badge:{display:"inline-flex",alignItems:"center",gap:5,background:"#EFF6FF",border:"1px solid #BFDBFE",color:"#2563EB",fontSize:11,padding:"4px 11px",borderRadius:20,marginBottom:8,fontWeight:700,letterSpacing:0.3},
  title:{margin:0,fontSize:28,fontWeight:900,letterSpacing:-1.2,color:"#111827",lineHeight:1.1},
  sub:{margin:"6px 0 0",color:"#9CA3AF",fontSize:13,fontWeight:500},
  addBtn:{background:"#2563EB",border:"none",color:"#0A0A0A",padding:"13px 20px",borderRadius:14,cursor:"pointer",fontFamily:"inherit",fontWeight:800,fontSize:15,display:"flex",alignItems:"center",gap:8,flexShrink:0,letterSpacing:0.2},
  shiftBtn:{background:"#FFFFFF",border:"1px solid #D1D5DB",color:"#6B7280",padding:"10px 18px",borderRadius:12,cursor:"pointer",fontFamily:"inherit",fontWeight:700,fontSize:13},

  // ─── Nav ───
  nav:{display:"flex",padding:"0 20px",gap:1,borderBottom:"1px solid #E5E7EB",background:"#FFFFFF",overflowX:"auto",overflowY:"hidden",WebkitOverflowScrolling:"touch",scrollbarWidth:"none",msOverflowStyle:"none"},
  navBtn:{padding:"10px 14px",background:"transparent",border:"none",color:"#9CA3AF",cursor:"pointer",fontSize:13,fontWeight:600,borderRadius:"10px 10px 0 0",fontFamily:"inherit",borderBottom:"2px solid transparent",whiteSpace:"nowrap",flexShrink:0},
  navActive:{color:"#2563EB",background:"#FFFFFF",borderBottom:"2px solid #2563EB"},
  navShift: {color:"#111827",background:"#FFFFFF",borderBottom:"2px solid #F5F5F5"},
  navTasks: {color:"#2563EB",background:"#FFFFFF",borderBottom:"2px solid #2563EB"},

  // ─── Content ───
  content:{padding:"18px 20px 100px",background:"#F1F5F9",minHeight:"100vh"},

  // ─── Banners ───
  banner:{borderRadius:12,padding:"13px 16px",fontSize:14,fontWeight:600,marginBottom:14},
  bannerOk:{background:"#22C55E0F",border:"1px solid #22C55E25",color:"#22C55E"},
  bannerWarn:{background:"#F59E0B0F",border:"1px solid #F59E0B25",color:"#F59E0B"},
  alertBox:{background:"#EF44440A",border:"1px solid #EF444425",borderRadius:12,padding:"14px 16px",marginBottom:14},
  alertTitle:{color:"#EF4444",fontWeight:700,fontSize:14,marginBottom:6},
  atag:{background:"#EF44441A",border:"1px solid #EF444430",color:"#EF4444",padding:"5px 12px",borderRadius:20,fontSize:13,fontWeight:600},

  // ─── KPI Grid ───
  kpiGrid:{display:"grid",gridTemplateColumns:"repeat(2,1fr)",gap:10,marginBottom:16},
  kpiCard:{background:"#FFFFFF",borderRadius:16,padding:"16px",border:"1px solid #E5E7EB",position:"relative",overflow:"hidden",boxShadow:"0 1px 4px #0000000D"},

  // ─── Cards ───
  card:{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:16,padding:"18px",marginBottom:12,boxShadow:"0 1px 3px #0000000A"},
  ct:{margin:"0 0 14px",fontSize:11,fontWeight:700,color:"#9CA3AF",textTransform:"uppercase",letterSpacing:1.4},
  catTag:{fontSize:11,color:"#9CA3AF",background:"#F8FAFC",padding:"2px 8px",borderRadius:8,fontWeight:600},

  // ─── Gauge ───
  gaugeTrack:{height:8,background:"#F1F5F9",borderRadius:5,overflow:"hidden",position:"relative"},
  gaugeFill:{height:"100%",borderRadius:5,transition:"width 0.7s cubic-bezier(0.4,0,0.2,1)"},
  gaugeMarker:{position:"absolute",top:0,bottom:0,width:2,background:"#525252",opacity:0.4},

  // ─── Sub-tabs ───
  subBtn:{padding:"8px 16px",background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:22,color:"#9CA3AF",cursor:"pointer",fontSize:13,fontFamily:"inherit",fontWeight:600},
  subBtnActive:{color:"#111827",background:"#F1F5F9",border:"1px solid #D1D5DB"},
  badge2:{position:"absolute",top:-6,left:-6,background:"#EF4444",color:"#fff",fontSize:10,fontWeight:800,borderRadius:"50%",width:18,height:18,display:"flex",alignItems:"center",justifyContent:"center",boxShadow:"0 0 0 2px #0A0A0A"},

  // ─── Form ───
  formCard:{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:18,padding:"22px",boxShadow:"0 1px 4px #0000000D"},
  formTitle:{margin:"0 0 20px",fontSize:20,fontWeight:800,color:"#111827"},
  sec:{fontSize:11,fontWeight:700,color:"#9CA3AF",textTransform:"uppercase",letterSpacing:1.8,margin:"18px 0 12px",paddingBottom:8,borderBottom:"1px solid #E5E7EB"},
  lbl:{fontSize:14,color:"#6B7280",marginBottom:6,display:"block",fontWeight:500},
  inp:{width:"100%",background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:12,padding:"14px",color:"#111827",fontSize:16,fontFamily:"inherit",outline:"none",boxSizing:"border-box",marginBottom:10},
  preview:{background:"#F9FAFB",border:"1px solid #E5E7EB",borderRadius:12,padding:"15px",margin:"4px 0 12px"},
  pr:{display:"flex",justifyContent:"space-between",fontSize:14,marginBottom:6,fontWeight:500},
  saveBtn:{flex:1,padding:"16px",background:"#2563EB",border:"none",borderRadius:12,color:"#0A0A0A",fontWeight:800,fontSize:16,cursor:"pointer",fontFamily:"inherit",letterSpacing:0.3},
  cancelBtn:{padding:"16px 20px",background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:12,color:"#6B7280",cursor:"pointer",fontFamily:"inherit",fontSize:15,fontWeight:600},
  uploadZone:{border:"2px dashed #2A2A2A",borderRadius:14,padding:"36px 20px",textAlign:"center",cursor:"pointer",marginBottom:16,background:"#F8FAFC"},

  // ─── History ───
  histRow:{background:"#FFFFFF",border:"1px solid #E5E7EB",borderRadius:14,padding:"16px",marginBottom:10,display:"flex",gap:12},
  iconBtn:{background:"#F8FAFC",border:"1px solid #D1D5DB",borderRadius:10,padding:"9px 12px",cursor:"pointer",fontSize:14},

  // ─── Empty ───
  empty:{textAlign:"center",padding:"64px 20px",color:"#9CA3AF"},
};
