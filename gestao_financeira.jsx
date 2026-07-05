import React, { useState, useMemo, useRef } from "react";
import {
  PieChart, Pie, Cell, ResponsiveContainer, BarChart, Bar, XAxis, YAxis,
  Tooltip, Legend, CartesianGrid,
} from "recharts";
import * as XLSX from "xlsx";
import {
  LayoutDashboard, Table2, CreditCard, Users, Target, Settings as SettingsIcon,
  Sun, Moon, Plus, Search, Download, Trash2, Pencil, X, Check, QrCode,
  Bell, TrendingUp, TrendingDown, Wallet, ChevronDown, LogOut, Mail, Lock,
  Menu, ArrowLeft, UserPlus, FileSpreadsheet, Receipt, PiggyBank,
  CalendarClock, AlertTriangle, User, Apple, Chrome, Eye, EyeOff, Sparkles,
} from "lucide-react";

/* ------------------------------------------------------------------ */
/*  Tokens & helpers                                                   */
/* ------------------------------------------------------------------ */

const PALETTE = ["#1F6F54", "#B98A2E", "#B0463C", "#3E7C8C", "#7A5C8E", "#5B6B57", "#8C6A3E", "#4A6FA5"];

const THEMES = {
  light: {
    bg: "#EEF1EA", panel: "#FBFAF6", panel2: "#F4F2EA", ink: "#1B2420", inkSoft: "#5B6660",
    rule: "#DBDECB", emerald: "#1F6F54", emeraldSoft: "#E3EEE7", brick: "#B0463C",
    brickSoft: "#F5E4E1", gold: "#8A6412", goldSoft: "#F3E9D3", margin: "#B0463C",
    shadow: "0 1px 2px rgba(27,36,32,0.06), 0 8px 24px rgba(27,36,32,0.05)",
  },
  dark: {
    bg: "#101713", panel: "#17211C", panel2: "#1C2620", ink: "#EAF0E9", inkSoft: "#9FB0A6",
    rule: "#26332C", emerald: "#59CB9B", emeraldSoft: "#1B3226", brick: "#E28277",
    brickSoft: "#3A211E", gold: "#E4B65B", goldSoft: "#332711", margin: "#E28277",
    shadow: "0 1px 2px rgba(0,0,0,0.3), 0 12px 30px rgba(0,0,0,0.35)",
  },
};

const fmtBRL = (v) => (v || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
const fmtDate = (iso) => { const d = new Date(iso + "T00:00:00"); return d.toLocaleDateString("pt-BR"); };
const uid = () => Math.random().toString(36).slice(2, 10);
const todayISO = () => new Date().toISOString().slice(0, 10);
const addMonths = (iso, n) => { const d = new Date(iso + "T00:00:00"); d.setMonth(d.getMonth() + n); return d.toISOString().slice(0, 10); };
const monthKey = (iso) => iso.slice(0, 7);
const thisMonthKey = () => todayISO().slice(0, 7);

/* ------------------------------------------------------------------ */
/*  Seed data                                                          */
/* ------------------------------------------------------------------ */

const seedMembers = [
  { id: "m1", name: "Você", color: PALETTE[0], initial: "V" },
  { id: "m2", name: "Ana", color: PALETTE[4], initial: "A" },
  { id: "m3", name: "Pedro", color: PALETTE[7], initial: "P" },
];

const seedCategories = [
  { id: "c1", name: "Moradia", color: PALETTE[0], type: "expense" },
  { id: "c2", name: "Alimentação", color: PALETTE[1], type: "expense" },
  { id: "c3", name: "Transporte", color: PALETTE[3], type: "expense" },
  { id: "c4", name: "Saúde", color: PALETTE[2], type: "expense" },
  { id: "c5", name: "Lazer", color: PALETTE[4], type: "expense" },
  { id: "c6", name: "Assinaturas", color: PALETTE[6], type: "expense" },
  { id: "c7", name: "Salário", color: PALETTE[0], type: "income" },
  { id: "c8", name: "Freelance", color: PALETTE[7], type: "income" },
];

const tk = thisMonthKey();
const seedTransactions = [
  { id: uid(), date: `${tk}-01`, description: "Salário mensal", categoryId: "c7", memberId: "m1", type: "income", amount: 7200, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-02`, description: "Aluguel", categoryId: "c1", memberId: "m1", type: "expense", amount: 1850, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-03`, description: "Supermercado", categoryId: "c2", memberId: "m2", type: "expense", amount: 640, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-04`, description: "Combustível", categoryId: "c3", memberId: "m3", type: "expense", amount: 220, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-05`, description: "Plano de saúde", categoryId: "c4", memberId: "m1", type: "expense", amount: 480, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-06`, description: "Streaming (Netflix)", categoryId: "c6", memberId: "m1", type: "expense", amount: 44.9, status: "pago", notes: "recorrente" },
  { id: uid(), date: `${tk}-08`, description: "Cinema em família", categoryId: "c5", memberId: "m2", type: "expense", amount: 130, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-10`, description: "Projeto freelance", categoryId: "c8", memberId: "m2", type: "income", amount: 950, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-12`, description: "Farmácia", categoryId: "c4", memberId: "m3", type: "expense", amount: 95.3, status: "pago", notes: "" },
  { id: uid(), date: `${tk}-18`, description: "Restaurante", categoryId: "c2", memberId: "m1", type: "expense", amount: 187, status: "pendente", notes: "" },
];

const seedInstallments = [
  { id: uid(), description: "Notebook Dell", total: 3600, count: 12, value: 300, firstDue: addMonths(`${tk}-05`, -4), memberId: "m1", categoryId: "c1", paid: 4 },
  { id: uid(), description: "Geladeira Brastemp", total: 2400, count: 6, value: 400, firstDue: addMonths(`${tk}-10`, -5), memberId: "m2", categoryId: "c1", paid: 5 },
  { id: uid(), description: "Celular Pedro", total: 1800, count: 10, value: 180, firstDue: addMonths(`${tk}-15`, -1), memberId: "m3", categoryId: "c5", paid: 1 },
];

const seedGoals = [
  { id: uid(), name: "Reserva de emergência", target: 10000, current: 4200 },
  { id: uid(), name: "Viagem em família", target: 6000, current: 1500 },
];

/* ------------------------------------------------------------------ */
/*  Small UI atoms                                                     */
/* ------------------------------------------------------------------ */

function Card({ t, children, style, className = "" }) {
  return (
    <div className={className} style={{ background: t.panel, border: `1px solid ${t.rule}`, borderRadius: 14, boxShadow: t.shadow, ...style }}>
      {children}
    </div>
  );
}

function Btn({ t, children, onClick, variant = "solid", icon: Icon, style, type = "button", disabled }) {
  const base = { display: "inline-flex", alignItems: "center", gap: 8, fontFamily: "'IBM Plex Sans', sans-serif", fontWeight: 600, fontSize: 13.5, borderRadius: 10, padding: "9px 16px", cursor: disabled ? "not-allowed" : "pointer", border: "1px solid transparent", transition: "all .15s ease", opacity: disabled ? 0.5 : 1 };
  const variants = {
    solid: { background: t.emerald, color: "#fff" },
    ghost: { background: "transparent", color: t.ink, border: `1px solid ${t.rule}` },
    danger: { background: t.brickSoft, color: t.brick, border: `1px solid ${t.brick}33` },
    subtle: { background: t.panel2, color: t.ink },
  };
  return (
    <button type={type} disabled={disabled} onClick={onClick} style={{ ...base, ...variants[variant], ...style }}>
      {Icon && <Icon size={16} strokeWidth={2.2} />}
      {children}
    </button>
  );
}

function Field({ t, label, children }) {
  return (
    <label style={{ display: "block", marginBottom: 14 }}>
      <span style={{ display: "block", fontSize: 12, fontWeight: 700, letterSpacing: 0.3, color: t.inkSoft, marginBottom: 6, textTransform: "uppercase" }}>{label}</span>
      {children}
    </label>
  );
}

function inputStyle(t) {
  return { width: "100%", background: t.panel2, border: `1px solid ${t.rule}`, borderRadius: 9, padding: "10px 12px", fontSize: 14, color: t.ink, fontFamily: "'IBM Plex Sans', sans-serif", outline: "none", boxSizing: "border-box" };
}

function Modal({ t, title, onClose, children, width = 480 }) {
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(15,20,17,0.5)", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }} onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} style={{ background: t.panel, borderRadius: 16, width: "100%", maxWidth: width, maxHeight: "90vh", overflowY: "auto", boxShadow: t.shadow, border: `1px solid ${t.rule}` }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "18px 22px", borderBottom: `1px solid ${t.rule}` }}>
          <h3 style={{ margin: 0, fontFamily: "'Fraunces', serif", fontSize: 19, color: t.ink }}>{title}</h3>
          <button onClick={onClose} style={{ background: "none", border: "none", cursor: "pointer", color: t.inkSoft }}><X size={20} /></button>
        </div>
        <div style={{ padding: 22 }}>{children}</div>
      </div>
    </div>
  );
}

function Toast({ t, msg }) {
  if (!msg) return null;
  return (
    <div style={{ position: "fixed", bottom: 22, left: "50%", transform: "translateX(-50%)", background: t.ink, color: t.bg, padding: "12px 20px", borderRadius: 10, fontSize: 13.5, fontWeight: 600, zIndex: 200, boxShadow: t.shadow, display: "flex", alignItems: "center", gap: 8 }}>
      <Check size={16} /> {msg}
    </div>
  );
}

function Avatar({ m, size = 30 }) {
  return (
    <div style={{ width: size, height: size, borderRadius: "50%", background: m.color, color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontSize: size * 0.4, fontWeight: 700, fontFamily: "'IBM Plex Sans',sans-serif", flexShrink: 0 }}>
      {m.initial}
    </div>
  );
}

function FakeQR({ seed, color }) {
  const cells = useMemo(() => {
    let h = 0; for (let i = 0; i < seed.length; i++) h = (h * 31 + seed.charCodeAt(i)) >>> 0;
    const rnd = () => { h = (h * 1103515245 + 12345) >>> 0; return (h >>> 8) % 100; };
    const n = 17; const grid = [];
    for (let y = 0; y < n; y++) for (let x = 0; x < n; x++) {
      const finder = (x < 4 && y < 4) || (x > n - 5 && y < 4) || (x < 4 && y > n - 5);
      grid.push(finder ? ((x % 3 === 0 || y % 3 === 0) ? 1 : (x < 2 || y < 2 ? 1 : 0)) : (rnd() > 55 ? 1 : 0));
    }
    return { grid, n };
  }, [seed]);
  const size = 176; const cell = size / cells.n;
  return (
    <svg width={size} height={size} style={{ background: "#fff", borderRadius: 8, padding: 8, boxSizing: "content-box" }}>
      {cells.grid.map((v, i) => v ? <rect key={i} x={(i % cells.n) * cell} y={Math.floor(i / cells.n) * cell} width={cell} height={cell} fill={color} /> : null)}
    </svg>
  );
}

/* ------------------------------------------------------------------ */
/*  Auth screen                                                        */
/* ------------------------------------------------------------------ */

function AuthScreen({ t, onLogin, mode, setMode }) {
  const [showPass, setShowPass] = useState(false);
  return (
    <div style={{ minHeight: "100vh", background: t.bg, display: "flex", alignItems: "center", justifyContent: "center", padding: 20, fontFamily: "'IBM Plex Sans',sans-serif" }}>
      <div style={{ display: "flex", width: "100%", maxWidth: 920, borderRadius: 20, overflow: "hidden", boxShadow: t.shadow, border: `1px solid ${t.rule}` }}>
        <div style={{ flex: 1, background: `linear-gradient(160deg, ${t.emerald}, #123527)`, color: "#fff", padding: 44, display: "flex", flexDirection: "column", justifyContent: "space-between", minHeight: 560 }} className="hidden md-flex-col">
          <div>
            <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 30 }}>
              <div style={{ width: 34, height: 34, borderRadius: 9, background: "rgba(255,255,255,0.18)", display: "flex", alignItems: "center", justifyContent: "center" }}><Wallet size={18} /></div>
              <span style={{ fontFamily: "'Fraunces',serif", fontSize: 20 }}>Razão Família</span>
            </div>
            <h1 style={{ fontFamily: "'Fraunces',serif", fontWeight: 500, fontSize: 30, lineHeight: 1.25, margin: 0 }}>Sua planilha financeira,{"\n"}viva e automática.</h1>
            <p style={{ opacity: 0.85, fontSize: 14.5, marginTop: 16, lineHeight: 1.6 }}>Controle receitas, despesas, parcelamentos e pagamentos de toda a família em um só lugar — como um livro-caixa que se atualiza sozinho.</p>
          </div>
          <div style={{ fontSize: 12.5, opacity: 0.75, borderTop: "1px solid rgba(255,255,255,0.2)", paddingTop: 16 }}>
            Ambiente de demonstração — dados fictícios, sem persistência.
          </div>
        </div>

        <div style={{ flex: 1, background: t.panel, padding: 44, minWidth: 320 }}>
          <div style={{ display: "flex", gap: 22, marginBottom: 28, borderBottom: `1px solid ${t.rule}` }}>
            {["login", "signup"].map((tb) => (
              <button key={tb} onClick={() => setMode(tb)} style={{ background: "none", border: "none", cursor: "pointer", padding: "0 0 12px", fontSize: 14, fontWeight: 700, color: mode === tb ? t.emerald : t.inkSoft, borderBottom: mode === tb ? `2px solid ${t.emerald}` : "2px solid transparent" }}>
                {tb === "login" ? "Entrar" : "Criar conta"}
              </button>
            ))}
          </div>

          {mode === "forgot" ? (
            <div>
              <button onClick={() => setMode("login")} style={{ background: "none", border: "none", cursor: "pointer", color: t.inkSoft, display: "flex", alignItems: "center", gap: 6, fontSize: 13, marginBottom: 18 }}><ArrowLeft size={15} /> Voltar</button>
              <h2 style={{ fontFamily: "'Fraunces',serif", fontSize: 20, marginTop: 0 }}>Recuperar senha</h2>
              <p style={{ color: t.inkSoft, fontSize: 13.5, marginTop: -6 }}>Informe seu e-mail para receber o link de redefinição.</p>
              <Field t={t} label="E-mail"><input style={inputStyle(t)} placeholder="voce@email.com" /></Field>
              <Btn t={t} onClick={() => onLogin("toast", "Link de recuperação enviado (demonstração)")} style={{ width: "100%", justifyContent: "center" }}>Enviar link</Btn>
            </div>
          ) : (
            <div>
              <h2 style={{ fontFamily: "'Fraunces',serif", fontSize: 22, marginTop: 0, marginBottom: 4 }}>{mode === "login" ? "Bem-vindo de volta" : "Vamos começar"}</h2>
              <p style={{ color: t.inkSoft, fontSize: 13.5, marginTop: 0, marginBottom: 22 }}>{mode === "login" ? "Acesse seu painel financeiro." : "Crie sua conta individual ou familiar."}</p>

              {mode === "signup" && (
                <Field t={t} label="Nome completo"><input style={inputStyle(t)} placeholder="Seu nome" /></Field>
              )}
              <Field t={t} label="E-mail">
                <div style={{ position: "relative" }}>
                  <Mail size={15} style={{ position: "absolute", left: 12, top: 12, color: t.inkSoft }} />
                  <input style={{ ...inputStyle(t), paddingLeft: 34 }} placeholder="voce@email.com" />
                </div>
              </Field>
              <Field t={t} label="Senha">
                <div style={{ position: "relative" }}>
                  <Lock size={15} style={{ position: "absolute", left: 12, top: 12, color: t.inkSoft }} />
                  <input type={showPass ? "text" : "password"} style={{ ...inputStyle(t), paddingLeft: 34, paddingRight: 34 }} placeholder="••••••••" />
                  <button onClick={() => setShowPass(!showPass)} style={{ position: "absolute", right: 10, top: 9, background: "none", border: "none", cursor: "pointer", color: t.inkSoft }}>
                    {showPass ? <EyeOff size={16} /> : <Eye size={16} />}
                  </button>
                </div>
              </Field>

              {mode === "login" && (
                <div style={{ textAlign: "right", marginTop: -8, marginBottom: 18 }}>
                  <button onClick={() => setMode("forgot")} style={{ background: "none", border: "none", cursor: "pointer", color: t.emerald, fontSize: 12.5, fontWeight: 600 }}>Esqueci minha senha</button>
                </div>
              )}

              <Btn t={t} onClick={() => onLogin("app")} style={{ width: "100%", justifyContent: "center", marginBottom: 14 }}>{mode === "login" ? "Entrar" : "Criar conta"}</Btn>

              <div style={{ display: "flex", alignItems: "center", gap: 10, margin: "16px 0", color: t.inkSoft, fontSize: 12 }}>
                <div style={{ flex: 1, height: 1, background: t.rule }} /> ou continue com <div style={{ flex: 1, height: 1, background: t.rule }} />
              </div>
              <div style={{ display: "flex", gap: 10 }}>
                <Btn t={t} variant="ghost" onClick={() => onLogin("toast", "Login com Google (integração de exemplo)")} style={{ flex: 1, justifyContent: "center" }} icon={Chrome}>Google</Btn>
                <Btn t={t} variant="ghost" onClick={() => onLogin("toast", "Login com Apple (integração de exemplo)")} style={{ flex: 1, justifyContent: "center" }} icon={Apple}>Apple</Btn>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Dashboard                                                          */
/* ------------------------------------------------------------------ */

function StatCard({ t, label, value, icon: Icon, tone }) {
  const tones = { emerald: [t.emerald, t.emeraldSoft], brick: [t.brick, t.brickSoft], gold: [t.gold, t.goldSoft], ink: [t.ink, t.panel2] };
  const [fg, bgc] = tones[tone];
  return (
    <Card t={t} style={{ padding: 18, flex: 1, minWidth: 160 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
        <span style={{ fontSize: 12, fontWeight: 700, color: t.inkSoft, textTransform: "uppercase", letterSpacing: 0.4 }}>{label}</span>
        <div style={{ width: 30, height: 30, borderRadius: 8, background: bgc, display: "flex", alignItems: "center", justifyContent: "center" }}>
          <Icon size={15} color={fg} />
        </div>
      </div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 23, fontWeight: 600, color: t.ink, marginTop: 10, fontVariantNumeric: "tabular-nums" }}>{fmtBRL(value)}</div>
    </Card>
  );
}

function Dashboard({ t, transactions, categories, members, installments }) {
  const monthTx = transactions.filter((x) => monthKey(x.date) === thisMonthKey());
  const income = monthTx.filter((x) => x.type === "income").reduce((s, x) => s + x.amount, 0);
  const expense = monthTx.filter((x) => x.type === "expense").reduce((s, x) => s + x.amount, 0);
  const yearExpense = transactions.filter((x) => x.date.slice(0, 4) === todayISO().slice(0, 4) && x.type === "expense").reduce((s, x) => s + x.amount, 0);
  const saldo = income - expense;

  const catData = categories.filter((c) => c.type === "expense").map((c) => ({
    name: c.name, value: monthTx.filter((x) => x.categoryId === c.id).reduce((s, x) => s + x.amount, 0), color: c.color,
  })).filter((d) => d.value > 0);

  const memberData = members.map((m) => ({
    name: m.name, gasto: monthTx.filter((x) => x.memberId === m.id && x.type === "expense").reduce((s, x) => s + x.amount, 0), color: m.color,
  }));

  const upcoming = installments.filter((i) => i.paid < i.count).map((i) => ({ ...i, next: addMonths(i.firstDue, i.paid) }))
    .sort((a, b) => a.next.localeCompare(b.next)).slice(0, 5);

  const inProgress = installments.filter((i) => i.paid < i.count).length;
  const done = installments.filter((i) => i.paid >= i.count).length;

  return (
    <div>
      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 18 }}>
        <StatCard t={t} label="Saldo do mês" value={saldo} icon={Wallet} tone={saldo >= 0 ? "emerald" : "brick"} />
        <StatCard t={t} label="Receitas do mês" value={income} icon={TrendingUp} tone="emerald" />
        <StatCard t={t} label="Despesas do mês" value={expense} icon={TrendingDown} tone="brick" />
        <StatCard t={t} label="Gasto no ano" value={yearExpense} icon={CalendarClock} tone="gold" />
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap" }}>
        <Card t={t} style={{ padding: 20, flex: "2 1 380px" }}>
          <h4 style={{ margin: "0 0 14px", fontFamily: "'Fraunces',serif", fontSize: 16, color: t.ink }}>Gastos por membro da família</h4>
          <div style={{ height: 220 }}>
            <ResponsiveContainer>
              <BarChart data={memberData}>
                <CartesianGrid stroke={t.rule} vertical={false} />
                <XAxis dataKey="name" tick={{ fill: t.inkSoft, fontSize: 12 }} axisLine={{ stroke: t.rule }} tickLine={false} />
                <YAxis tick={{ fill: t.inkSoft, fontSize: 11 }} axisLine={false} tickLine={false} width={70} tickFormatter={(v) => fmtBRL(v)} />
                <Tooltip formatter={(v) => fmtBRL(v)} contentStyle={{ background: t.panel, border: `1px solid ${t.rule}`, borderRadius: 8, fontSize: 12 }} />
                <Bar dataKey="gasto" radius={[6, 6, 0, 0]}>
                  {memberData.map((d, i) => <Cell key={i} fill={d.color} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card t={t} style={{ padding: 20, flex: "1 1 260px" }}>
          <h4 style={{ margin: "0 0 14px", fontFamily: "'Fraunces',serif", fontSize: 16, color: t.ink }}>Gastos por categoria</h4>
          <div style={{ height: 220 }}>
            <ResponsiveContainer>
              <PieChart>
                <Pie data={catData} dataKey="value" nameKey="name" innerRadius={45} outerRadius={78} paddingAngle={2}>
                  {catData.map((d, i) => <Cell key={i} fill={d.color} />)}
                </Pie>
                <Tooltip formatter={(v) => fmtBRL(v)} contentStyle={{ background: t.panel, border: `1px solid ${t.rule}`, borderRadius: 8, fontSize: 12 }} />
              </PieChart>
            </ResponsiveContainer>
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginTop: 6 }}>
            {catData.map((d, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 11.5, color: t.inkSoft }}>
                <span style={{ width: 8, height: 8, borderRadius: 2, background: d.color, display: "inline-block" }} /> {d.name}
              </div>
            ))}
          </div>
        </Card>
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginTop: 14 }}>
        <Card t={t} style={{ padding: 20, flex: "1 1 300px" }}>
          <h4 style={{ margin: "0 0 6px", fontFamily: "'Fraunces',serif", fontSize: 16, color: t.ink }}>Próximos vencimentos</h4>
          <p style={{ margin: "0 0 12px", fontSize: 12, color: t.inkSoft }}>{inProgress} parcelamentos em andamento · {done} quitados</p>
          {upcoming.map((i) => (
            <div key={i.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "9px 0", borderTop: `1px solid ${t.rule}` }}>
              <div>
                <div style={{ fontSize: 13.5, fontWeight: 600, color: t.ink }}>{i.description}</div>
                <div style={{ fontSize: 11.5, color: t.inkSoft }}>Parcela {i.paid + 1}/{i.count} · vence {fmtDate(i.next)}</div>
              </div>
              <div style={{ fontFamily: "'IBM Plex Mono',monospace", fontWeight: 600, color: t.brick, fontSize: 13.5 }}>{fmtBRL(i.value)}</div>
            </div>
          ))}
          {upcoming.length === 0 && <p style={{ color: t.inkSoft, fontSize: 13 }}>Nenhuma parcela pendente. 🎉</p>}
        </Card>

        <Card t={t} style={{ padding: 20, flex: "1 1 260px", position: "relative", overflow: "hidden" }}>
          <div style={{ position: "absolute", left: 0, top: 0, bottom: 0, width: 3, background: t.margin }} />
          <h4 style={{ margin: "0 0 14px", fontFamily: "'Fraunces',serif", fontSize: 16, color: t.ink }}>Resumo do livro-caixa</h4>
          <Row t={t} label="Total de lançamentos" value={transactions.length} plain />
          <Row t={t} label="Receitas totais (ano)" value={fmtBRL(transactions.filter(x=>x.type==='income'&&x.date.slice(0,4)===todayISO().slice(0,4)).reduce((s,x)=>s+x.amount,0))} plain />
          <Row t={t} label="Despesas totais (ano)" value={fmtBRL(yearExpense)} plain />
          <Row t={t} label="Membros da família" value={members.length} plain />
        </Card>
      </div>
    </div>
  );
}

function Row({ t, label, value, plain }) {
  return (
    <div style={{ display: "flex", justifyContent: "space-between", padding: "8px 0", borderTop: `1px solid ${t.rule}`, fontSize: 13 }}>
      <span style={{ color: t.inkSoft }}>{label}</span>
      <span style={{ fontWeight: 700, color: t.ink, fontFamily: plain ? "'IBM Plex Mono',monospace" : "inherit" }}>{value}</span>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Transactions (spreadsheet)                                         */
/* ------------------------------------------------------------------ */

function TransactionsView({ t, transactions, setTransactions, categories, members, customFields, setCustomFields, notify }) {
  const [search, setSearch] = useState("");
  const [filterCat, setFilterCat] = useState("all");
  const [filterMember, setFilterMember] = useState("all");
  const [sortKey, setSortKey] = useState("date");
  const [sortDir, setSortDir] = useState("desc");
  const [modal, setModal] = useState(null); // {mode:'new'|'edit', row}
  const [exportOpen, setExportOpen] = useState(false);

  const rows = useMemo(() => {
    let r = transactions.filter((x) =>
      (x.description.toLowerCase().includes(search.toLowerCase())) &&
      (filterCat === "all" || x.categoryId === filterCat) &&
      (filterMember === "all" || x.memberId === filterMember)
    );
    r.sort((a, b) => {
      let av = a[sortKey], bv = b[sortKey];
      if (sortKey === "amount") { av = a.amount; bv = b.amount; }
      if (av < bv) return sortDir === "asc" ? -1 : 1;
      if (av > bv) return sortDir === "asc" ? 1 : -1;
      return 0;
    });
    return r;
  }, [transactions, search, filterCat, filterMember, sortKey, sortDir]);

  const toggleSort = (k) => { if (sortKey === k) setSortDir(sortDir === "asc" ? "desc" : "asc"); else { setSortKey(k); setSortDir("desc"); } };

  const catOf = (id) => categories.find((c) => c.id === id);
  const memberOf = (id) => members.find((m) => m.id === id);

  const remove = (id) => { setTransactions(transactions.filter((x) => x.id !== id)); notify("Lançamento excluído"); };

  const save = (data) => {
    if (modal.mode === "new") setTransactions([{ ...data, id: uid() }, ...transactions]);
    else setTransactions(transactions.map((x) => x.id === data.id ? data : x));
    setModal(null); notify("Lançamento salvo");
  };

  const addCustomField = () => {
    const label = prompt("Nome do novo campo personalizado:");
    if (label) setCustomFields([...customFields, { id: uid(), label }]);
  };

  const exportRows = rows.map((r) => ({
    Data: fmtDate(r.date), Descrição: r.description, Categoria: catOf(r.categoryId)?.name || "",
    Membro: memberOf(r.memberId)?.name || "", Tipo: r.type === "income" ? "Receita" : "Despesa",
    Valor: r.amount, Status: r.status, Observações: r.notes,
    ...Object.fromEntries(customFields.map((f) => [f.label, r.custom?.[f.id] || ""])),
  }));

  const exportCSV = () => {
    const headers = Object.keys(exportRows[0] || { Data: "" });
    const csv = [headers.join(";"), ...exportRows.map((r) => headers.map((h) => `"${String(r[h]).replace(/"/g, '""')}"`).join(";"))].join("\n");
    const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = "lancamentos.csv"; a.click();
    notify("CSV exportado"); setExportOpen(false);
  };
  const exportXLSX = () => {
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Lançamentos");
    XLSX.writeFile(wb, "lancamentos.xlsx"); notify("Excel exportado"); setExportOpen(false);
  };
  const exportPDF = () => { window.print(); setExportOpen(false); };

  const th = (label, key) => (
    <th onClick={() => toggleSort(key)} style={{ textAlign: "left", padding: "10px 12px", fontSize: 11.5, textTransform: "uppercase", letterSpacing: 0.4, color: t.inkSoft, cursor: "pointer", whiteSpace: "nowrap", borderBottom: `1px solid ${t.rule}` }}>
      {label} {sortKey === key && (sortDir === "asc" ? "↑" : "↓")}
    </th>
  );

  return (
    <div>
      <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center", marginBottom: 16 }}>
        <div style={{ position: "relative", flex: "1 1 220px" }}>
          <Search size={15} style={{ position: "absolute", left: 10, top: 10, color: t.inkSoft }} />
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Buscar lançamento..." style={{ ...inputStyle(t), paddingLeft: 32 }} />
        </div>
        <select value={filterCat} onChange={(e) => setFilterCat(e.target.value)} style={{ ...inputStyle(t), width: 160 }}>
          <option value="all">Todas categorias</option>
          {categories.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
        </select>
        <select value={filterMember} onChange={(e) => setFilterMember(e.target.value)} style={{ ...inputStyle(t), width: 140 }}>
          <option value="all">Todos membros</option>
          {members.map((m) => <option key={m.id} value={m.id}>{m.name}</option>)}
        </select>
        <div style={{ position: "relative" }}>
          <Btn t={t} variant="ghost" icon={Download} onClick={() => setExportOpen(!exportOpen)}>Exportar <ChevronDown size={14} /></Btn>
          {exportOpen && (
            <div style={{ position: "absolute", right: 0, top: 42, background: t.panel, border: `1px solid ${t.rule}`, borderRadius: 10, boxShadow: t.shadow, zIndex: 20, minWidth: 160 }}>
              <button onClick={exportCSV} style={menuItemStyle(t)}>CSV</button>
              <button onClick={exportXLSX} style={menuItemStyle(t)}>Excel (.xlsx)</button>
              <button onClick={exportPDF} style={menuItemStyle(t)}>Imprimir / PDF</button>
            </div>
          )}
        </div>
        <Btn t={t} variant="ghost" icon={Plus} onClick={addCustomField}>Novo campo</Btn>
        <Btn t={t} icon={Plus} onClick={() => setModal({ mode: "new", row: { date: todayISO(), description: "", categoryId: categories[0].id, memberId: members[0].id, type: "expense", amount: "", status: "pendente", notes: "", custom: {} } })}>Novo lançamento</Btn>
      </div>

      <Card t={t} style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13.5 }}>
          <thead>
            <tr>
              {th("Data", "date")}{th("Descrição", "description")}{th("Categoria", "categoryId")}{th("Membro", "memberId")}{th("Tipo", "type")}{th("Valor", "amount")}{th("Status", "status")}
              {customFields.map((f) => <th key={f.id} style={{ textAlign: "left", padding: "10px 12px", fontSize: 11.5, color: t.inkSoft, borderBottom: `1px solid ${t.rule}` }}>{f.label}</th>)}
              <th style={{ borderBottom: `1px solid ${t.rule}` }}></th>
            </tr>
          </thead>
          <tbody>
            {rows.map((r, idx) => {
              const cat = catOf(r.categoryId); const mem = memberOf(r.memberId);
              return (
                <tr key={r.id} style={{ background: idx % 2 ? t.panel2 : "transparent" }}>
                  <td style={tdStyle(t)}>{fmtDate(r.date)}</td>
                  <td style={{ ...tdStyle(t), fontWeight: 600 }}>{r.description}</td>
                  <td style={tdStyle(t)}><span style={pillStyle(cat?.color)}>{cat?.name}</span></td>
                  <td style={tdStyle(t)}><div style={{ display: "flex", alignItems: "center", gap: 6 }}>{mem && <Avatar m={mem} size={20} />} {mem?.name}</div></td>
                  <td style={tdStyle(t)}>{r.type === "income" ? <span style={{ color: t.emerald, fontWeight: 700 }}>Receita</span> : <span style={{ color: t.brick, fontWeight: 700 }}>Despesa</span>}</td>
                  <td style={{ ...tdStyle(t), fontFamily: "'IBM Plex Mono',monospace", fontWeight: 700, color: r.type === "income" ? t.emerald : t.ink }}>{fmtBRL(r.amount)}</td>
                  <td style={tdStyle(t)}><span style={pillStyle(r.status === "pago" ? t.emerald : t.gold)}>{r.status}</span></td>
                  {customFields.map((f) => <td key={f.id} style={tdStyle(t)}>{r.custom?.[f.id] || "—"}</td>)}
                  <td style={{ ...tdStyle(t), whiteSpace: "nowrap" }}>
                    <button onClick={() => setModal({ mode: "edit", row: r })} style={iconBtnStyle(t)}><Pencil size={14} /></button>
                    <button onClick={() => remove(r.id)} style={iconBtnStyle(t)}><Trash2 size={14} color={t.brick} /></button>
                  </td>
                </tr>
              );
            })}
            {rows.length === 0 && <tr><td colSpan={9} style={{ padding: 30, textAlign: "center", color: t.inkSoft }}>Nenhum lançamento encontrado.</td></tr>}
          </tbody>
        </table>
      </Card>

      {modal && (
        <Modal t={t} title={modal.mode === "new" ? "Novo lançamento" : "Editar lançamento"} onClose={() => setModal(null)}>
          <TxForm t={t} row={modal.row} categories={categories} members={members} customFields={customFields} onSave={save} />
        </Modal>
      )}
    </div>
  );
}

const tdStyle = (t) => ({ padding: "10px 12px", borderBottom: `1px solid ${t.rule}`, color: t.ink, whiteSpace: "nowrap" });
const iconBtnStyle = (t) => ({ background: "none", border: "none", cursor: "pointer", padding: 5, color: t.inkSoft });
const pillStyle = (color) => ({ background: color + "22", color, padding: "3px 9px", borderRadius: 999, fontSize: 11.5, fontWeight: 700, whiteSpace: "nowrap" });
const menuItemStyle = (t) => ({ display: "block", width: "100%", textAlign: "left", background: "none", border: "none", padding: "10px 14px", fontSize: 13, cursor: "pointer", color: t.ink });

function TxForm({ t, row, categories, members, customFields, onSave }) {
  const [f, setF] = useState(row);
  const set = (k, v) => setF({ ...f, [k]: v });
  return (
    <div>
      <Field t={t} label="Descrição"><input style={inputStyle(t)} value={f.description} onChange={(e) => set("description", e.target.value)} /></Field>
      <div style={{ display: "flex", gap: 12 }}>
        <div style={{ flex: 1 }}><Field t={t} label="Data"><input type="date" style={inputStyle(t)} value={f.date} onChange={(e) => set("date", e.target.value)} /></Field></div>
        <div style={{ flex: 1 }}><Field t={t} label="Valor"><input type="number" step="0.01" style={inputStyle(t)} value={f.amount} onChange={(e) => set("amount", parseFloat(e.target.value) || 0)} /></Field></div>
      </div>
      <div style={{ display: "flex", gap: 12 }}>
        <div style={{ flex: 1 }}><Field t={t} label="Tipo"><select style={inputStyle(t)} value={f.type} onChange={(e) => set("type", e.target.value)}><option value="expense">Despesa</option><option value="income">Receita</option></select></Field></div>
        <div style={{ flex: 1 }}><Field t={t} label="Status"><select style={inputStyle(t)} value={f.status} onChange={(e) => set("status", e.target.value)}><option value="pago">Pago</option><option value="pendente">Pendente</option></select></Field></div>
      </div>
      <div style={{ display: "flex", gap: 12 }}>
        <div style={{ flex: 1 }}><Field t={t} label="Categoria"><select style={inputStyle(t)} value={f.categoryId} onChange={(e) => set("categoryId", e.target.value)}>{categories.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}</select></Field></div>
        <div style={{ flex: 1 }}><Field t={t} label="Membro"><select style={inputStyle(t)} value={f.memberId} onChange={(e) => set("memberId", e.target.value)}>{members.map((m) => <option key={m.id} value={m.id}>{m.name}</option>)}</select></Field></div>
      </div>
      <Field t={t} label="Observações / comprovante (texto)"><textarea style={{ ...inputStyle(t), minHeight: 60 }} value={f.notes} onChange={(e) => set("notes", e.target.value)} placeholder="Anote detalhes ou referência do comprovante..." /></Field>
      {customFields.map((cf) => (
        <Field key={cf.id} t={t} label={cf.label}><input style={inputStyle(t)} value={f.custom?.[cf.id] || ""} onChange={(e) => set("custom", { ...f.custom, [cf.id]: e.target.value })} /></Field>
      ))}
      <Btn t={t} onClick={() => onSave(f)} style={{ width: "100%", justifyContent: "center", marginTop: 6 }} icon={Check}>Salvar lançamento</Btn>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Installments                                                       */
/* ------------------------------------------------------------------ */

function InstallmentsView({ t, installments, setInstallments, categories, members, notify, onPay }) {
  const [modal, setModal] = useState(false);

  const addInstallment = (data) => {
    setInstallments([{ ...data, id: uid(), paid: 0 }, ...installments]);
    setModal(false); notify("Parcelamento cadastrado");
  };

  const markPaid = (inst) => {
    setInstallments(installments.map((i) => i.id === inst.id ? { ...i, paid: Math.min(i.count, i.paid + 1) } : i));
    onPay(inst);
  };

  const remove = (id) => setInstallments(installments.filter((i) => i.id !== id));

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 16 }}>
        <Btn t={t} icon={Plus} onClick={() => setModal(true)}>Novo parcelamento</Btn>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(300px,1fr))", gap: 14 }}>
        {installments.map((i) => {
          const cat = categories.find((c) => c.id === i.categoryId); const mem = members.find((m) => m.id === i.memberId);
          const quitado = i.paid >= i.count; const pct = Math.round((i.paid / i.count) * 100);
          const next = quitado ? null : addMonths(i.firstDue, i.paid);
          return (
            <Card key={i.id} t={t} style={{ padding: 18, position: "relative", overflow: "hidden" }}>
              <div style={{ position: "absolute", left: 0, top: 0, bottom: 0, width: 3, background: quitado ? t.emerald : t.margin }} />
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                <div>
                  <div style={{ fontWeight: 700, fontSize: 15, color: t.ink }}>{i.description}</div>
                  <div style={{ fontSize: 12, color: t.inkSoft, display: "flex", alignItems: "center", gap: 6, marginTop: 3 }}>
                    {mem && <Avatar m={mem} size={18} />} {mem?.name} · <span style={pillStyle(cat?.color)}>{cat?.name}</span>
                  </div>
                </div>
                <button onClick={() => remove(i.id)} style={iconBtnStyle(t)}><Trash2 size={14} color={t.brick} /></button>
              </div>

              <div style={{ marginTop: 14 }}>
                <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12, color: t.inkSoft, marginBottom: 5 }}>
                  <span>{i.paid}/{i.count} parcelas pagas</span><span>{pct}%</span>
                </div>
                <div style={{ height: 7, borderRadius: 99, background: t.rule, overflow: "hidden" }}>
                  <div style={{ height: "100%", width: `${pct}%`, background: quitado ? t.emerald : t.gold, borderRadius: 99 }} />
                </div>
              </div>

              <div style={{ display: "flex", justifyContent: "space-between", marginTop: 14, fontSize: 13 }}>
                <div><div style={{ color: t.inkSoft, fontSize: 11 }}>Valor da parcela</div><div style={{ fontFamily: "'IBM Plex Mono',monospace", fontWeight: 700 }}>{fmtBRL(i.value)}</div></div>
                <div style={{ textAlign: "right" }}><div style={{ color: t.inkSoft, fontSize: 11 }}>{quitado ? "Status" : "Próximo vencimento"}</div>
                  <div style={{ fontWeight: 700, color: quitado ? t.emerald : t.ink }}>{quitado ? "Quitado ✓" : fmtDate(next)}</div>
                </div>
              </div>

              {!quitado && (
                <Btn t={t} variant="subtle" style={{ width: "100%", justifyContent: "center", marginTop: 14 }} icon={CreditCard} onClick={() => markPaid(i)}>Pagar parcela {i.paid + 1}/{i.count}</Btn>
              )}
            </Card>
          );
        })}
      </div>

      {modal && (
        <Modal t={t} title="Novo parcelamento" onClose={() => setModal(false)}>
          <InstallmentForm t={t} categories={categories} members={members} onSave={addInstallment} />
        </Modal>
      )}
    </div>
  );
}

function InstallmentForm({ t, categories, members, onSave }) {
  const [f, setF] = useState({ description: "", total: "", count: 12, value: "", firstDue: todayISO(), categoryId: categories[0].id, memberId: members[0].id });
  const set = (k, v) => setF({ ...f, [k]: v });
  const autoValue = () => { if (f.total && f.count) set("value", +(f.total / f.count).toFixed(2)); };
  return (
    <div>
      <Field t={t} label="Descrição da compra"><input style={inputStyle(t)} value={f.description} onChange={(e) => set("description", e.target.value)} placeholder="Ex: Notebook, Geladeira..." /></Field>
      <div style={{ display: "flex", gap: 12 }}>
        <div style={{ flex: 1 }}><Field t={t} label="Valor total"><input type="number" style={inputStyle(t)} value={f.total} onChange={(e) => set("total", parseFloat(e.target.value) || 0)} onBlur={autoValue} /></Field></div>
        <div style={{ flex: 1 }}><Field t={t} label="Nº de parcelas"><input type="number" style={inputStyle(t)} value={f.count} onChange={(e) => set("count", parseInt(e.target.value) || 1)} onBlur={autoValue} /></Field></div>
      </div>
      <div style={{ display: "flex", gap: 12 }}>
        <div style={{ flex: 1 }}><Field t={t} label="Valor da parcela"><input type="number" style={inputStyle(t)} value={f.value} onChange={(e) => set("value", parseFloat(e.target.value) || 0)} /></Field></div>
        <div style={{ flex: 1 }}><Field t={t} label="Data da 1ª cobrança"><input type="date" style={inputStyle(t)} value={f.firstDue} onChange={(e) => set("firstDue", e.target.value)} /></Field></div>
      </div>
      <div style={{ display: "flex", gap: 12 }}>
        <div style={{ flex: 1 }}><Field t={t} label="Categoria"><select style={inputStyle(t)} value={f.categoryId} onChange={(e) => set("categoryId", e.target.value)}>{categories.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}</select></Field></div>
        <div style={{ flex: 1 }}><Field t={t} label="Responsável"><select style={inputStyle(t)} value={f.memberId} onChange={(e) => set("memberId", e.target.value)}>{members.map((m) => <option key={m.id} value={m.id}>{m.name}</option>)}</select></Field></div>
      </div>
      <p style={{ fontSize: 12, color: t.inkSoft, marginTop: -6 }}>O sistema calcula automaticamente as parcelas restantes, o próximo vencimento e remove o parcelamento das cobranças futuras assim que for quitado.</p>
      <Btn t={t} onClick={() => onSave(f)} style={{ width: "100%", justifyContent: "center" }} icon={Check}>Cadastrar parcelamento</Btn>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Payments                                                            */
/* ------------------------------------------------------------------ */

function PaymentsView({ t, history }) {
  const downloadReceipt = (p) => {
    const text = `COMPROVANTE DE PAGAMENTO\n\nDescrição: ${p.description}\nValor: ${fmtBRL(p.amount)}\nMétodo: ${p.method}\nData: ${fmtDate(p.date)}\nID da transação: ${p.id}\n\nDocumento de demonstração.`;
    const blob = new Blob([text], { type: "text/plain" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = `comprovante-${p.id}.txt`; a.click();
  };
  return (
    <Card t={t} style={{ padding: 4 }}>
      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13.5 }}>
        <thead><tr>
          {["Data", "Descrição", "Método", "Valor", "Status", ""].map((h) => <th key={h} style={{ textAlign: "left", padding: "12px 16px", fontSize: 11.5, color: t.inkSoft, textTransform: "uppercase", borderBottom: `1px solid ${t.rule}` }}>{h}</th>)}
        </tr></thead>
        <tbody>
          {history.map((p, idx) => (
            <tr key={p.id} style={{ background: idx % 2 ? t.panel2 : "transparent" }}>
              <td style={tdStyle(t)}>{fmtDate(p.date)}</td>
              <td style={{ ...tdStyle(t), fontWeight: 600 }}>{p.description}</td>
              <td style={tdStyle(t)}><span style={pillStyle(p.method === "PIX" ? t.emerald : t.gold)}>{p.method}</span></td>
              <td style={{ ...tdStyle(t), fontFamily: "'IBM Plex Mono',monospace", fontWeight: 700 }}>{fmtBRL(p.amount)}</td>
              <td style={tdStyle(t)}><span style={pillStyle(t.emerald)}>Confirmado</span></td>
              <td style={tdStyle(t)}><Btn t={t} variant="ghost" icon={Receipt} onClick={() => downloadReceipt(p)}>Comprovante</Btn></td>
            </tr>
          ))}
          {history.length === 0 && <tr><td colSpan={6} style={{ padding: 30, textAlign: "center", color: t.inkSoft }}>Nenhum pagamento registrado ainda.</td></tr>}
        </tbody>
      </table>
    </Card>
  );
}

function PaymentModal({ t, inst, onClose, onConfirm }) {
  const [method, setMethod] = useState("pix");
  const pixCode = `00020126360014BR.GOV.BCB.PIX0114demo@razao.app5204000053039865406${inst.value.toFixed(2)}5802BR6009SAO PAULO`;
  return (
    <Modal t={t} title={`Pagar: ${inst.description}`} onClose={onClose} width={420}>
      <div style={{ display: "flex", gap: 8, marginBottom: 18 }}>
        <button onClick={() => setMethod("pix")} style={{ ...tabBtn(t), ...(method === "pix" ? tabActive(t) : {}) }}><QrCode size={14} /> PIX</button>
        <button onClick={() => setMethod("card")} style={{ ...tabBtn(t), ...(method === "card" ? tabActive(t) : {}) }}><CreditCard size={14} /> Cartão</button>
      </div>
      <div style={{ textAlign: "center", fontFamily: "'IBM Plex Mono',monospace", fontSize: 26, fontWeight: 700, color: t.ink, marginBottom: 16 }}>{fmtBRL(inst.value)}</div>

      {method === "pix" ? (
        <div style={{ textAlign: "center" }}>
          <FakeQR seed={pixCode} color={t.ink} />
          <p style={{ fontSize: 11, color: t.inkSoft, marginTop: 10 }}>QR Code de demonstração — não é um pagamento real</p>
          <div style={{ background: t.panel2, borderRadius: 8, padding: "8px 10px", fontSize: 11, wordBreak: "break-all", color: t.inkSoft, border: `1px solid ${t.rule}` }}>{pixCode}</div>
        </div>
      ) : (
        <div>
          <Field t={t} label="Número do cartão"><input style={inputStyle(t)} placeholder="0000 0000 0000 0000" /></Field>
          <div style={{ display: "flex", gap: 12 }}>
            <div style={{ flex: 1 }}><Field t={t} label="Validade"><input style={inputStyle(t)} placeholder="MM/AA" /></Field></div>
            <div style={{ flex: 1 }}><Field t={t} label="CVV"><input style={inputStyle(t)} placeholder="123" /></Field></div>
          </div>
          <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5, color: t.inkSoft, marginBottom: 14 }}>
            <input type="checkbox" /> Ativar pagamento recorrente automático
          </label>
        </div>
      )}
      <Btn t={t} onClick={() => onConfirm(method === "pix" ? "PIX" : "Cartão")} style={{ width: "100%", justifyContent: "center", marginTop: 8 }} icon={Check}>Confirmar pagamento</Btn>
    </Modal>
  );
}
const tabBtn = (t) => ({ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 6, padding: "9px 0", borderRadius: 9, border: `1px solid ${t.rule}`, background: "transparent", color: t.inkSoft, fontSize: 13, fontWeight: 700, cursor: "pointer" });
const tabActive = (t) => ({ background: t.emeraldSoft, color: t.emerald, borderColor: t.emerald });

/* ------------------------------------------------------------------ */
/*  Family                                                              */
/* ------------------------------------------------------------------ */

function FamilyView({ t, members, setMembers, transactions, categories, notify }) {
  const [modal, setModal] = useState(false);
  const [name, setName] = useState(""); const [color, setColor] = useState(PALETTE[2]);

  const add = () => {
    if (!name.trim()) return;
    setMembers([...members, { id: uid(), name, color, initial: name[0].toUpperCase() }]);
    setName(""); setModal(false); notify("Membro adicionado à família");
  };
  const remove = (id) => setMembers(members.filter((m) => m.id !== id));

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 16 }}>
        <Btn t={t} icon={UserPlus} onClick={() => setModal(true)}>Adicionar membro</Btn>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(260px,1fr))", gap: 14 }}>
        {members.map((m) => {
          const memberTx = transactions.filter((x) => x.memberId === m.id);
          const gasto = memberTx.filter((x) => x.type === "expense").reduce((s, x) => s + x.amount, 0);
          const receita = memberTx.filter((x) => x.type === "income").reduce((s, x) => s + x.amount, 0);
          const topCat = categories.map((c) => ({ name: c.name, v: memberTx.filter((x) => x.categoryId === c.id).reduce((s, x) => s + x.amount, 0) })).sort((a, b) => b.v - a.v)[0];
          return (
            <Card key={m.id} t={t} style={{ padding: 18 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <Avatar m={m} size={40} />
                  <div><div style={{ fontWeight: 700, color: t.ink }}>{m.name}</div><div style={{ fontSize: 11.5, color: t.inkSoft }}>{memberTx.length} lançamentos</div></div>
                </div>
                {members.length > 1 && <button onClick={() => remove(m.id)} style={iconBtnStyle(t)}><Trash2 size={14} color={t.brick} /></button>}
              </div>
              <div style={{ marginTop: 16, display: "flex", justifyContent: "space-between" }}>
                <div><div style={{ fontSize: 11, color: t.inkSoft }}>Gastos</div><div style={{ fontWeight: 700, color: t.brick, fontFamily: "'IBM Plex Mono',monospace" }}>{fmtBRL(gasto)}</div></div>
                <div style={{ textAlign: "right" }}><div style={{ fontSize: 11, color: t.inkSoft }}>Receitas</div><div style={{ fontWeight: 700, color: t.emerald, fontFamily: "'IBM Plex Mono',monospace" }}>{fmtBRL(receita)}</div></div>
              </div>
              {topCat && topCat.v > 0 && <div style={{ marginTop: 10, fontSize: 11.5, color: t.inkSoft }}>Categoria com mais gastos: <b style={{ color: t.ink }}>{topCat.name}</b></div>}
            </Card>
          );
        })}
      </div>

      {modal && (
        <Modal t={t} title="Adicionar membro da família" onClose={() => setModal(false)}>
          <Field t={t} label="Nome"><input style={inputStyle(t)} value={name} onChange={(e) => setName(e.target.value)} /></Field>
          <Field t={t} label="Cor de identificação">
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
              {PALETTE.map((c) => <button key={c} onClick={() => setColor(c)} style={{ width: 28, height: 28, borderRadius: "50%", background: c, border: color === c ? `3px solid ${t.ink}` : "2px solid transparent", cursor: "pointer" }} />)}
            </div>
          </Field>
          <Btn t={t} onClick={add} style={{ width: "100%", justifyContent: "center" }} icon={Check}>Adicionar</Btn>
        </Modal>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Goals                                                               */
/* ------------------------------------------------------------------ */

function GoalsView({ t, goals, setGoals, notify }) {
  const [modal, setModal] = useState(false);
  const [name, setName] = useState(""); const [target, setTarget] = useState("");

  const add = () => { if (!name || !target) return; setGoals([...goals, { id: uid(), name, target: parseFloat(target), current: 0 }]); setName(""); setTarget(""); setModal(false); notify("Meta criada"); };
  const contribute = (id) => { const v = prompt("Valor a adicionar na meta (R$):"); if (!v) return; setGoals(goals.map((g) => g.id === id ? { ...g, current: g.current + parseFloat(v) } : g)); notify("Contribuição registrada"); };

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 16 }}>
        <Btn t={t} icon={Plus} onClick={() => setModal(true)}>Nova meta</Btn>
      </div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(280px,1fr))", gap: 14 }}>
        {goals.map((g) => {
          const pct = Math.min(100, Math.round((g.current / g.target) * 100));
          return (
            <Card key={g.id} t={t} style={{ padding: 18 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                <div style={{ width: 36, height: 36, borderRadius: 9, background: t.emeraldSoft, display: "flex", alignItems: "center", justifyContent: "center" }}><PiggyBank size={17} color={t.emerald} /></div>
                <div style={{ fontWeight: 700, color: t.ink }}>{g.name}</div>
              </div>
              <div style={{ marginTop: 16, display: "flex", justifyContent: "space-between", fontSize: 12, color: t.inkSoft }}><span>{fmtBRL(g.current)}</span><span>{fmtBRL(g.target)}</span></div>
              <div style={{ height: 8, borderRadius: 99, background: t.rule, overflow: "hidden", marginTop: 4 }}><div style={{ height: "100%", width: `${pct}%`, background: t.emerald }} /></div>
              <div style={{ fontSize: 11.5, color: t.inkSoft, marginTop: 6 }}>{pct}% alcançado</div>
              <Btn t={t} variant="subtle" style={{ width: "100%", justifyContent: "center", marginTop: 12 }} onClick={() => contribute(g.id)} icon={Plus}>Adicionar valor</Btn>
            </Card>
          );
        })}
      </div>
      {modal && (
        <Modal t={t} title="Nova meta financeira" onClose={() => setModal(false)}>
          <Field t={t} label="Nome da meta"><input style={inputStyle(t)} value={name} onChange={(e) => setName(e.target.value)} /></Field>
          <Field t={t} label="Valor alvo"><input type="number" style={inputStyle(t)} value={target} onChange={(e) => setTarget(e.target.value)} /></Field>
          <Btn t={t} onClick={add} style={{ width: "100%", justifyContent: "center" }} icon={Check}>Criar meta</Btn>
        </Modal>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Settings                                                            */
/* ------------------------------------------------------------------ */

function SettingsView({ t, theme, setTheme, notify, alerts, setAlerts }) {
  return (
    <div style={{ maxWidth: 560 }}>
      <Card t={t} style={{ padding: 20, marginBottom: 14 }}>
        <h4 style={{ marginTop: 0, fontFamily: "'Fraunces',serif" }}>Aparência</h4>
        <div style={{ display: "flex", gap: 10 }}>
          <Btn t={t} variant={theme === "light" ? "solid" : "ghost"} icon={Sun} onClick={() => setTheme("light")}>Claro</Btn>
          <Btn t={t} variant={theme === "dark" ? "solid" : "ghost"} icon={Moon} onClick={() => setTheme("dark")}>Escuro</Btn>
        </div>
      </Card>
      <Card t={t} style={{ padding: 20, marginBottom: 14 }}>
        <h4 style={{ marginTop: 0, fontFamily: "'Fraunces',serif" }}>Alertas e automação</h4>
        {[
          ["dueDate", "Avisar sobre vencimentos de parcelas"],
          ["late", "Alertar sobre pagamentos em atraso"],
          ["reminders", "Lembrar de pagamentos futuros"],
          ["monthly", "Gerar relatório mensal automático"],
        ].map(([key, label]) => (
          <label key={key} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "10px 0", borderTop: `1px solid ${t.rule}`, fontSize: 13.5 }}>
            <span style={{ display: "flex", alignItems: "center", gap: 8, color: t.ink }}><Bell size={14} color={t.inkSoft} /> {label}</span>
            <input type="checkbox" checked={alerts[key]} onChange={() => setAlerts({ ...alerts, [key]: !alerts[key] })} />
          </label>
        ))}
      </Card>
      <Card t={t} style={{ padding: 20 }}>
        <h4 style={{ marginTop: 0, fontFamily: "'Fraunces',serif" }}>Conta</h4>
        <Btn t={t} variant="danger" icon={LogOut} onClick={() => notify("Sessão encerrada (demonstração)")}>Sair da conta</Btn>
      </Card>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  App shell                                                           */
/* ------------------------------------------------------------------ */

const NAV = [
  { id: "dashboard", label: "Painel", icon: LayoutDashboard },
  { id: "transactions", label: "Lançamentos", icon: Table2 },
  { id: "installments", label: "Parcelamentos", icon: CreditCard },
  { id: "payments", label: "Pagamentos", icon: Receipt },
  { id: "family", label: "Família", icon: Users },
  { id: "goals", label: "Metas", icon: Target },
  { id: "settings", label: "Configurações", icon: SettingsIcon },
];

export default function App() {
  const [themeName, setThemeName] = useState("light");
  const t = THEMES[themeName];
  const [authed, setAuthed] = useState(false);
  const [authMode, setAuthMode] = useState("login");
  const [view, setView] = useState("dashboard");
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [toast, setToast] = useState(null);
  const [payModal, setPayModal] = useState(null);

  const [members, setMembers] = useState(seedMembers);
  const [categories] = useState(seedCategories);
  const [transactions, setTransactions] = useState(seedTransactions);
  const [installments, setInstallments] = useState(seedInstallments);
  const [goals, setGoals] = useState(seedGoals);
  const [customFields, setCustomFields] = useState([]);
  const [payHistory, setPayHistory] = useState([]);
  const [alerts, setAlerts] = useState({ dueDate: true, late: true, reminders: true, monthly: false });

  const notify = (msg) => { setToast(msg); setTimeout(() => setToast(null), 2600); };

  const handleLogin = (action, msg) => {
    if (action === "toast") { notify(msg); return; }
    setAuthed(true); notify("Login realizado com sucesso");
  };

  const confirmPayment = (method) => {
    setPayHistory([{ id: uid(), description: `${payModal.description} — parcela ${payModal.paid + 1}/${payModal.count}`, amount: payModal.value, method, date: todayISO() }, ...payHistory]);
    setPayModal(null); notify("Pagamento confirmado");
  };

  if (!authed) return <AuthScreen t={t} onLogin={handleLogin} mode={authMode} setMode={setAuthMode} />;

  const titleOf = NAV.find((n) => n.id === view)?.label;

  return (
    <div style={{ background: t.bg, minHeight: "100vh", fontFamily: "'IBM Plex Sans', sans-serif", color: t.ink }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,500;9..144,600&family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');
        * { box-sizing: border-box; }
        input:focus, select:focus, textarea:focus { border-color: ${t.emerald} !important; }
        table { font-variant-numeric: tabular-nums; }
        ::-webkit-scrollbar { height: 8px; width: 8px; }
        ::-webkit-scrollbar-thumb { background: ${t.rule}; borderRadius: 8px; }
        @media print { .no-print { display:none !important; } }
      `}</style>

      <div style={{ display: "flex" }}>
        {/* Sidebar */}
        <div className="no-print" style={{
          width: 224, background: t.panel, borderRight: `1px solid ${t.rule}`, minHeight: "100vh",
          position: "fixed", left: drawerOpen ? 0 : -260, top: 0, transition: "left .2s ease", zIndex: 50,
        }}>
          <SidebarContent t={t} view={view} setView={(v) => { setView(v); setDrawerOpen(false); }} themeName={themeName} setThemeName={setThemeName} />
        </div>
        <div className="no-print sidebar-desktop" style={{ width: 224, flexShrink: 0, display: "none" }} />

        {/* Main */}
        <div style={{ flex: 1, minWidth: 0 }} className="main-col">
          <div className="no-print" style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "16px 24px", borderBottom: `1px solid ${t.rule}`, background: t.panel, position: "sticky", top: 0, zIndex: 30 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
              <button className="menu-btn" onClick={() => setDrawerOpen(!drawerOpen)} style={{ background: "none", border: "none", cursor: "pointer", color: t.ink }}><Menu size={22} /></button>
              <h2 style={{ margin: 0, fontFamily: "'Fraunces',serif", fontWeight: 500, fontSize: 20 }}>{titleOf}</h2>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <button onClick={() => setThemeName(themeName === "light" ? "dark" : "light")} style={{ background: t.panel2, border: `1px solid ${t.rule}`, borderRadius: 9, width: 34, height: 34, display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer", color: t.ink }}>
                {themeName === "light" ? <Moon size={16} /> : <Sun size={16} />}
              </button>
              <Avatar m={members[0]} size={32} />
            </div>
          </div>

          <div style={{ padding: 24 }}>
            {view === "dashboard" && <Dashboard t={t} transactions={transactions} categories={categories} members={members} installments={installments} />}
            {view === "transactions" && <TransactionsView t={t} transactions={transactions} setTransactions={setTransactions} categories={categories} members={members} customFields={customFields} setCustomFields={setCustomFields} notify={notify} />}
            {view === "installments" && <InstallmentsView t={t} installments={installments} setInstallments={setInstallments} categories={categories} members={members} notify={notify} onPay={(inst) => setPayModal(inst)} />}
            {view === "payments" && <PaymentsView t={t} history={payHistory} />}
            {view === "family" && <FamilyView t={t} members={members} setMembers={setMembers} transactions={transactions} categories={categories} notify={notify} />}
            {view === "goals" && <GoalsView t={t} goals={goals} setGoals={setGoals} notify={notify} />}
            {view === "settings" && <SettingsView t={t} theme={themeName} setTheme={setThemeName} notify={notify} alerts={alerts} setAlerts={setAlerts} />}
          </div>
        </div>
      </div>

      {payModal && <PaymentModal t={t} inst={payModal} onClose={() => setPayModal(null)} onConfirm={confirmPayment} />}
      <Toast t={t} msg={toast} />

      <style>{`
        @media (min-width: 900px) {
          .no-print[style*="position: fixed"] { left: 0 !important; }
          .sidebar-desktop { display: block !important; }
          .menu-btn { display: none !important; }
        }
      `}</style>
    </div>
  );
}

function SidebarContent({ t, view, setView, themeName, setThemeName }) {
  return (
    <div style={{ padding: "22px 16px", display: "flex", flexDirection: "column", height: "100%" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 9, padding: "0 8px", marginBottom: 26 }}>
        <div style={{ width: 30, height: 30, borderRadius: 8, background: t.emerald, display: "flex", alignItems: "center", justifyContent: "center" }}><Wallet size={16} color="#fff" /></div>
        <span style={{ fontFamily: "'Fraunces',serif", fontSize: 17, color: t.ink }}>Razão Família</span>
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 3 }}>
        {NAV.map((n) => {
          const active = view === n.id; const Icon = n.icon;
          return (
            <button key={n.id} onClick={() => setView(n.id)} style={{
              display: "flex", alignItems: "center", gap: 10, padding: "10px 12px", borderRadius: 9, border: "none",
              background: active ? t.emeraldSoft : "transparent", color: active ? t.emerald : t.inkSoft, fontWeight: active ? 700 : 600,
              fontSize: 13.5, cursor: "pointer", textAlign: "left", fontFamily: "'IBM Plex Sans',sans-serif",
            }}>
              <Icon size={17} /> {n.label}
            </button>
          );
        })}
      </div>
      <div style={{ marginTop: "auto", fontSize: 11, color: t.inkSoft, borderTop: `1px solid ${t.rule}`, paddingTop: 14 }}>
        Protótipo de demonstração · dados fictícios
      </div>
    </div>
  );
}
