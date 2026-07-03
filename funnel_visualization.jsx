import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Cell, LabelList } from "recharts";

// Replace the values below with your actual funnel data
const funnelData = [
  { step: "FlowStarted", guides: 4000, pct: 100, color: "#6366f1" },
  { step: "StepCompleted", guides: 2200, pct: 55.0, color: "#818cf8" },
  { step: "OutputCreated", guides: 3300, pct: 82.5, color: "#a78bfa" },
  { step: "Exported", guides: 450, pct: 11.2, color: "#c4b5fd" },
];

// Replace with your actual style-selection split data
const styleData = [
  {
    path: "Selected a Style",
    guides_requested: 2200,
    guide_created: 2050,
    exported: 315,
    pct_to_created: 93.2,
    pct_created_to_export: 15.3,
  },
  {
    path: "Skipped Style",
    guides_requested: 1800,
    guide_created: 1270,
    exported: 133,
    pct_to_created: 70.6,
    pct_created_to_export: 10.5,
  },
];

const CustomTooltip = ({ active, payload }) => {
  if (active && payload && payload.length) {
    const d = payload[0].payload;
    return (
      <div style={{ background: "#1e1b4b", border: "1px solid #4338ca", borderRadius: 8, padding: "10px 14px" }}>
        <p style={{ color: "#e0e7ff", fontWeight: 600, margin: 0 }}>{d.step}</p>
        <p style={{ color: "#a5b4fc", margin: "4px 0 0" }}>{d.guides.toLocaleString()} guides</p>
        <p style={{ color: "#818cf8", margin: "2px 0 0" }}>{d.pct}% of requests</p>
      </div>
    );
  }
  return null;
};

const StyleTooltip = ({ active, payload, label }) => {
  if (active && payload && payload.length) {
    return (
      <div style={{ background: "#1e1b4b", border: "1px solid #4338ca", borderRadius: 8, padding: "10px 14px" }}>
        <p style={{ color: "#e0e7ff", fontWeight: 600, margin: 0 }}>{label}</p>
        {payload.map((p) => (
          <p key={p.name} style={{ color: p.color, margin: "3px 0 0" }}>
            {p.name}: {p.value.toLocaleString()}
          </p>
        ))}
      </div>
    );
  }
  return null;
};

export default function CTVFunnel() {
  return (
    <div style={{ background: "#0f0a2e", minHeight: "100vh", padding: "32px 24px", fontFamily: "Inter, sans-serif", color: "#e0e7ff" }}>
      <h1 style={{ fontSize: 22, fontWeight: 700, color: "#e0e7ff", marginBottom: 4 }}>
        Chat Flow Funnel
      </h1>
      <p style={{ color: "#818cf8", fontSize: 13, marginBottom: 32 }}>
        Guide-level funnel visualization
      </p>

      {/* ── Funnel Overview ── */}
      <div style={{ background: "#16103a", borderRadius: 12, padding: "24px 28px", marginBottom: 28 }}>
        <h2 style={{ fontSize: 15, fontWeight: 600, color: "#c7d2fe", marginBottom: 20 }}>
          Funnel: Request → Style → Created → Exported
        </h2>
        <BarChart width={680} height={280} data={funnelData} margin={{ top: 16, right: 24, left: 0, bottom: 0 }}>
          <CartesianGrid strokeDasharray="3 3" stroke="#2d2460" vertical={false} />
          <XAxis dataKey="step" tick={{ fill: "#a5b4fc", fontSize: 12 }} axisLine={false} tickLine={false} />
          <YAxis tick={{ fill: "#6366f1", fontSize: 11 }} axisLine={false} tickLine={false} tickFormatter={v => v.toLocaleString()} />
          <Tooltip content={<CustomTooltip />} cursor={{ fill: "rgba(99,102,241,0.08)" }} />
          <Bar dataKey="guides" radius={[6, 6, 0, 0]} maxBarSize={80}>
            {funnelData.map((entry) => (
              <Cell key={entry.step} fill={entry.color} />
            ))}
            <LabelList
              dataKey="pct"
              position="top"
              formatter={(v) => `${v}%`}
              style={{ fill: "#c7d2fe", fontSize: 12, fontWeight: 600 }}
            />
          </Bar>
        </BarChart>

        {/* Step-to-step drop-off callouts */}
        <div style={{ display: "flex", gap: 16, marginTop: 16, flexWrap: "wrap" }}>
          {[
            { label: "→ Style selection", val: "54.9%", sub: "of guides pick a style" },
            { label: "→ Guide Created", val: "83%", sub: "of requests generate a guide" },
            { label: "→ Created → Export", val: "13.5%", sub: "of created guides get exported" },
            { label: "End-to-end", val: "11.2%", sub: "Request → Export" },
          ].map((c) => (
            <div key={c.label} style={{ background: "#1e1b4b", borderRadius: 8, padding: "10px 16px", flex: "1 1 140px" }}>
              <div style={{ color: "#818cf8", fontSize: 11, marginBottom: 2 }}>{c.label}</div>
              <div style={{ fontSize: 22, fontWeight: 700, color: "#a5b4fc" }}>{c.val}</div>
              <div style={{ color: "#6366f1", fontSize: 11 }}>{c.sub}</div>
            </div>
          ))}
        </div>
      </div>

      {/* ── Style Selection Split ── */}
      <div style={{ background: "#16103a", borderRadius: 12, padding: "24px 28px" }}>
        <h2 style={{ fontSize: 15, fontWeight: 600, color: "#c7d2fe", marginBottom: 4 }}>
          Style Selection: Guide Volumes by Step
        </h2>
        <p style={{ color: "#6366f1", fontSize: 12, marginBottom: 20 }}>
          Guides that skip the style step are 22pp less likely to reach creation and re-prompt 1.7× more
        </p>
        <BarChart width={680} height={260} data={styleData} margin={{ top: 8, right: 24, left: 0, bottom: 0 }}>
          <CartesianGrid strokeDasharray="3 3" stroke="#2d2460" vertical={false} />
          <XAxis dataKey="path" tick={{ fill: "#a5b4fc", fontSize: 12 }} axisLine={false} tickLine={false} />
          <YAxis tick={{ fill: "#6366f1", fontSize: 11 }} axisLine={false} tickLine={false} tickFormatter={v => v.toLocaleString()} />
          <Tooltip content={<StyleTooltip />} cursor={{ fill: "rgba(99,102,241,0.08)" }} />
          <Bar dataKey="guides_requested" name="Requested" fill="#4338ca" radius={[4,4,0,0]} maxBarSize={60}>
            <LabelList dataKey="guides_requested" position="top" style={{ fill: "#818cf8", fontSize: 11 }} formatter={v => v.toLocaleString()} />
          </Bar>
          <Bar dataKey="guide_created" name="Created" fill="#7c3aed" radius={[4,4,0,0]} maxBarSize={60}>
            <LabelList dataKey="pct_to_created" position="top" style={{ fill: "#a78bfa", fontSize: 11, fontWeight: 600 }} formatter={v => `${v}%`} />
          </Bar>
          <Bar dataKey="exported" name="Exported" fill="#9333ea" radius={[4,4,0,0]} maxBarSize={60}>
            <LabelList dataKey="pct_created_to_export" position="top" style={{ fill: "#c4b5fd", fontSize: 11, fontWeight: 600 }} formatter={v => `${v}%`} />
          </Bar>
        </BarChart>

        <div style={{ display: "flex", gap: 16, marginTop: 16 }}>
          {[
            { label: "Selected style → Created", a: "93.2%", b: "70.6%", diff: "+22pp" },
            { label: "Created → Exported", a: "15.3%", b: "10.5%", diff: "+4.8pp" },
            { label: "Avg re-prompts", a: "1.0×", b: "1.71×", diff: "−0.71×" },
          ].map((r) => (
            <div key={r.label} style={{ background: "#1e1b4b", borderRadius: 8, padding: "10px 16px", flex: 1 }}>
              <div style={{ color: "#818cf8", fontSize: 11, marginBottom: 6 }}>{r.label}</div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div>
                  <div style={{ color: "#a5b4fc", fontSize: 13 }}>Style: <strong style={{ color: "#c7d2fe" }}>{r.a}</strong></div>
                  <div style={{ color: "#a5b4fc", fontSize: 13 }}>No style: <strong style={{ color: "#c7d2fe" }}>{r.b}</strong></div>
                </div>
                <div style={{ background: "#312e81", borderRadius: 6, padding: "4px 10px", color: "#818cf8", fontSize: 13, fontWeight: 700 }}>{r.diff}</div>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}
