import { useEffect, useMemo, useState } from "react";
import {
  ResponsiveContainer,
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Line,
  LabelList,
  Area,
  ComposedChart,
} from "recharts";
import { useAuth } from "@workspace/replit-auth-web";

const COLORS = {
  forestDark: "#1E3B2A",
  forest: "#366445",
  orange: "#ED732E",
  sapphire: "#3862BD",
  charcoal: "#170B01",
};

const fmtM = (v: number) => (v === 0 ? "$0" : "$" + (v / 1e6).toFixed(1) + "M");
const fmtK = (v: number) =>
  v >= 1000 ? "$" + (v / 1000).toFixed(0) + "K" : "$" + v;

interface AnnualRow {
  year: string;
  ta: number;
  tr: number;
  learners: number;
  avgCost: number;
  yoy: number | null;
}

interface QuarterlyRow {
  period: string;
  taSpend: number;
  trSpend: number;
  taLearners: number;
  trLearners: number;
  avgPerLearner: number;
  avgTA: number | null;
  avgTR: number | null;
}

interface CfpData {
  annual: AnnualRow[];
  quarterly: QuarterlyRow[];
}

function Header({
  userName,
  onLogout,
}: {
  userName: string;
  onLogout: () => void;
}) {
  return (
    <header className="header">
      <div className="header-left">
        <div className="header-logos">
          <img src="assets/guild-logo.png" alt="Guild" className="header-guild" />
          <img
            src="assets/fidelity-logo.png"
            alt="Fidelity Investments"
            className="header-fidelity"
          />
        </div>
        <div className="header-divider"></div>
        <span className="header-title">
          Certified Financial Planner Learner Analysis
        </span>
      </div>
      <div className="header-right">
        <div className="header-right-meta">
          <span>
            <strong>Employer Partner Services</strong>
          </span>
          <span>Q1 2020 – Q1 2026 · Confidential</span>
        </div>
        <div className="user-chip">
          <span className="user-chip-name">{userName}</span>
        </div>
        <button className="btn-logout" onClick={onLogout}>
          Log out
        </button>
      </div>
    </header>
  );
}

export default function Dashboard() {
  const { user, logout } = useAuth();
  const [data, setData] = useState<CfpData | null>(null);
  const [error, setError] = useState<string | null>(null);

  const userName = useMemo(() => {
    if (!user) return "";
    const fullName = [user.firstName, user.lastName].filter(Boolean).join(" ");
    return fullName || user.email || "Signed in";
  }, [user]);

  useEffect(() => {
    let cancelled = false;
    fetch("/api/cfp/data", { credentials: "include" })
      .then(async (res) => {
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        return (await res.json()) as CfpData;
      })
      .then((d) => {
        if (!cancelled) setData(d);
      })
      .catch((e: unknown) => {
        if (!cancelled) {
          setError(e instanceof Error ? e.message : "Failed to load data");
        }
      });
    return () => {
      cancelled = true;
    };
  }, []);

  if (error) {
    return (
      <div className="cfp-app">
        <Header userName={userName} onLogout={logout} />
        <div className="content">
          <div className="chart-card">
            <div className="chart-card-title">Couldn't load dashboard data</div>
            <div className="chart-card-sub">{error}</div>
          </div>
        </div>
      </div>
    );
  }

  if (!data) {
    return (
      <div className="cfp-app">
        <Header userName={userName} onLogout={logout} />
        <div className="content">
          <div className="chart-card">
            <div className="chart-card-sub">Loading dashboard…</div>
          </div>
        </div>
      </div>
    );
  }

  const { annual: ANNUAL, quarterly: QUARTERLY } = data;

  const YoyLabel = ({
    x = 0,
    y = 0,
    width = 0,
    index = 0,
  }: {
    x?: number;
    y?: number;
    width?: number;
    index?: number;
  }) => {
    const yoy = ANNUAL[index]?.yoy;
    if (yoy == null) return null;
    const sign = yoy > 0 ? "+" : "";
    return (
      <text
        x={x + width / 2}
        y={y - 8}
        textAnchor="middle"
        fill={COLORS.sapphire}
        fontSize={12}
        fontWeight={600}
        fontFamily="Inter, sans-serif"
      >
        {sign}
        {yoy}%
      </text>
    );
  };

  return (
    <div className="cfp-app">
      <Header userName={userName} onLogout={logout} />

      <div className="hero">
        <div className="hero-eyebrow">
          Fidelity × Guild · CFP Program Analysis
        </div>
        <h1>
          CFP Spend Has Grown
          <br />
          With the Program
        </h1>
        <p className="hero-sub">
          CFP spend ballooned from $2M/year in 2020 (Edcor) to $13.5M/year in
          2024 (Guild).
        </p>
      </div>

      <div className="content">
        {/* Annual Overview */}
        <div className="section-header">
          <h2>Annual CFP Overview</h2>
          <span className="tag">2020–2026 YTD</span>
        </div>
        <div className="chart-card" style={{ marginTop: 16 }}>
          <div
            className="chart-card-title"
            style={{
              fontSize: 22,
              fontWeight: 700,
              textAlign: "center",
              marginBottom: 6,
            }}
          >
            Total CFP Spend by Payment Method
          </div>
          <div className="chart-card-sub" style={{ textAlign: "center" }}>
            Stacked bars = total spend by payment method · Blue % above each
            bar = year-over-year growth in total spend
          </div>
          <div className="channel-legend">
            <div className="legend-item">
              <div
                className="legend-dot"
                style={{ background: COLORS.forest }}
              ></div>
              Tuition Assistance (TA)
            </div>
            <div className="legend-item">
              <div
                className="legend-dot"
                style={{ background: COLORS.orange }}
              ></div>
              Tuition Reimbursement (TR)
            </div>
            <div className="legend-item">
              <div
                className="legend-dot"
                style={{ background: COLORS.sapphire }}
              ></div>
              % Total Spend Change YoY
            </div>
          </div>
          <div style={{ width: "100%", height: 360 }}>
            <ResponsiveContainer>
              <BarChart
                data={ANNUAL}
                margin={{ top: 32, right: 24, left: 8, bottom: 8 }}
              >
                <CartesianGrid stroke="rgba(0,0,0,.06)" vertical={false} />
                <XAxis dataKey="year" tick={{ fontSize: 11, fill: "#555" }} />
                <YAxis
                  tickFormatter={(v) => fmtM(v as number)}
                  tick={{ fontSize: 11, fill: "#555" }}
                  label={{
                    value: "Total Spend",
                    angle: -90,
                    position: "insideLeft",
                    style: { fontSize: 10, fill: "#555" },
                  }}
                />
                <Tooltip
                  formatter={(val: number, name: string) => [fmtM(val), name]}
                />
                <Bar
                  dataKey="ta"
                  stackId="spend"
                  name="Tuition Assistance (TA)"
                  fill={COLORS.forest}
                />
                <Bar
                  dataKey="tr"
                  stackId="spend"
                  name="Tuition Reimbursement (TR)"
                  fill={COLORS.orange}
                  radius={[3, 3, 0, 0]}
                >
                  <LabelList content={<YoyLabel />} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
          <table className="annual-table" style={{ marginTop: 24 }}>
            <thead>
              <tr>
                <th></th>
                {ANNUAL.map((r) => (
                  <th key={r.year}>{r.year}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              <tr className="pre-guild">
                <td># CFP Learners</td>
                {ANNUAL.map((r) => (
                  <td key={r.year}>{r.learners.toLocaleString()}</td>
                ))}
              </tr>
              <tr>
                <td>Avg Cost / Learner</td>
                {ANNUAL.map((r) => (
                  <td key={r.year}>${r.avgCost.toLocaleString()}</td>
                ))}
              </tr>
            </tbody>
          </table>
          <p
            style={{
              fontSize: 10,
              color: "#aaa",
              marginTop: 8,
              fontStyle: "italic",
            }}
          >
            * 2020–2022 Edcor TR data, 2023–2026 Guild data · Q1 YTD only, not
            comparable to full-year figures
          </p>
        </div>

        {/* Milestones */}
        <div className="section-header">
          <h2>Program Timeline</h2>
        </div>
        <div className="chart-card milestones" style={{ paddingBottom: 28 }}>
          <div className="milestone-track">
            <div className="milestone">
              <div className="milestone-dot"></div>
              <div className="milestone-period">2020–2022</div>
              <div className="milestone-label">
                Pre-Guild
                <br />
                (Edcor)
              </div>
              <div className="milestone-detail">
                All TR · 983→1,265 learners · Avg $2,085
              </div>
            </div>
            <div className="milestone divider">
              <div className="milestone-dot"></div>
              <div className="milestone-period">Jan 2023</div>
              <div className="milestone-label">Guild Launch!</div>
              <div className="milestone-detail"></div>
            </div>
            <div className="milestone guild">
              <div className="milestone-dot"></div>
              <div className="milestone-period">March 2023</div>
              <div className="milestone-label">
                American College of Financial Services
                <br />
                Added to TA
              </div>
              <div className="milestone-detail"></div>
            </div>
            <div className="milestone guild">
              <div className="milestone-dot"></div>
              <div className="milestone-period">Jan 2024</div>
              <div className="milestone-label">
                Dalton/CeriFi
                <br />
                added to TA
              </div>
              <div className="milestone-detail">
                TA ramp accelerates · Q2 2024 first TA-dominant quarter
              </div>
            </div>
            <div className="milestone peak">
              <div className="milestone-dot"></div>
              <div className="milestone-period">Q4 2024</div>
              <div className="milestone-label">
                Peak TA
                <br />
                Quarter
              </div>
              <div className="milestone-detail">
                874 TA learners · $3.5M TA spend
              </div>
            </div>
            <div className="milestone">
              <div className="milestone-dot"></div>
              <div className="milestone-period">Dec 2024</div>
              <div className="milestone-label">
                Fidelity Requests
                <br />
                Installment Billing
              </div>
              <div className="milestone-detail">
                Fidelity felt TA spend upfront was too high and wanted Guild to
                shift TA CFPs to bill over time
              </div>
            </div>
            <div className="milestone">
              <div className="milestone-dot"></div>
              <div className="milestone-period">May 2025</div>
              <div className="milestone-label">
                Fidelity Decides to
                <br />
                Remove CFP from TA
              </div>
              <div className="milestone-detail">
                Fidelity leadership decided to move to TR to facilitate
                installment billing
              </div>
            </div>
            <div className="milestone active">
              <div className="milestone-dot"></div>
              <div className="milestone-period">Aug 2025</div>
              <div className="milestone-label">
                CFP Removed
                <br />
                from TA
              </div>
              <div className="milestone-detail">
                Program removed from catalog · transition to TR-only
              </div>
            </div>
            <div className="milestone">
              <div className="milestone-dot"></div>
              <div className="milestone-period">Q1 2026</div>
              <div className="milestone-label">
                Record TR
                <br />
                Quarter
              </div>
              <div className="milestone-detail">739 learners · $2.06M</div>
            </div>
          </div>
        </div>

        {/* Quarterly Trends */}
        <div className="section-header" style={{ marginTop: 8 }}>
          <h2>Quarterly Trends</h2>
          <span className="tag">Q1 2023 – Q1 2026</span>
        </div>

        <div className="grid-2">
          <div className="chart-card">
            <div className="chart-card-title">
              Quarterly Spend by Payment Method
            </div>
            <div className="chart-card-sub">
              TA removed from catalog August 2025 — Q4 2025 onward is all TR
            </div>
            <div className="channel-legend" style={{ marginBottom: 8 }}>
              <div className="legend-item">
                <div
                  className="legend-dot"
                  style={{ background: COLORS.forest }}
                ></div>
                TA
              </div>
              <div className="legend-item">
                <div
                  className="legend-dot"
                  style={{ background: COLORS.orange }}
                ></div>
                TR
              </div>
            </div>
            <div style={{ width: "100%", height: 260 }}>
              <ResponsiveContainer>
                <BarChart
                  data={QUARTERLY}
                  margin={{ top: 8, right: 8, left: 0, bottom: 8 }}
                >
                  <CartesianGrid stroke="rgba(0,0,0,.06)" vertical={false} />
                  <XAxis
                    dataKey="period"
                    tick={{ fontSize: 9 }}
                    angle={-30}
                    textAnchor="end"
                    height={50}
                  />
                  <YAxis
                    tickFormatter={(v) => fmtM(v as number)}
                    tick={{ fontSize: 10 }}
                  />
                  <Tooltip
                    formatter={(val: number, name: string) => [fmtM(val), name]}
                  />
                  <Bar
                    dataKey="taSpend"
                    stackId="s"
                    name="TA"
                    fill={COLORS.forest}
                  />
                  <Bar
                    dataKey="trSpend"
                    stackId="s"
                    name="TR"
                    fill={COLORS.orange}
                    radius={[2, 2, 0, 0]}
                  />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="chart-card">
            <div className="chart-card-title">
              Quarterly Unique Learners by Payment Method
            </div>
            <div className="chart-card-sub">
              True unique learners per Quarter
            </div>
            <div className="channel-legend" style={{ marginBottom: 8 }}>
              <div className="legend-item">
                <div
                  className="legend-dot"
                  style={{ background: COLORS.forest }}
                ></div>
                TA
              </div>
              <div className="legend-item">
                <div
                  className="legend-dot"
                  style={{ background: COLORS.orange }}
                ></div>
                TR
              </div>
            </div>
            <div style={{ width: "100%", height: 260 }}>
              <ResponsiveContainer>
                <BarChart
                  data={QUARTERLY}
                  margin={{ top: 8, right: 8, left: 0, bottom: 8 }}
                >
                  <CartesianGrid stroke="rgba(0,0,0,.06)" vertical={false} />
                  <XAxis
                    dataKey="period"
                    tick={{ fontSize: 9 }}
                    angle={-30}
                    textAnchor="end"
                    height={50}
                  />
                  <YAxis tick={{ fontSize: 10 }} />
                  <Tooltip
                    formatter={(val: number, name: string) => [
                      `${val.toLocaleString()} learners`,
                      name,
                    ]}
                  />
                  <Bar
                    dataKey="taLearners"
                    stackId="s"
                    name="TA"
                    fill={COLORS.forest}
                  />
                  <Bar
                    dataKey="trLearners"
                    stackId="s"
                    name="TR"
                    fill={COLORS.orange}
                    radius={[2, 2, 0, 0]}
                  />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Avg per learner */}
        <div className="chart-card">
          <div className="chart-card-title">
            Average CFP Spend per Learner — by Quarter
          </div>
          <div className="chart-card-sub">
            Per-learner spend by payment method · TA reflects in-network
            program costs, TR reflects exam fees and self-paced reimbursements
          </div>
          <div className="channel-legend" style={{ marginBottom: 8 }}>
            <div className="legend-item">
              <div
                className="legend-dot"
                style={{ background: COLORS.forest }}
              ></div>
              Avg TA Spend / TA Learner
            </div>
            <div className="legend-item">
              <div
                className="legend-dot"
                style={{ background: COLORS.orange }}
              ></div>
              Avg TR Spend / TR Learner
            </div>
          </div>
          <div style={{ width: "100%", height: 240 }}>
            <ResponsiveContainer>
              <ComposedChart
                data={QUARTERLY}
                margin={{ top: 8, right: 16, left: 0, bottom: 8 }}
              >
                <CartesianGrid stroke="rgba(0,0,0,.06)" vertical={false} />
                <XAxis
                  dataKey="period"
                  tick={{ fontSize: 9 }}
                  angle={-30}
                  textAnchor="end"
                  height={50}
                />
                <YAxis
                  tickFormatter={(v) => fmtK(v as number)}
                  tick={{ fontSize: 10 }}
                  label={{
                    value: "Avg Spend / Learner",
                    angle: -90,
                    position: "insideLeft",
                    style: { fontSize: 10, fill: "#555" },
                  }}
                />
                <Tooltip
                  formatter={(val: number, name: string) => [fmtK(val), name]}
                />
                <Line
                  type="monotone"
                  dataKey="avgTA"
                  name="Avg TA Spend / TA Learner"
                  stroke={COLORS.forest}
                  strokeWidth={2}
                  connectNulls={false}
                  dot={{
                    r: 4,
                    fill: COLORS.forest,
                    stroke: "#fff",
                    strokeWidth: 2,
                  }}
                  isAnimationActive={false}
                />
                <Line
                  type="monotone"
                  dataKey="avgTR"
                  name="Avg TR Spend / TR Learner"
                  stroke={COLORS.orange}
                  strokeWidth={2}
                  connectNulls={false}
                  dot={{
                    r: 4,
                    fill: COLORS.orange,
                    stroke: "#fff",
                    strokeWidth: 2,
                  }}
                  isAnimationActive={false}
                />
              </ComposedChart>
            </ResponsiveContainer>
          </div>
        </div>

        {/* Insights */}
        <div className="section-header">
          <h2>Key Insights</h2>
        </div>
        <div className="insights-grid">
          <div className="insight-card ins-1">
            <div className="insight-num">2,529</div>
            <div className="insight-heading">2024 CFP Learners</div>
            <p className="insight-text">
              CFP learners exploded under Guild, especially once TA launched.
              2024 saw a record 2,529 CFP learners — roughly double the 1,265
              learners in 2022 pre-Guild.
            </p>
          </div>
          <div className="insight-card ins-2">
            <div className="insight-num">58</div>
            <div className="insight-heading">Days to Solution</div>
            <p className="insight-text">
              After Fidelity's initial request on 12/10/24, Guild took 58 days
              to arrive at a solution for installment billing. Despite sharing
              updates with Fidelity as we progressed, Fidelity decided to
              remove the CFP from TA a month later.
            </p>
          </div>
          <div className="insight-card ins-3">
            <div className="insight-num">$2,789</div>
            <div className="insight-heading">
              Avg Cost / Learner in Q1 2026
            </div>
            <p className="insight-text">
              Comparable to the pre-Guild ~$2K baseline and a ~45% decrease
              from the 2025 average. This does not bode favorably for
              convincing Fidelity to bring CFP back to TA.
            </p>
          </div>
        </div>
      </div>

      <footer className="cfp-footer">
        <div className="footer-logos">
          <img src="assets/guild-logo.png" alt="Guild" className="guild-mark" />
          <img
            src="assets/fidelity-logo.png"
            alt="Fidelity Investments"
            className="fidelity-mark"
          />
        </div>
        <div className="footer-meta">
          <strong>Data Source:</strong> Pre-2023 — Edcor · 2023–2026 — Guild
          <br />
          Prepared by Noah Hubbard
        </div>
      </footer>
    </div>
  );
}
