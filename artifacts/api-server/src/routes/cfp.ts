import { Router, type IRouter, type Request, type Response } from "express";

const ALLOWED_DOMAINS = ["guildeducation.com", "guild.com"];

function isAllowedEmail(email: string | null | undefined): boolean {
  if (!email) return false;
  const at = email.lastIndexOf("@");
  if (at === -1) return false;
  return ALLOWED_DOMAINS.includes(email.slice(at + 1).toLowerCase());
}

const ANNUAL = [
  { year: "2020", ta: 0, tr: 1998405, learners: 983, avgCost: 2035, yoy: null },
  { year: "2021", ta: 0, tr: 2299874, learners: 1102, avgCost: 2087, yoy: 15.1 },
  { year: "2022", ta: 0, tr: 2699510, learners: 1265, avgCost: 2134, yoy: 17.4 },
  { year: "2023", ta: 1210200, tr: 3850101, learners: 1677, avgCost: 3017, yoy: 87.5 },
  { year: "2024", ta: 9504036, tr: 4026740, learners: 2529, avgCost: 5351, yoy: 167.4 },
  { year: "2025", ta: 7044460, tr: 3677704, learners: 2113, avgCost: 5074, yoy: -20.8 },
  { year: "2026 YTD", ta: 0, tr: 2060718, learners: 739, avgCost: 2789, yoy: null },
];

interface QRaw {
  period: string;
  taSpend: number;
  trSpend: number;
  taLearners: number;
  trLearners: number;
  avgPerLearner: number;
}

const QUARTERLY_RAW: QRaw[] = [
  { period: "Q1'23", taSpend: 0, trSpend: 814747, taLearners: 0, trLearners: 540, avgPerLearner: 1509 },
  { period: "Q2'23", taSpend: 97000, trSpend: 1101723, taLearners: 20, trLearners: 710, avgPerLearner: 1642 },
  { period: "Q3'23", taSpend: 329800, trSpend: 868140, taLearners: 68, trLearners: 592, avgPerLearner: 1815 },
  { period: "Q4'23", taSpend: 783400, trSpend: 1065491, taLearners: 162, trLearners: 668, avgPerLearner: 2228 },
  { period: "Q1'24", taSpend: 613895, trSpend: 1138383, taLearners: 122, trLearners: 673, avgPerLearner: 2204 },
  { period: "Q2'24", taSpend: 3129280, trSpend: 1229369, taLearners: 414, trLearners: 639, avgPerLearner: 4249 },
  { period: "Q3'24", taSpend: 2256075, trSpend: 891061, taLearners: 296, trLearners: 476, avgPerLearner: 4152 },
  { period: "Q4'24", taSpend: 3504786, trSpend: 767927, taLearners: 589, trLearners: 431, avgPerLearner: 4268 },
  { period: "Q1'25", taSpend: 2777683, trSpend: 761194, taLearners: 370, trLearners: 436, avgPerLearner: 4451 },
  { period: "Q2'25", taSpend: 1748531, trSpend: 685770, taLearners: 248, trLearners: 377, avgPerLearner: 3920 },
  { period: "Q3'25", taSpend: 2518246, trSpend: 841367, taLearners: 335, trLearners: 425, avgPerLearner: 4462 },
  { period: "Q4'25", taSpend: 0, trSpend: 1389373, taLearners: 0, trLearners: 532, avgPerLearner: 2612 },
  { period: "Q1'26", taSpend: 0, trSpend: 2060718, taLearners: 0, trLearners: 739, avgPerLearner: 2789 },
];

const QUARTERLY = QUARTERLY_RAW.map((q) => ({
  ...q,
  avgTA: q.taLearners > 0 ? Math.round(q.taSpend / q.taLearners) : null,
  avgTR: q.trLearners > 0 ? Math.round(q.trSpend / q.trLearners) : null,
}));

const router: IRouter = Router();

router.get("/cfp/data", (req: Request, res: Response) => {
  if (!req.isAuthenticated() || !isAllowedEmail(req.user.email)) {
    res.status(403).json({ error: "Access restricted to Guild employees" });
    return;
  }
  res.json({ annual: ANNUAL, quarterly: QUARTERLY });
});

export default router;
