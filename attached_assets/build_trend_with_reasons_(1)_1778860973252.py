import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from openpyxl.drawing.image import Image as XLImage
import warnings; warnings.filterwarnings('ignore')

# Guild brand palette
CHARCOAL='170B01'       # Primary Charcoal
FOREST='366445'         # Velvet Forest (TA)
ORANGE='ED732E'         # Primary Orange (TR)
SAPPHIRE='3862BD'       # Velvet Sapphire (line/accent)
IVORY='F8F2E9'          # Primary Ivory
SAND='D7D1BD'           # Pastel Sand (gridlines/subtle bg)
PEACH='F6CA9E'          # Pastel Peach (highlight)
MINT='ABE69E'           # Pastel Mint (true unique rows)

# Legacy aliases used in layout (mapped to Guild equivalents)
DARK_BLUE=CHARCOAL; MED_BLUE=FOREST; LIGHT_BLUE=SAND
GREY='F2F2F2'; WHITE='FFFFFF'; GREEN=MINT; YELLOW='FFFF00'

def fill_c(h): return PatternFill('solid', fgColor=h)
def thin():
    s=Side(style='thin',color='BFBFBF')
    return Border(left=s,right=s,top=s,bottom=s)
def acct_border(ws,row,ncols):
    b=Border(top=Side(style='thin',color='000000'),bottom=Side(style='double',color='000000'),
             left=Side(style='thin',color='BFBFBF'),right=Side(style='thin',color='BFBFBF'))
    for c in range(1,ncols+1): ws.cell(row,c).border=b

def hdr(ws,r,c,txt,bg=MED_BLUE,color=WHITE):
    cell=ws.cell(r,c,txt)
    cell.font=Font(name='Arial',bold=True,color=color,size=9)
    cell.fill=fill_c(bg); cell.border=thin()
    cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)

def tc(ws,r,c,v,bold=False,bg=None,color='000000',center=False):
    cell=ws.cell(r,c,v if v is not None else '')
    cell.font=Font(name='Arial',bold=bold,color=color,size=9)
    cell.border=thin()
    cell.alignment=Alignment(horizontal='center' if center else 'left',vertical='center')
    if bg: cell.fill=fill_c(bg)
    return cell

def mc(ws,r,c,v,bg=None):
    cell=ws.cell(r,c,round(v) if v is not None else 0)
    cell.number_format='$#,##0;($#,##0);"-"'
    cell.font=Font(name='Arial',size=9); cell.border=thin()
    cell.alignment=Alignment(horizontal='right')
    if bg: cell.fill=fill_c(bg)

def nc(ws,r,c,v,bg=None):
    cell=ws.cell(r,c,int(v) if v else 0)
    cell.number_format='#,##0'; cell.font=Font(name='Arial',size=9)
    cell.border=thin(); cell.alignment=Alignment(horizontal='right')
    if bg: cell.fill=fill_c(bg)

def pct(ws,r,c,v,bg=None):
    cell=ws.cell(r,c,v)
    cell.number_format='0.0%;(0.0%);"-"'; cell.font=Font(name='Arial',size=9)
    cell.border=thin(); cell.alignment=Alignment(horizontal='right')
    if bg: cell.fill=fill_c(bg)

def dash(ws,r,c,bg=None):
    cell=ws.cell(r,c,'—'); cell.font=Font(name='Arial',size=9); cell.border=thin()
    cell.alignment=Alignment(horizontal='center')
    if bg: cell.fill=fill_c(bg)

def title_r(ws,r,txt,ncols):
    # Guild: Charcoal text on Ivory background
    c=ws.cell(r,1,txt); c.font=Font(name='Arial',bold=True,size=13,color=CHARCOAL)
    c.fill=fill_c(IVORY)
    if ncols>1: ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=ncols)
    ws.row_dimensions[r].height=24

def sec_r(ws,r,txt,ncols,bg=FOREST):
    # Guild: White text on Forest green (section) or Forest (annual)
    c=ws.cell(r,1,txt); c.font=Font(name='Arial',bold=True,color=WHITE,size=10)
    c.fill=fill_c(bg)
    if ncols>1: ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=ncols)
    ws.row_dimensions[r].height=18

def fix_cols(df):
    cols=list(df.columns); seen={}; out=[]
    for c in cols:
        cs=str(c).strip()
        seen[cs]=seen.get(cs,0)
        out.append(cs if seen[cs]==0 else f'{cs}_{seen[cs]}')
        seen[cs]+=1
    df.columns=out; return df

# ── CFP IDENTIFICATION WITH TRIGGER REASON ───────────────────────────────────
def get_cfp_with_reason(df, prog_col, uprog_col=None, ptype_col=None, desc_col=None,
                        penames_col=None, exp_col=None, partner_col=None, emp_col='Employee ID',
                        prior_cfp_ids=None):
    """
    Returns a boolean mask and a Series of trigger reason strings.
    Each row gets the first (highest-priority) reason that fired.

    prior_cfp_ids: optional set of Employee IDs confirmed CFP in the immediately
    preceding quarter.  These employees get a 1-quarter lookback: their PE rows
    this quarter are included via Pass 2/2b UNLESS the current row is blocked
    (e.g. it explicitly names a different certification like CFA or CRPC).
    """
    def uc(col):
        if col and col in df.columns: return df[col].fillna('').str.upper()
        return pd.Series('', index=df.index)

    p   = uc(prog_col)
    u   = uc(uprog_col)
    pt  = uc(ptype_col)
    d   = uc(desc_col)
    par = uc(partner_col)

    # direct CFP signal (for exclusion logic)
    direct = (
        p.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True) |
        u.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True) |
        pt.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True) |
        d.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True)
    )

    # Non-CFP certifications / designations — block these rows unless a direct
    # CFP signal is ALSO present on the same row.
    # Covers: other financial designations, legal/medical degrees, tech/project
    # management certifications, and HR/people certifications.
    NON_CFP_PATTERN = '|'.join([
        # Financial planning / wealth — NOT CFP
        r'CRPC', r'CHFC', r'CHARTERED FINANCIAL CONSULTANT',
        r'CLU', r'CHARTERED LIFE UNDERWRITER',
        r'CPWA', r'CERTIFIED PRIVATE WEALTH',
        r'RICP', r'RETIREMENT INCOME CERTIFIED',
        r'WMCP', r'WEALTH MANAGEMENT CERTIFIED',
        r'CHARTERED RETIREMENT PLANNING',   # catches CRPC spelled out
        r'CEP\b', r'CHARTERED ESTATE PLANNER',
        # Investment / securities
        r'\bCFA\b', r'CHARTERED FINANCIAL ANALYST',
        r'\bCIMA\b', r'CERTIFIED INVESTMENT MANAGEMENT',
        r'\bCFA\s+LEVEL', r'CFA\s+L[1-3]',
        # Accounting / tax
        r'\bCPA\b', r'CERTIFIED PUBLIC ACCOUNTANT',
        r'\bEA\b', r'ENROLLED AGENT',
        # Legal / medical
        r'\bJD\b', r'JURIS DOCTOR', r'LAW SCHOOL', r'LAW DEGREE',
        r'\bMD\b', r'MEDICAL DOCTOR', r'MEDICAL DEGREE',
        r'\bRN\b', r'REGISTERED NURSE',
        r'\bNP\b', r'NURSE PRACTITIONER',
        r'\bMBA\b',   # broad enough that standalone MBA ≠ CFP
        # Technology
        r'\bAWS\b', r'AMAZON WEB SERVICES',
        r'\bAZURE\b',
        r'\bGCP\b', r'GOOGLE CLOUD',
        r'COMPTIA',
        r'CISCO\b', r'\bCCNA\b', r'\bCCNP\b',
        r'\bCISSP\b', r'\bCEH\b',
        # Project / process management
        r'\bPMP\b', r'PROJECT MANAGEMENT PROFESSIONAL',
        r'\bPMI\b',
        r'\bSIX SIGMA\b', r'LEAN SIX SIGMA',
        r'\bSCRUM\b', r'\bCSM\b',
        # HR / coaching
        r'\bSHRM\b', r'\bPHR\b', r'\bSPHR\b',
        r'CERTIFIED COACH',
        # Insurance
        r'\bLUTC\b', r'\bFLMI\b',
    ])
    excl = (
        p.str.contains(NON_CFP_PATTERN, regex=True) |
        u.str.contains(NON_CFP_PATTERN, regex=True) |
        pt.str.contains(NON_CFP_PATTERN, regex=True) |
        d.str.contains(NON_CFP_PATTERN, regex=True)
    )
    # Only block if there is no direct CFP signal on the same row
    blocked = excl & ~direct

    # Partner-based detection: Academic Partner / Learning Partner / School column
    # These schools deliver Dalton's CFP curriculum under their own branding,
    # or are dedicated CFP education providers. Program Name is often overwritten
    # with a generic field of study (bug in TR submission), so we key off the
    # partner/school column + program type instead.
    # College for Financial Planning is a CFP-dedicated provider — include all
    # Certification, Certificate, and Master's Degree programs.
    # Bryant, Suffolk, Brett Danko: include Certification and Certificate types only.
    CERT_TYPES   = {'Certification', 'Certificate - Graduate', 'Certificate - Undergraduate'}
    MSDEG_TYPES  = {"Master's Degree"}
    EXCL_TYPES   = {"Bachelor's Degree", 'Doctorate'}  # clearly not CFP programs

    ptype_s = df[ptype_col].fillna('') if ptype_col and ptype_col in df.columns else pd.Series('', index=df.index)

    # Program Name allowlist for the "field of study overwrite" bug.
    # The bug replaced "CFP" with a generic academic field — only Finance,
    # Accounting, and Math/Mathematics are known to be affected. Exclude
    # Business Administration and similar non-CFP program names.
    BUG_PROG_NAMES = r'^(FINANCE|ACCOUNTING|MATH|MATHEMATICS|OTHER|)$'
    prog_upper = df[prog_col].fillna('').str.strip().str.upper()
    is_bug_prog = prog_upper.str.match(BUG_PROG_NAMES)

    partner_cfp = (
        (par.str.contains(r'COLLEGE FOR FINANCIAL PLANNING', regex=True) &
         (~ptype_s.isin(EXCL_TYPES)) & is_bug_prog) |
        (par.str.contains(r'BRYANT|SUFFOLK|BRETT DANKO', regex=True) &
         ptype_s.isin(CERT_TYPES) & is_bug_prog)
    )

    # Define ordered checks: (reason_label, boolean_series)
    checks = [
        ('Keyword: CFP / Certified Financial Planner',
            (p.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True) |
             u.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True) |
             pt.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True) |
             d.str.contains(r'CFP|CERTIFIED FINANCIAL PLANNER', regex=True))),
        ('Keyword: Financial Planning',
            (p.str.contains(r'FINANCIAL PLANNING', regex=True) |
             u.str.contains(r'FINANCIAL PLANNING', regex=True) |
             pt.str.contains(r'FINANCIAL PLANNING', regex=True) |
             d.str.contains(r'FINANCIAL PLANNING', regex=True))),
        ('Keyword: CPF (typo)',
            (p.str.contains(r'\bCPF\b', regex=True) |
             pt.str.contains(r'\bCPF\b', regex=True))),
        ('Provider: Dalton Education',
            (p.str.contains(r'DALTON', regex=True) |
             d.str.contains(r'DALTON', regex=True) |
             par.str.contains(r'DALTON', regex=True))),
        ('Provider: Brett Danko',
            (p.str.contains(r'DANKO|DANCO', regex=True) |
             d.str.contains(r'DANKO|DANCO', regex=True) |
             par.str.contains(r'BRETT DANKO|DANKO|DANCO', regex=True))),
        ('Provider: Zahn',
            (p.str.contains(r'ZAHN', regex=True) |
             d.str.contains(r'ZAHN', regex=True))),
        ('Provider: Guarantee to Pass',
            (p.str.contains(r'GUARANTEE TO PASS', regex=True) |
             d.str.contains(r'GUARANTEE TO PASS', regex=True))),
        ('Course Code: FP###',
            # Matches FP-prefixed CFP course codes (FP101 foundational + FP511-517 advanced)
            # AND bare course numbers like "Kaplan 515" or "511 General Principles"
            (p.str.contains(r'FP\s*10[1-9]|FP\s*51[1-7]|(?<!\d)51[1-7](?!\d)', regex=True) |
             pt.str.contains(r'FP\s*10[1-9]|FP\s*51[1-7]', regex=True) |
             d.str.contains(r'FP\s*10[1-9]|FP\s*51[1-7]|(?<!\d)51[1-7](?!\d)', regex=True))),
        ('Curriculum: Live Review',
            (p.str.contains(r'LIVE REVIEW', regex=True) |
             d.str.contains(r'LIVE REVIEW', regex=True))),
        ('Curriculum: Retirement Planning',
            (p.str.contains(r'RETIREMENT PLANNING', regex=True) |
             pt.str.contains(r'RETIREMENT PLANNING', regex=True) |
             d.str.contains(r'RETIREMENT PLANNING', regex=True))),
        ('Curriculum: Capstone Course',
            (p.str.contains(r'CAPSTONE COURSE', regex=True) |
             pt.str.contains(r'CAPSTONE COURSE', regex=True) |
             d.str.contains(r'CAPSTONE COURSE', regex=True))),
        ('Curriculum: Estate Planning',
            (p.str.contains(r'ESTATE PLANNING', regex=True) |
             pt.str.contains(r'ESTATE PLANNING', regex=True) |
             d.str.contains(r'ESTATE PLANNING', regex=True))),
        ('Curriculum: MSFP',
            (p.str.contains(r'MSFP', regex=True) |
             pt.str.contains(r'MSFP', regex=True) |
             d.str.contains(r'MSFP', regex=True))),
        ('Curriculum: HS 328 / CAP 539',
            (p.str.contains(r'HS\s*328|CAP\s*539', regex=True) |
             pt.str.contains(r'HS\s*328', regex=True) |
             d.str.contains(r'HS\s*328|CAP\s*539', regex=True))),
        ('Partner: College for Financial Planning (CFP Provider)',
            partner_cfp & par.str.contains(r'COLLEGE FOR FINANCIAL PLANNING', regex=True)),
        ('Partner: Bryant University (Dalton CFP Partner)',
            partner_cfp & par.str.contains(r'BRYANT', regex=True)),
        ('Partner: Suffolk University (Dalton CFP Partner)',
            partner_cfp & par.str.contains(r'SUFFOLK', regex=True)),
        ('Partner: Brett Danko Educational Center',
            partner_cfp & par.str.contains(r'BRETT DANKO|DANKO', regex=True)),
    ]

    # Build reason series — first match wins
    reason = pd.Series('', index=df.index, dtype=str)
    kw_mask = pd.Series(False, index=df.index)
    for label, condition in checks:
        fired = condition & ~blocked
        kw_mask = kw_mask | fired
        # only assign if not already assigned
        unset = reason == ''
        reason = reason.where(~(fired & unset), other=label)

    # Program type gate: keyword/partner signals only count if the row is
    # Certification/Certificate type OR a Professional Expenses row.
    # Master's degrees, bachelor's degrees, doctorates with CFP-sounding program
    # names (e.g. "Personal Financial Planning" major) are NOT CFP for our purposes.
    KEYWORD_ELIG_TYPES = {
        'Certification', 'Certificate', 'Certificates and Bootcamps',
        'Certificate - Graduate', 'Certificate - Undergraduate',
    }
    is_cert_type = pd.Series(False, index=df.index)
    is_pe_type   = pd.Series(False, index=df.index)
    if ptype_col and ptype_col in df.columns:
        is_cert_type = df[ptype_col].fillna('').isin(KEYWORD_ELIG_TYPES)
    if exp_col and exp_col in df.columns:
        is_pe_type = df[exp_col].fillna('').str.upper().str.contains('PROFESSIONAL', na=False)
    kw_mask = kw_mask & (is_cert_type | is_pe_type)

    # Pass 2: blank PE rows for confirmed CFP employees
    # cfp_ids = keyword-matched employees THIS quarter
    # extended_cfp_ids also includes prior-quarter confirmed employees (1-quarter lookback)
    cfp_ids = set(df[kw_mask][emp_col].dropna().unique())
    extended_cfp_ids = cfp_ids | (set(prior_cfp_ids) if prior_cfp_ids else set())

    # Pass 2: blank/generic PE rows for confirmed CFP employees
    # "blank" includes truly empty Program Name AND the generic placeholder "Other"
    # Pass 1b: $730 exact PE spend = CFP Board exam registration fee.
    # This is the known CFP exam fee. A PE row at exactly $730 with no conflicting
    # non-CFP signal is treated as a CFP exam fee regardless of description text.
    # (Handles cases where employee wrote "Exam fee" rather than "CFP Exam fee".)
    cfp_exam_fee = pd.Series(False, index=df.index)
    if exp_col and exp_col in df.columns and 'Total Spend' in df.columns:
        spend_s = pd.to_numeric(df['Total Spend'], errors='coerce')
        cfp_exam_fee = (
            (df[exp_col] == 'Professional Expenses') &
            (spend_s == 730.0) &
            ~blocked
        )
        reason = reason.where(
            ~(cfp_exam_fee & (reason == '')),
            other='CFP Exam Fee: $730 (known exam fee amount)'
        )
        kw_mask = kw_mask | cfp_exam_fee

    GENERIC_PROG = {'', 'other', 'other program'}
    is_generic_prog = df[prog_col].fillna('').str.strip().str.lower().isin(GENERIC_PROG)

    blank_pe = pd.Series(False, index=df.index)
    if exp_col and exp_col in df.columns:
        blank_pe = (
            is_generic_prog &
            (df[exp_col] == 'Professional Expenses') &
            (df[emp_col].isin(extended_cfp_ids)) &
            ~blocked
        )
        reason = reason.where(
            ~(blank_pe & (reason == '')),
            other='Pass 2: Blank PE (confirmed CFP employee)'
        )

    # Pass 2b: PE rows with a generic-but-interpretable PE Name for confirmed CFP employees.
    # Covers: "Certification Exam Fees", "Certification Exam Prep Course Fees",
    #         "Supplemental Materials", "License Exam Prep Course Fees", etc.
    # These names don't specify WHICH certification, but for employees already
    # confirmed CFP (this quarter or last) we count them — unless blocked by a
    # conflicting cert signal in the description.
    pe_cert = pd.Series(False, index=df.index)
    if penames_col and penames_col in df.columns and exp_col:
        pen = df[penames_col].fillna('').str.upper()
        pe_cert = (
            (df[exp_col] == 'Professional Expenses') &
            pen.str.contains(r'CERTIFICATION|SUPPLEMENTAL|LICENSE EXAM', regex=True) &
            (df[emp_col].isin(extended_cfp_ids)) &
            ~blocked
        )
        reason = reason.where(
            ~(pe_cert & (reason == '')),
            other='Pass 2b: PE Certification name (confirmed CFP employee)'
        )

    final_mask = kw_mask | blank_pe | pe_cert   # cfp_exam_fee is already merged into kw_mask
    return final_mask, reason

# ── LOAD DATA AND BUILD PER-PERIOD CFP FRAMES ────────────────────────────────
UPLOADS = '/sessions/zealous-epic-cerf/mnt/uploads'
WORKSPACE = '/sessions/zealous-epic-cerf/mnt/Fidelity CFO Spend Report'

periods = {}  # period_label -> {'df': cfp_df_with_reason, 'ta':(n,s,avg), 'tr':(n,s,avg), 'all':(n,s,avg), 'note': str}

def q_stats(cfp_df, fund_col, spend_col, ta_val='Tuition Assistance', tr_val='Reimbursement', emp='Employee ID'):
    def s(sub):
        if len(sub)==0: return (0, 0.0, 0.0)
        g = sub.groupby(emp)[spend_col].sum()
        return (len(g), float(g.sum()), float(g.sum()/len(g)))
    ta = s(cfp_df[cfp_df[fund_col]==ta_val])
    tr = s(cfp_df[cfp_df[fund_col]==tr_val])
    all_g = cfp_df.groupby(emp)[spend_col].sum()
    all_s = (len(all_g), float(all_g.sum()), float(all_g.sum()/len(all_g)) if len(all_g)>0 else 0.0)
    return ta, tr, all_s


NOTES_2023 = {
    'Q1 2023': 'CFP added to TA catalog via American College in March 2023 — minimal TA uptake in launch quarter; TR channel already active',
    'Q2 2023': 'American College TA enrollment gains traction: ~20 TA learners vs. 710 self-pay TR; program awareness building',
    'Q3 2023': 'TR steady at 597; TA growing to 68 learners as American College catalog visibility increases through summer',
    'Q4 2023': 'Strongest 2023 quarter — TA accelerates to 162 learners ahead of Dalton/CeriFi joining catalog in January 2024',
}

NOTES_RAW = {
    'Q1 2024': 'Dalton & CeriFi added to TA catalog Jan 2024 — TR still dominant as in-network CFP enrollment ramps up',
    'Q2 2024': 'First TA-dominant quarter; Dalton enrollment drives 414 TA learners & $3.1M TA spend — largest TA spend in 2024',
    'Q3 2024': 'Dual-channel steady-state; 296 TA + 472 TR learners reflect summer cohort enrollments across both channels',
    'Q4 2024': 'Peak TA quarter: 874 TA learners — year-end enrollment surge & benefits deadline spending drive high TA volume',
    'Q1 2025': 'Near-equal channel split (370 TA vs. 430 TR); TR overtakes TA in headcount for the first time since launch',
    'Q2 2025': 'TA softens to 248 learners as self-pay TR grows to 392 — early signs of channel migration ahead of August removal',
    'Q3 2025': 'CFP removed from TA catalog Aug 2025 — final dual-channel quarter; TR elevated as transition begins mid-quarter',
    'Q4 2025': 'First full TR-only quarter post-TA removal; 554 learners ($1.43M) confirms demand is holding in self-pay model',
    'Q1 2026': 'Record TR quarter all-time: 730 learners / $2.06M — highest single-quarter TR headcount in program history',
}

# ── 2023 ─────────────────────────────────────────────────────────────────────
print("Loading 2023...")
# Per-quarter identification with 1-quarter lookback.
# prior_ids carries confirmed CFP employee IDs from the previous quarter.
df23 = pd.read_excel(f'{UPLOADS}/Fidelity 2023 Certificate_Certification spend.xlsx')
df23.columns = [c.strip() for c in df23.columns]
df23['_date'] = pd.to_datetime(df23['Spend Delivered to Employer on'], errors='coerce')
df23['_q']    = df23['_date'].dt.to_period('Q').astype(str)

prior_ids = set()   # no lookback for Q1 2023 (first quarter in dataset)
for q_code, label in [('2023Q1','Q1 2023'),('2023Q2','Q2 2023'),('2023Q3','Q3 2023'),('2023Q4','Q4 2023')]:
    q_slice = df23[df23['_q'] == q_code].copy()
    mask_q, reason_q = get_cfp_with_reason(
        q_slice,
        prog_col='Program Name',
        uprog_col='User Provided Program Name',
        ptype_col='Program Type',
        desc_col='Professional Expenses - Description(s)',
        penames_col='Professional Expenses - Name(s)',
        partner_col='School',
        exp_col='Expense Type Name',
        prior_cfp_ids=prior_ids,
    )
    qdf = q_slice[mask_q].copy()
    qdf['_trigger']  = reason_q[mask_q].values
    qdf['_modality'] = qdf['Funding Type']
    ta, tr, all_s = q_stats(qdf, '_modality', 'Total Spend',
                            ta_val='Tuition Assistance', tr_val='Reimbursement')
    periods[label] = {'df': qdf, 'ta': ta, 'tr': tr, 'all': all_s,
                      'note': NOTES_2023.get(label, '')}
    print(f"  {label}: {len(qdf)} rows, TA={ta[0]} ${ta[1]:,.0f} | TR={tr[0]} ${tr[1]:,.0f} | ALL={all_s[0]}")
    # Roll forward: confirmed CFP employees this quarter become prior_ids for next quarter
    prior_ids = set(qdf['Employee ID'].dropna().unique())

# ── 2024–Q1 2026: FLAT RAW FILE (Spend Delivered to Employer on) ────────────
# Single source: "Fidelity 2024 - Q1 2026 Raw Data.xlsx"
# Pulled from Looker:
#   https://guildedu.looker.com/explore/external_employers_core_metrics/fct_learner_spend_reporting?qid=hVzyCTE6AC3wBKRYieIwxR&origin_space=lookml&toggle=fil
# Uses "Spend Delivered to Employer on" for quarter assignment — consistent
# with the 2023 file. Replaces the per-quarter 2024/2025 source files which
# used "Tax Eligible on Date" (causing quarterly misattribution, though
# annual totals were only ~3% off). No Q3 2024 hybrid needed.
print("Loading 2024–Q1 2026 from flat raw file...")
# NOTE: CFP identification runs PER QUARTER so that Pass 2 / Pass 2b confirmed-employee
# logic is always scoped to within-quarter rows only.  An employee who had CFP spend in
# Q1 2024 will NOT pull in their unrelated PE rows in Q1 2026.
df_raw = pd.read_excel(f'{UPLOADS}/Fidelity 2024 - Q1 2026 Raw Data.xlsx', sheet_name='sheet1')
df_raw.columns = [c.strip() for c in df_raw.columns]
df_raw['_date'] = pd.to_datetime(df_raw['Spend Delivered to Employer on'], errors='coerce')
df_raw['_q']    = df_raw['_date'].dt.to_period('Q').astype(str)

QUARTER_MAP_RAW = [
    ('2024Q1', 'Q1 2024'), ('2024Q2', 'Q2 2024'),
    ('2024Q3', 'Q3 2024'), ('2024Q4', 'Q4 2024'),
    ('2025Q1', 'Q1 2025'), ('2025Q2', 'Q2 2025'),
    ('2025Q3', 'Q3 2025'), ('2025Q4', 'Q4 2025'),
    ('2026Q1', 'Q1 2026'),
]
# prior_ids carries over from Q4 2023 — employees confirmed CFP in the last 2023 quarter
# feed into Q1 2024 for the 1-quarter lookback across the year boundary.
for q_code, label in QUARTER_MAP_RAW:
    q_slice = df_raw[df_raw['_q'] == q_code].copy()
    mask_q, reason_q = get_cfp_with_reason(
        q_slice,
        prog_col='Program Name',
        uprog_col='User Provided Program Name',
        ptype_col='Program Type',
        desc_col='Professional Expenses - Description(s)',
        penames_col='Professional Expenses - Name(s)',
        partner_col='School',
        exp_col='Expense Type Name',
        prior_cfp_ids=prior_ids,
    )
    qdf = q_slice[mask_q].copy()
    qdf['_trigger']  = reason_q[mask_q].values
    qdf['_modality'] = qdf['Funding Type']
    ta, tr, all_s = q_stats(qdf, '_modality', 'Total Spend',
                            ta_val='Tuition Assistance', tr_val='Reimbursement')
    note = NOTES_RAW.get(label, 'Source: flat raw file — Spend Delivered to Employer on date')
    periods[label] = {'df': qdf, 'ta': ta, 'tr': tr, 'all': all_s, 'note': note}
    print(f"  {label}: {len(qdf)} rows, TA={ta[0]} ${ta[1]:,.0f} | TR={tr[0]} ${tr[1]:,.0f} | ALL={all_s[0]}")
    prior_ids = set(qdf['Employee ID'].dropna().unique())

# ── REVERSAL ADJUSTMENT ───────────────────────────────────────────────────────
# Employee a680942: $5,395 CFP TA paid in Q3 2025 (2025-07-18), reversed in
# Q4 2025 (2025-10-10).  Per reporting convention, book the reversal in the
# originating quarter (Q3 2025) so spend nets to $0 for that employee in Q3,
# and Q4 2025 shows no TA activity.
_rev_mask_q4 = (
    (periods['Q4 2025']['df']['Employee ID'] == 'a680942') &
    (pd.to_numeric(periods['Q4 2025']['df']['Total Spend'], errors='coerce') < 0)
)
if _rev_mask_q4.any():
    _rev_rows = periods['Q4 2025']['df'][_rev_mask_q4].copy()
    periods['Q4 2025']['df'] = periods['Q4 2025']['df'][~_rev_mask_q4].reset_index(drop=True)
    periods['Q3 2025']['df'] = pd.concat(
        [periods['Q3 2025']['df'], _rev_rows], ignore_index=True
    )
    for _lbl in ['Q3 2025', 'Q4 2025']:
        _d = periods[_lbl]['df']
        _ta, _tr, _all = q_stats(_d, '_modality', 'Total Spend',
                                 ta_val='Tuition Assistance', tr_val='Reimbursement')
        periods[_lbl]['ta'] = _ta
        periods[_lbl]['tr'] = _tr
        periods[_lbl]['all'] = _all
    print("  Reversal adjustment: a680942 -$5,395 moved from Q4 2025 → Q3 2025")

# ── ANNUAL TRUE UNIQUE LEARNER COUNTS ────────────────────────────────────────
# De-duplicate Employee IDs across all quarters within each year.
# For 2024 Q3, union the programmatic rows + hybrid TR IDs.
print("\nComputing annual true unique counts...")

def annual_unique(qs, modality=None):
    """Union of all Employee IDs across quarters; optionally filter by _modality."""
    ids = set()
    for q in qs:
        qdf = periods[q]['df']
        if modality:
            qdf = qdf[qdf['_modality'] == modality]
        ids |= set(qdf['Employee ID'].dropna().unique())
    return len(ids)

annual_unique_counts = {}
for yr, qs in [('2023',['Q1 2023','Q2 2023','Q3 2023','Q4 2023']),
               ('2024',['Q1 2024','Q2 2024','Q3 2024','Q4 2024']),
               ('2025',['Q1 2025','Q2 2025','Q3 2025','Q4 2025'])]:
    annual_unique_counts[yr] = {
        'total': annual_unique(qs),
        'ta':    annual_unique(qs, 'Tuition Assistance'),
        'tr':    annual_unique(qs, 'Reimbursement'),
    }
for yr, d in annual_unique_counts.items():
    print(f"  {yr} true unique — Total: {d['total']}, TA: {d['ta']}, TR: {d['tr']}")

print("\nAll periods loaded. Building Excel...")

# ── BUILD EXCEL ───────────────────────────────────────────────────────────────
wb = Workbook()

# ── TAB 1: CFP Summary & Trends ───────────────────────────────────────────────
ws1 = wb.active
ws1.title = 'CFP Summary & Trends'

period_order = ['Q1 2023','Q2 2023','Q3 2023','Q4 2023',
                'Q1 2024','Q2 2024','Q3 2024','Q4 2024',
                'Q1 2025','Q2 2025','Q3 2025','Q4 2025','Q1 2026']

NCOLS = 11
title_r(ws1, 1, 'Fidelity CFP Program — Quarterly Summary & Trends', NCOLS)
ws1.cell(2,1,'Date range: Q1 2024 through Q1 2026').font = Font(name='Arial',bold=True,size=10)
ws1.merge_cells(start_row=2,start_column=1,end_row=2,end_column=NCOLS)
ws1.row_dimensions[3].height = 6

r = 4
# Section header
sec_r(ws1, r, 'CFP Learner & Spend Summary by Quarter', NCOLS)
r += 1

col_hdrs = [
    'Period', 'TA Unique\nLearners', 'TA Spend', 'TA Avg/\nLearner',
    'TR Unique\nLearners', 'TR Spend', 'TR Avg/\nLearner',
    'Total Unique\nLearners', 'Total Spend', 'Avg/Learner\n(All)', 'Notes'
]
col_widths = [14, 12, 15, 14, 12, 15, 14, 12, 15, 14, 42]
for ci, h in enumerate(col_hdrs, 1):
    hdr(ws1, r, ci, h)
ws1.row_dimensions[r].height = 35
r += 1

group_labels = {
    'Q1 2023': '2023', 'Q2 2023': None, 'Q3 2023': None, 'Q4 2023': None,
    'Q1 2024': '2024', 'Q2 2024': None, 'Q3 2024': None, 'Q4 2024': None,
    'Q1 2025': '2025', 'Q2 2025': None, 'Q3 2025': None, 'Q4 2025': None,
    'Q1 2026': '2026 (YTD)',
}
last_group = None
row_idx = 0
for period in period_order:
    p = periods[period]
    group = group_labels[period]
    if group and group != last_group:
        sec_r(ws1, r, group, NCOLS, bg=MED_BLUE)
        r += 1
        last_group = group
    bg = GREY if row_idx % 2 == 0 else None
    ta, tr, all_s = p['ta'], p['tr'], p['all']
    tc(ws1, r, 1, period, bold=True, bg=bg)
    if ta[0] > 0:
        nc(ws1, r, 2, ta[0], bg=bg); mc(ws1, r, 3, ta[1], bg=bg); mc(ws1, r, 4, ta[2], bg=bg)
    else:
        dash(ws1, r, 2, bg=bg); dash(ws1, r, 3, bg=bg); dash(ws1, r, 4, bg=bg)
    nc(ws1, r, 5, tr[0], bg=bg); mc(ws1, r, 6, tr[1], bg=bg); mc(ws1, r, 7, tr[2], bg=bg)
    nc(ws1, r, 8, all_s[0], bg=bg); mc(ws1, r, 9, all_s[1], bg=bg); mc(ws1, r, 10, all_s[2], bg=bg)
    tc(ws1, r, 11, p['note'], bg=bg)
    r += 1; row_idx += 1

# Annual totals
ws1.row_dimensions[r].height = 6; r += 1
sec_r(ws1, r, 'Annual Totals', NCOLS, bg=DARK_BLUE); r += 1
for yr_label, qs, yr_key in [
    ('2023 Annual', ['Q1 2023','Q2 2023','Q3 2023','Q4 2023'], '2023'),
    ('2024 Annual', ['Q1 2024','Q2 2024','Q3 2024','Q4 2024'], '2024'),
    ('2025 Annual', ['Q1 2025','Q2 2025','Q3 2025','Q4 2025'], '2025'),
]:
    ta_s=sum(periods[q]['ta'][1] for q in qs); tr_s=sum(periods[q]['tr'][1] for q in qs)
    all_s2=ta_s+tr_s
    true_u=annual_unique_counts[yr_key]['total']
    avg_all=all_s2/true_u if true_u else 0
    # Spend totals row
    tc(ws1, r, 1, yr_label, bold=True, bg=LIGHT_BLUE)
    dash(ws1, r, 2, bg=LIGHT_BLUE); mc(ws1, r, 3, ta_s, bg=LIGHT_BLUE); dash(ws1, r, 4, bg=LIGHT_BLUE)
    dash(ws1, r, 5, bg=LIGHT_BLUE); mc(ws1, r, 6, tr_s, bg=LIGHT_BLUE); dash(ws1, r, 7, bg=LIGHT_BLUE)
    dash(ws1, r, 8, bg=LIGHT_BLUE); mc(ws1, r, 9, all_s2, bg=LIGHT_BLUE); mc(ws1, r, 10, avg_all, bg=LIGHT_BLUE)
    ws1.cell(r, 11).fill=fill_c(LIGHT_BLUE); ws1.cell(r, 11).border=thin()
    acct_border(ws1, r, NCOLS); r += 1
    # True unique learners sub-row (green) — TA | TR | Total de-duped
    true_ta = annual_unique_counts[yr_key]['ta']
    true_tr = annual_unique_counts[yr_key]['tr']
    sum_qtrs = sum(periods[q]['all'][0] for q in qs)
    note = f'De-duped across all 4 quarters — TA: {true_ta:,} unique  |  TR: {true_tr:,} unique  |  Total: {true_u:,} unique  |  Quarterly sum was {sum_qtrs:,} (overlap: {sum_qtrs-true_u:,})'
    cell=ws1.cell(r, 1, f'  ↳ True Unique Learners ({yr_key})')
    cell.font=Font(name='Arial',bold=True,italic=True,color='000000',size=9)
    cell.border=thin(); cell.alignment=Alignment(horizontal='left',vertical='center')
    cell.fill=fill_c(GREEN)
    nc(ws1, r, 2, true_ta, bg=GREEN)
    mc(ws1, r, 3, ta_s, bg=GREEN)
    dash(ws1, r, 4, bg=GREEN)
    nc(ws1, r, 5, true_tr, bg=GREEN)
    mc(ws1, r, 6, tr_s, bg=GREEN)
    dash(ws1, r, 7, bg=GREEN)
    nc(ws1, r, 8, true_u, bg=GREEN)
    mc(ws1, r, 9, all_s2, bg=GREEN)
    mc(ws1, r, 10, avg_all, bg=GREEN)
    tc(ws1, r, 11, note, bg=GREEN)
    acct_border(ws1, r, NCOLS); r += 1

# Pre-Guild Historical Baseline
ws1.row_dimensions[r].height = 8; r += 1
sec_r(ws1, r, 'Pre-Guild Historical Baseline (Source: Fidelity Internal Analysis, Nov 2024)', NCOLS, bg=SAPPHIRE); r += 1
# Sub-header
pre_hdrs = ['Year', None, 'Total Learners', None, None, None, None, None, 'Avg Cost / Learner', None, 'Notes']
pre_hdr_spans = [(1,2),(3,7),(8,10),(11,11)]
# Use a simple single-row header for the 3 data columns we have
hdr(ws1, r, 1,  'Year',                  bg=SAPPHIRE)
ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
hdr(ws1, r, 3,  'Total Unique Learners',  bg=SAPPHIRE)
ws1.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
hdr(ws1, r, 8,  'Avg Cost / Learner',     bg=SAPPHIRE)
ws1.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
hdr(ws1, r, 11, 'Notes',                  bg=SAPPHIRE)
ws1.row_dimensions[r].height = 22; r += 1

pre_guild = [
    ('2020', 983,  2035, 'Pre-Guild (Edcor). All TR. Source: Fidelity internal CFP analysis (Nov 2024).'),
    ('2021', 1102, 2087, 'Pre-Guild (Edcor). All TR. +10.7% learner growth YoY. Source: Fidelity internal CFP analysis (Nov 2024).'),
    ('2022', 1265, 2134, 'Pre-Guild (Edcor). All TR. +16.1% learner growth YoY. Source: Fidelity internal CFP analysis (Nov 2024).'),
]
for i, (yr, learners, avg, note) in enumerate(pre_guild):
    bg = GREY if i % 2 == 0 else None
    tc(ws1, r, 1, yr, bold=True, bg=bg)
    ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell3 = ws1.cell(r, 3, learners)
    cell3.font = Font(name='Arial', size=9)
    cell3.number_format = '#,##0'; cell3.border = thin()
    cell3.alignment = Alignment(horizontal='center', vertical='center')
    if bg: cell3.fill = fill_c(bg)
    ws1.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    cell8 = ws1.cell(r, 8, avg)
    cell8.font = Font(name='Arial', size=9)
    cell8.number_format = '$#,##0'; cell8.border = thin()
    cell8.alignment = Alignment(horizontal='center', vertical='center')
    if bg: cell8.fill = fill_c(bg)
    ws1.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
    tc(ws1, r, 11, note, bg=bg)
    # Fill border gaps on merged cells
    for col in [2,4,5,6,7,9,10]:
        c = ws1.cell(r, col)
        c.border = thin()
        if bg: c.fill = fill_c(bg)
    ws1.row_dimensions[r].height = 25; r += 1

ws1.row_dimensions[r].height = 4; r += 1

# Key insights
ws1.row_dimensions[r].height = 8; r += 1
sec_r(ws1, r, 'Key Insights', NCOLS); r += 1
insights = [
    ('1', 'CFP TA removed from catalog August 2025 — Q4 2025 and Q1 2026 are nearly all TR (small residual TA from grandfathered in-flight courses).'),
    ('2', 'TR volume is growing post-removal: Q1 2026 TR (~771 learners / ~$2.1M) is the highest TR quarter on record.'),
    ('3', 'Average cost per learner dropped sharply after TA removal (TA-era avg ~$4,200–7,500 → TR-only avg ~$2,700–2,850), reflecting TR\'s lower per-ticket cost vs. direct tuition payments.'),
    ('4', 'Q4 2024 was peak TA quarter: ~907 TA learners, ~$3.59M TA spend — driven by annual enrollment timing and benefits windows.'),
    ('5', '2025 full-year spend (~$11.3M) trails 2024 (~$14.1M) due to mid-year TA channel closure. 2026 is pacing toward $7–9M TR-only baseline.'),
]
for num, text in insights:
    bg = GREY if int(num) % 2 == 0 else None
    tc(ws1, r, 1, f'{num}.', bold=True, bg=bg, center=True)
    cell = ws1.cell(r, 2, text)
    cell.font = Font(name='Arial', size=9)
    cell.border = thin()
    cell.alignment = Alignment(wrap_text=True)
    if bg: cell.fill = fill_c(bg)
    ws1.merge_cells(start_row=r, start_column=2, end_row=r, end_column=NCOLS)
    ws1.row_dimensions[r].height = 30
    r += 1

for ci, w in enumerate(col_widths, 1):
    ws1.column_dimensions[get_column_letter(ci)].width = w
ws1.freeze_panes = 'A7'

# ── CHART DATA SHEET ─────────────────────────────────────────────────────────
ws_cd = wb.create_sheet('_Chart Data')
ws_cd.sheet_state = 'hidden'
cd_headers = ['Period','TA Learners','TA Spend','TR Learners','TR Spend','Total Learners','Total Spend','Avg/Learner']
for ci, h in enumerate(cd_headers, 1): ws_cd.cell(1, ci, h)
for ri, period in enumerate(period_order, 2):
    p = periods[period]
    ta, tr, all_s = p['ta'], p['tr'], p['all']
    ws_cd.cell(ri, 1, period)
    ws_cd.cell(ri, 2, ta[0] if ta[0] > 0 else 0)
    ws_cd.cell(ri, 3, round(ta[1]) if ta[1] > 0 else 0)
    ws_cd.cell(ri, 4, tr[0])
    ws_cd.cell(ri, 5, round(tr[1]))
    ws_cd.cell(ri, 6, all_s[0])
    ws_cd.cell(ri, 7, round(all_s[1]))
    ws_cd.cell(ri, 8, round(all_s[2]))

N_PERIODS = len(period_order)  # 13 rows of data (rows 2–14)

def make_spend_chart(title, anchor_ws, anchor_cell, width=18, height=11):
    """Stacked bar: TA Spend + TR Spend by quarter."""
    chart = BarChart()
    chart.type = 'col'; chart.grouping = 'stacked'; chart.overlap = 100
    chart.title = title  # pass None to suppress internal title (use worksheet header)
    chart.y_axis.title = 'Spend ($)'; chart.x_axis.title = None
    chart.y_axis.numFmt = '$#,##0'
    chart.width = width; chart.height = height
    chart.legend.position = 'b'
    cats = Reference(ws_cd, min_col=1, min_row=2, max_row=N_PERIODS+1)
    ta_ref = Reference(ws_cd, min_col=3, min_row=1, max_row=N_PERIODS+1)
    tr_ref = Reference(ws_cd, min_col=5, min_row=1, max_row=N_PERIODS+1)
    ta_s = Series(ta_ref, title_from_data=True)
    tr_s = Series(tr_ref, title_from_data=True)
    # Guild brand: Forest green = TA, Orange = TR
    ta_s.graphicalProperties.solidFill = FOREST    # #366445
    tr_s.graphicalProperties.solidFill = ORANGE    # #ED732E
    chart.append(ta_s); chart.append(tr_s)
    chart.set_categories(cats)
    anchor_ws.add_chart(chart, anchor_cell)
    return chart

def make_learner_chart(title, anchor_ws, anchor_cell, width=18, height=11):
    """Stacked bar: TA Learners + TR Learners by quarter."""
    chart = BarChart()
    chart.type = 'col'; chart.grouping = 'stacked'; chart.overlap = 100
    chart.title = title
    chart.y_axis.title = 'Unique Learners'; chart.x_axis.title = None
    chart.width = width; chart.height = height
    chart.legend.position = 'b'
    cats = Reference(ws_cd, min_col=1, min_row=2, max_row=N_PERIODS+1)
    ta_ref = Reference(ws_cd, min_col=2, min_row=1, max_row=N_PERIODS+1)
    tr_ref = Reference(ws_cd, min_col=4, min_row=1, max_row=N_PERIODS+1)
    ta_s = Series(ta_ref, title_from_data=True)
    tr_s = Series(tr_ref, title_from_data=True)
    # Guild brand: Forest green = TA, Orange = TR
    ta_s.graphicalProperties.solidFill = FOREST    # #366445
    tr_s.graphicalProperties.solidFill = ORANGE    # #ED732E
    chart.append(ta_s); chart.append(tr_s)
    chart.set_categories(cats)
    anchor_ws.add_chart(chart, anchor_cell)
    return chart

def make_avg_chart(title, anchor_ws, anchor_cell, width=18, height=11):
    """Line: Average spend per learner by quarter."""
    chart = LineChart()
    chart.title = title
    chart.y_axis.title = 'Avg Spend / Learner ($)'; chart.x_axis.title = None
    chart.y_axis.numFmt = '$#,##0'
    chart.width = width; chart.height = height
    chart.legend.position = 'b'
    cats = Reference(ws_cd, min_col=1, min_row=2, max_row=N_PERIODS+1)
    avg_ref = Reference(ws_cd, min_col=8, min_row=1, max_row=N_PERIODS+1)
    avg_s = Series(avg_ref, title_from_data=True)
    # Guild brand: Sapphire line with circular markers
    avg_s.graphicalProperties.line.solidFill = SAPPHIRE  # #3862BD
    avg_s.graphicalProperties.line.width = 22225
    avg_s.marker.symbol = 'circle'; avg_s.marker.size = 6
    avg_s.marker.graphicalProperties.solidFill = SAPPHIRE
    avg_s.marker.graphicalProperties.line.solidFill = SAPPHIRE
    chart.append(avg_s)
    chart.set_categories(cats)
    anchor_ws.add_chart(chart, anchor_cell)
    return chart

# ── ANNUAL CHART DATA SHEET ──────────────────────────────────────────────────
# Combines pre-Guild Fidelity data (2020–2022) with Guild data (2023–2026 YTD)
ws_ad = wb.create_sheet('_Annual Data')
ws_ad.sheet_state = 'hidden'

# Pre-Guild baseline (source: Fidelity internal CFP analysis, Nov 2024)
# TR = payroll (education reimbursements); TA = $0 (no in-network option pre-Guild)
# Total spend = learners × avg education cost (excludes T&E overhead which ran separately)
_pre_guild = [
    ('2020',       0, 1_998_405,  983, 2035),  # 983 × $2,035
    ('2021',       0, 2_299_874, 1102, 2087),  # 1,102 × $2,087
    ('2022',       0, 2_699_510, 1265, 2134),  # 1,265 × $2,134
]

# Guild era: sum annual TA/TR spend; true-unique learner counts; avg = total / unique
def _annual_stats(qs, yr_key):
    ta_s = sum(periods[q]['ta'][1] for q in qs)
    tr_s = sum(periods[q]['tr'][1] for q in qs)
    unique = annual_unique_counts[yr_key]['total']
    avg = round((ta_s + tr_s) / unique) if unique else 0
    return round(ta_s), round(tr_s), unique, avg

_guild = [
    ('2023', *_annual_stats(['Q1 2023','Q2 2023','Q3 2023','Q4 2023'], '2023')),
    ('2024', *_annual_stats(['Q1 2024','Q2 2024','Q3 2024','Q4 2024'], '2024')),
    ('2025', *_annual_stats(['Q1 2025','Q2 2025','Q3 2025','Q4 2025'], '2025')),
]
# 2026: Q1 YTD only
_p26 = periods['Q1 2026']
_ta26, _tr26, _all26 = _p26['ta'], _p26['tr'], _p26['all']
_guild.append(('2026 YTD', round(_ta26[1]), round(_tr26[1]), _all26[0], round(_all26[2])))

_annual_rows = _pre_guild + _guild
# Col F: YoY % growth in total spend.  Base year 2020 = None.  2026 YTD = None (partial year).
_totals = [r[1]+r[2] for r in _annual_rows]
_pct_growth = [None]  # 2020: base year
for i in range(1, len(_totals)-1):
    _pct_growth.append((_totals[i]-_totals[i-1])/_totals[i-1])
_pct_growth.append(None)  # 2026 YTD: not comparable to full year

_ad_hdrs = ['Year','TA Spend','TR Spend','Total Learners','Avg Cost/Learner','YoY % Growth (Spend)']
for ci, h in enumerate(_ad_hdrs, 1): ws_ad.cell(1, ci, h)
for ri, (row, pct) in enumerate(zip(_annual_rows, _pct_growth), 2):
    for ci, v in enumerate(row, 1):
        ws_ad.cell(ri, ci, v)
    if pct is not None:
        ws_ad.cell(ri, 6, pct)

N_ANNUAL = len(_annual_rows)  # 7 rows of data (rows 2–8)


# ── Row-height constants (default Excel row = 15pt = 0.529cm) ────────────────
# Chart height (cm) / 0.529 gives approximate row span.
# We add a generous 30% buffer to prevent any overlap with worksheet elements.
def _chart_rows(height_cm, buffer=1.35):
    """Rows occupied by a chart of given height in cm (default row height 15pt)."""
    return int(height_cm / 0.529 * buffer) + 1


def make_annual_chart(anchor_ws, anchor_cell, width=26, height=14):
    """
    Fidelity-style combo chart:
      - Stacked bar: TA Spend (Forest green) + TR Spend (Orange)
      - Secondary axis line: YoY % growth in total spend (Sapphire/blue)
        with data labels showing growth % at each point.
    No internal chart title — use the worksheet section header above the anchor.
    """
    from openpyxl.chart.label import DataLabelList

    bar = BarChart()
    bar.type = 'col'; bar.grouping = 'stacked'; bar.overlap = 100
    bar.title = None  # title lives in the worksheet section header above
    bar.y_axis.title = 'Total Spend ($)'; bar.y_axis.numFmt = '$#,##0'
    bar.y_axis.axId = 10
    bar.x_axis.axId = 20
    bar.width = width; bar.height = height
    bar.legend.position = 'b'

    cats   = Reference(ws_ad, min_col=1, min_row=2, max_row=N_ANNUAL+1)
    ta_ref = Reference(ws_ad, min_col=2, min_row=1, max_row=N_ANNUAL+1)
    tr_ref = Reference(ws_ad, min_col=3, min_row=1, max_row=N_ANNUAL+1)
    ta_bar = Series(ta_ref, title_from_data=True)
    tr_bar = Series(tr_ref, title_from_data=True)
    ta_bar.graphicalProperties.solidFill = FOREST
    tr_bar.graphicalProperties.solidFill = ORANGE
    bar.append(ta_bar); bar.append(tr_bar)
    bar.set_categories(cats)

    # Secondary axis: % YoY growth in total spend (Sapphire blue line)
    line = LineChart()
    line.y_axis.axId    = 30
    line.y_axis.title   = '% YoY Growth'
    line.y_axis.numFmt  = '0%'
    line.y_axis.crosses = 'max'   # right-hand axis
    line.y_axis.crossAx = 10
    line.x_axis.axId    = 40
    line.x_axis.crossAx = 30

    pct_ref = Reference(ws_ad, min_col=6, min_row=1, max_row=N_ANNUAL+1)
    pct_s   = Series(pct_ref, title_from_data=True)
    pct_s.graphicalProperties.line.solidFill = SAPPHIRE
    pct_s.graphicalProperties.line.width = 25400
    pct_s.marker.symbol = 'circle'; pct_s.marker.size = 7
    pct_s.marker.graphicalProperties.solidFill = SAPPHIRE
    pct_s.marker.graphicalProperties.line.solidFill = SAPPHIRE

    # Data labels showing % value at each plotted point
    pct_s.dLbls = DataLabelList()
    pct_s.dLbls.showVal = True
    pct_s.dLbls.showLegendKey = False
    pct_s.dLbls.showCatName  = False
    pct_s.dLbls.showSerName  = False
    pct_s.dLbls.numFmt = '0%'

    line.append(pct_s)
    bar += line
    anchor_ws.add_chart(bar, anchor_cell)
    return bar


def make_annual_data_table(ws, start_row):
    """
    Worksheet data table placed directly below the annual chart (Fidelity style):
    rows: [Year headers] | [# CFP Learners] | [Avg Education Cost/Learner]
    """
    years   = [r[0] for r in _annual_rows]
    lrns    = [r[3] for r in _annual_rows]
    avgs    = [r[4] for r in _annual_rows]
    n_cols  = len(years)

    # Set column widths on this sheet for the table
    ws.column_dimensions['A'].width = 26
    for ci in range(2, n_cols+3):
        ws.column_dimensions[get_column_letter(ci)].width = 13

    row_lbl = start_row

    # Year header row
    ws.cell(row_lbl, 1, '').border = thin()
    ws.cell(row_lbl, 1).fill = fill_c(MED_BLUE)
    for ci, yr in enumerate(years, 2):
        c = ws.cell(row_lbl, ci, yr)
        c.font = Font(name='Arial', bold=True, color=WHITE, size=9)
        c.fill = fill_c(MED_BLUE); c.border = thin()
        c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row_lbl].height = 18; row_lbl += 1

    # # CFP Learners row
    lbl1 = ws.cell(row_lbl, 1, '# of CFP Learners')
    lbl1.font = Font(name='Arial', bold=True, size=9)
    lbl1.fill = fill_c(GREY); lbl1.border = thin()
    lbl1.alignment = Alignment(horizontal='left', vertical='center')
    for ci, v in enumerate(lrns, 2):
        c = ws.cell(row_lbl, ci, v)
        c.font = Font(name='Arial', size=9)
        c.number_format = '#,##0'; c.fill = fill_c(GREY)
        c.border = thin()
        c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row_lbl].height = 16; row_lbl += 1

    # Avg Education Cost/Learner row
    lbl2 = ws.cell(row_lbl, 1, 'Avg Education Cost / Learner')
    lbl2.font = Font(name='Arial', bold=True, size=9)
    lbl2.border = thin()
    lbl2.alignment = Alignment(horizontal='left', vertical='center')
    for ci, v in enumerate(avgs, 2):
        c = ws.cell(row_lbl, ci, v)
        c.font = Font(name='Arial', size=9)
        c.number_format = '$#,##0'; c.border = thin()
        c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[row_lbl].height = 16


# ── CHARTS TAB ────────────────────────────────────────────────────────────────
# Row spacing: chart is anchored one row below each section header.
# Each chart's row span = _chart_rows(height_cm) to ensure headers are never
# covered. All charts have no internal title — the section header IS the title.
# ─────────────────────────────────────────────────────────────────────────────
ANNUAL_H  = 14   # cm
QTRLY_H   = 12   # cm
ANNUAL_ROWS = _chart_rows(ANNUAL_H)   # ~38 rows
QTRLY_ROWS  = _chart_rows(QTRLY_H)   # ~33 rows
TBL_ROWS    = 5   # data table + gap below annual chart

ws_ch = wb.create_sheet('CFP Charts')
ws_ch.sheet_view.showGridLines = False
title_r(ws_ch, 1, 'Fidelity CFP Program — Trend Charts', 20)
ws_ch.row_dimensions[1].height = 22

# ── Annual chart ──────────────────────────────────────────────────────────────
_R = 2   # running row pointer for Charts tab
sec_r(ws_ch, _R, 'Annual CFP Overview — 2020–2026 YTD  (Pre-Guild baseline + Guild era)', 20)
ws_ch.row_dimensions[_R].height = 16
_annual_anchor = _R + 1
make_annual_chart(ws_ch, f'A{_annual_anchor}', width=26, height=ANNUAL_H)

# Data table starts well below chart end
_tbl_start = _annual_anchor + ANNUAL_ROWS
make_annual_data_table(ws_ch, _tbl_start)

# ── Quarterly spend ───────────────────────────────────────────────────────────
_R = _tbl_start + TBL_ROWS
sec_r(ws_ch, _R, 'Quarterly CFP Spend by Channel (TA vs. TR)', 20)
ws_ch.row_dimensions[_R].height = 16
make_spend_chart(None, ws_ch, f'A{_R+1}', width=22, height=QTRLY_H)

# ── Quarterly learners ────────────────────────────────────────────────────────
_R += QTRLY_ROWS + 2
sec_r(ws_ch, _R, 'Quarterly CFP Unique Learners by Channel', 20)
ws_ch.row_dimensions[_R].height = 16
make_learner_chart(None, ws_ch, f'A{_R+1}', width=22, height=QTRLY_H)

# ── Quarterly avg cost ────────────────────────────────────────────────────────
_R += QTRLY_ROWS + 2
sec_r(ws_ch, _R, 'Average CFP Spend per Learner (Quarterly)', 20)
ws_ch.row_dimensions[_R].height = 16
make_avg_chart(None, ws_ch, f'A{_R+1}', width=22, height=QTRLY_H)

# ── EMBEDDED CHARTS ON SUMMARY TAB ───────────────────────────────────────────
ws1.row_dimensions[r].height = 12; r += 1
sec_r(ws1, r, 'Trend Charts  (see CFP Charts tab for full annual view)', NCOLS); r += 1
chart_start_row = r

# Two quarterly charts side by side, then avg cost below — spaced by actual row spans
_SUM_H = 11  # cm
_SUM_ROWS = _chart_rows(_SUM_H)  # ~30 rows
make_spend_chart(None,   ws1, f'A{chart_start_row}',            width=20, height=_SUM_H)
make_learner_chart(None, ws1, f'G{chart_start_row}',            width=20, height=_SUM_H)
make_avg_chart(None,     ws1, f'A{chart_start_row + _SUM_ROWS}', width=20, height=_SUM_H)

# ── TABS 2–10: Per-Quarter CFP Expense Line Items ────────────────────────────
def normalize_line_items(period_label, p_dict):
    """
    Returns a list of row dicts with standard columns + Trigger Reason.
    Column mapping varies by period/source file structure.
    """
    df = p_dict['df']
    rows = []

    for _, row in df.iterrows():
        def g(col, alts=None):
            if col in df.columns and pd.notna(row[col]): return row[col]
            if alts:
                for a in alts:
                    if a in df.columns and pd.notna(row[a]): return row[a]
            return ''

        emp = g('Employee ID')
        fn  = g('First Name')
        ln  = g('Last Name')
        bg_val = g('Employment Division ID', ['Business Group', 'Work Facility'])
        trigger = g('_trigger')

        # Date
        if '_date' in df.columns and pd.notna(row.get('_date')):
            dt = row['_date']
        elif 'Tax Eligible on Date' in df.columns and pd.notna(row.get('Tax Eligible on Date')):
            dt = pd.to_datetime(row['Tax Eligible on Date'], errors='coerce')
        elif 'Delivered/Invoiced to EP On Date' in df.columns and pd.notna(row.get('Delivered/Invoiced to EP On Date')):
            dt = pd.to_datetime(row['Delivered/Invoiced to EP On Date'], errors='coerce')
        elif 'Spend Delivered to Employer on' in df.columns and pd.notna(row.get('Spend Delivered to Employer on')):
            dt = pd.to_datetime(row['Spend Delivered to Employer on'], errors='coerce')
        else:
            dt = None

        # Program Name
        prog = g('Program Name')

        # User Program Name
        uprog = g('User Provided Program Name', ['User Program Name'])

        # Spend
        spend = 0.0
        for sc in ['Total Spend', 'Payment Obligation Total', 'All (i.e. Total Payment Obligation)',
                   'Spend - All (i.e. Total Payment Obligation)', 'Spend']:
            if sc in df.columns and pd.notna(row.get(sc)):
                spend = float(row[sc]); break

        # Funding Type
        fund = g('_modality', ['Funding Type', 'Payment Modality', 'Spend Payment Modality'])

        # PE description / name fields (used as final fallback for display)
        pe_desc  = str(g('Professional Expenses - Description(s)')).strip()
        pe_names = str(g('Professional Expenses - Name(s)')).strip()
        pe_desc  = '' if pe_desc  in ('nan', 'None', '') else pe_desc
        pe_names = '' if pe_names in ('nan', 'None', '') else pe_names

        # Display program name: cascade through best available label
        # 1) Raw Program Name if it's meaningful
        # 2) User Provided Program Name
        # 3) PE Description (what the employee wrote in their expense description)
        GENERIC_NAMES = {'other', 'other program', 'finance', 'accounting', 'mathematics',
                         'math', 'nan', '', 'none'}
        prog_clean  = str(prog).strip()  if prog  else ''
        uprog_clean = str(uprog).strip() if uprog else ''
        uprog_clean = '' if uprog_clean in ('nan', 'None') else uprog_clean

        if prog_clean.lower() not in GENERIC_NAMES and prog_clean:
            prog_display = prog_clean           # meaningful catalog name wins
        elif uprog_clean:
            prog_display = uprog_clean          # user-provided next
        elif pe_desc:
            prog_display = pe_desc              # PE description as last resort
        else:
            prog_display = prog_clean           # fall back to raw (may be "Other")

        rows.append({
            'Employee ID': str(emp) if emp else '',
            'First Name':  str(fn)  if fn  else '',
            'Last Name':   str(ln)  if ln  else '',
            'Business Group': str(bg_val) if bg_val else '',
            'Date': dt.date() if pd.notna(dt) and dt is not None else '',
            'Program Name': prog_display,
            'User Program Name': uprog_clean,
            'Spend': spend,
            'Funding Type': str(fund) if fund else '',
            'Trigger Reason': str(trigger) if trigger else '',
        })
    return rows

LINE_HDRS = ['Employee ID','First Name','Last Name','Business Group','Date',
             'Program Name','User Program Name','Spend','Funding Type','Trigger Reason']
LINE_WIDTHS = [16, 13, 16, 35, 13, 32, 34, 14, 16, 42]

for period_label in period_order:
    p = periods[period_label]
    ws = wb.create_sheet(f'{period_label} CFP Items')
    rows = normalize_line_items(period_label, p)
    # Sort: Tuition Assistance first, then Reimbursement; within TA sort by Employee ID
    def sort_key(r):
        ft = str(r.get('Funding Type', '')).strip()
        order = 0 if 'tuition' in ft.lower() else 1
        return (order, str(r.get('Employee ID', '')))
    rows.sort(key=sort_key)
    total_spend = sum(r['Spend'] for r in rows)
    NCOLS_L = len(LINE_HDRS)

    title_r(ws, 1, f'CFP Expense Line Items — {period_label}', NCOLS_L)
    sub = ws.cell(2, 1, f'Total CFP rows: {len(rows)} | Total CFP Spend: ${total_spend:,.2f}')
    sub.font = Font(name='Arial', bold=True, size=9)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NCOLS_L)

    desc_text = (
        'CFP identification logic: keyword matches in Program Name, User Provided Program Name, '
        'Program Type, or PE Description fields. Providers: Dalton, Danko/Danco, Zahn, Guarantee to Pass. '
        'Course codes: FP511–FP517. Curriculum: Live Review, Retirement Planning, Estate Planning, '
        'Capstone Course, MSFP, Financial Planning, HS 328, CAP 539. '
        'Pass 2: blank-description PE rows included for confirmed CFP employees. '
        'Pass 2b: PE rows with "CERTIFICATION" in name field, for confirmed CFP employees. '
        'Exclusions: CRPC / ChFC rows unless a direct CFP signal is also present. '
        'Trigger Reason column shows which specific signal caused each row to be included.'
    )
    dc = ws.cell(3, 1, desc_text)
    dc.font = Font(name='Arial', size=9)
    dc.alignment = Alignment(wrap_text=True)
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=NCOLS_L)
    ws.row_dimensions[3].height = 42
    ws.row_dimensions[4].height = 6

    rr = 5
    for ci, h in enumerate(LINE_HDRS, 1):
        hdr(ws, rr, ci, h)
    ws.row_dimensions[rr].height = 28
    rr += 1

    for ri, row in enumerate(rows):
        bg = GREY if ri % 2 == 0 else None
        tc(ws, rr, 1, row['Employee ID'], bg=bg)
        tc(ws, rr, 2, row['First Name'],  bg=bg)
        tc(ws, rr, 3, row['Last Name'],   bg=bg)
        tc(ws, rr, 4, row['Business Group'], bg=bg)
        dt_val = row['Date']
        dc = ws.cell(rr, 5, dt_val if dt_val else '')
        if dt_val: dc.number_format = 'MM/DD/YYYY'
        dc.font = Font(name='Arial', size=9); dc.border = thin()
        if bg: dc.fill = fill_c(bg)
        tc(ws, rr, 6, row['Program Name'],      bg=bg)
        tc(ws, rr, 7, row['User Program Name'],  bg=bg)
        mc(ws, rr, 8, row['Spend'], bg=bg)
        tc(ws, rr, 9, row['Funding Type'],  bg=bg)
        # Trigger Reason — color-coded by type
        tr_val = row['Trigger Reason']
        tr_bg = bg
        if 'Pass 2' in tr_val:
            tr_bg = 'FFF2CC'  # light yellow for Pass 2
        elif 'Provider:' in tr_val:
            tr_bg = 'E2EFDA'  # light green for provider matches
        tc(ws, rr, 10, tr_val, bg=tr_bg)
        rr += 1

    # Total row
    tc(ws, rr, 1, 'Grand Total', bold=True, bg=LIGHT_BLUE)
    for ci in range(2, NCOLS_L):
        cell = ws.cell(rr, ci, ''); cell.border = thin(); cell.fill = fill_c(LIGHT_BLUE)
    mc(ws, rr, 8, total_spend, bg=LIGHT_BLUE)
    ws.cell(rr, NCOLS_L, '').border = thin(); ws.cell(rr, NCOLS_L).fill = fill_c(LIGHT_BLUE)
    acct_border(ws, rr, NCOLS_L)

    for ci, w in enumerate(LINE_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = 'A6'
    print(f"  Built: {period_label} CFP Items ({len(rows)} rows)")

# ── SAVE ─────────────────────────────────────────────────────────────────────
out = f'{WORKSPACE}/Fidelity CFP Trend Analysis.xlsx'
wb.save(out)
print(f"\nSaved: {out}")
