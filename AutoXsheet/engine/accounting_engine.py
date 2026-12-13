"""
AutoXsheet International Accounting (IFRS / GAAP + 43 Country Standards), Global Tax,
AR Aging, Multi-Jurisdiction Payroll & BEP Engine.
Deterministic pure-Python financial & business suite operating directly on WorkbookModel.
"""

from __future__ import annotations

import csv
import math
import re
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

from .formula_parser import idx_to_col
from .workbook_analyzer import WorkbookModel


# (code, name, acct_std, currency, symbol, decimals, tax_name, std_rate, red_rate, wht_name, wht_rate, social_name, social_rate, social_cap, payroll_tax_name, export_preset, sample_base)
_JURISDICTION_SPECS: List[Tuple[Any, ...]] = [
    ("INTL", "International Standard (IFRS Baseline)", "IFRS", "USD", "$", 2, "VAT / GST", 0.15, 0.05, "Withholding Tax (WHT)", 0.10, "Social Security", 0.08, 12000.0, "Income Tax", "IFRS Standard CSV", 10000.0),
    ("US", "United States", "US GAAP (ASC)", "USD", "$", 2, "Sales Tax", 0.0725, 0.04, "IRS WHT / 1099", 0.24, "FICA (SS + Med)", 0.0765, 14700.0, "Federal Withholding", "US GAAP / QuickBooks CSV", 10000.0),
    ("GB", "United Kingdom", "UK GAAP (FRS 102) / IFRS", "GBP", "£", 2, "UK VAT", 0.20, 0.05, "UK WHT", 0.20, "National Insurance", 0.08, 4189.0, "PAYE Income Tax", "Xero / UK VAT CSV", 10000.0),
    ("DE", "Germany", "HGB / IFRS", "EUR", "€", 2, "MwSt / USt", 0.19, 0.07, "Quellensteuer / WHT", 0.15, "Sozialversicherung", 0.20, 7550.0, "Lohnsteuer", "DATEV / IFRS CSV", 10000.0),
    ("FR", "France", "PCG / IFRS", "EUR", "€", 2, "TVA", 0.20, 0.10, "Retenue à la source", 0.15, "Cotisations Salariales", 0.21, 3864.0, "Prélèvement à la source", "FEC / PCG CSV", 10000.0),
    ("NL", "Netherlands", "Dutch GAAP (RJ) / IFRS", "EUR", "€", 2, "BTW", 0.21, 0.09, "Dividend / WHT", 0.15, "Volksverzekeringen", 0.14, 5970.0, "Loonbelasting", "Exact Online CSV", 10000.0),
    ("CH", "Switzerland", "Swiss GAAP FER / IFRS", "CHF", "CHF ", 2, "MWST / TVA", 0.081, 0.026, "Verrechnungssteuer", 0.35, "AHV / IV / EO", 0.064, 12350.0, "Quellensteuer", "Bexio / Swiss FER CSV", 10000.0),
    ("IT", "Italy", "OIC / IFRS", "EUR", "€", 2, "IVA", 0.22, 0.10, "Ritenuta d'acconto", 0.20, "INPS", 0.0919, 9960.0, "IRPEF", "OIC / Fattura CSV", 10000.0),
    ("ES", "Spain", "PGC / IFRS", "EUR", "€", 2, "IVA", 0.21, 0.10, "Retención IRPF", 0.15, "Seguridad Social", 0.0647, 4720.0, "IRPF", "A3 / PGC CSV", 10000.0),
    ("BE", "Belgium", "Belgian GAAP / IFRS", "EUR", "€", 2, "BTW / TVA", 0.21, 0.06, "Roerende Voorheffing", 0.30, "RSZ / ONSS", 0.1307, 6500.0, "Bedrijfsvoorheffing", "Belgian GAAP CSV", 10000.0),
    ("AT", "Austria", "UGB / IFRS", "EUR", "€", 2, "USt", 0.20, 0.10, "KESt / WHT", 0.275, "SV-Beiträge", 0.1812, 6060.0, "Lohnsteuer", "BMD / UGB CSV", 10000.0),
    ("SE", "Sweden", "K3 / IFRS", "SEK", "kr ", 2, "Moms", 0.25, 0.12, "Källskatt / WHT", 0.30, "Pensionsavgift", 0.07, 51200.0, "Kommunalskatt", "SIE / Fortnox CSV", 100000.0),
    ("NO", "Norway", "NGAAP / IFRS", "NOK", "kr ", 2, "MVA", 0.25, 0.15, "Kildeskatt / WHT", 0.25, "Trygdeavgift", 0.078, 80000.0, "Forskuddstrekk", "SAF-T / NGAAP CSV", 100000.0),
    ("DK", "Denmark", "ÅRL / IFRS", "DKK", "kr ", 2, "Moms", 0.25, 0.00, "Udbytteskat / WHT", 0.27, "AM-bidrag", 0.08, 0.0, "A-skat", "e-conomic / IFRS CSV", 70000.0),
    ("FI", "Finland", "FAS / IFRS", "EUR", "€", 2, "ALV", 0.255, 0.14, "Lähdevero / WHT", 0.20, "TyEL & TVR", 0.085, 0.0, "Ennakonpidätys", "Procountor / FAS CSV", 10000.0),
    ("IE", "Ireland", "FRS 102 / IFRS", "EUR", "€", 2, "Irish VAT", 0.23, 0.135, "PSWT / WHT", 0.20, "PRSI", 0.041, 0.0, "PAYE / USC", "Sage Ireland CSV", 10000.0),
    ("PL", "Poland", "UoR / IFRS", "PLN", "zł ", 2, "VAT (PTU)", 0.23, 0.08, "WHT (Podatek u źródła)", 0.19, "ZUS", 0.1371, 19500.0, "PIT", "JPK / UoR CSV", 40000.0),
    ("PT", "Portugal", "SNC / IFRS", "EUR", "€", 2, "IVA", 0.23, 0.13, "Retenção na Fonte", 0.25, "TSU", 0.11, 0.0, "IRS", "SAF-T PT CSV", 10000.0),
    ("CZ", "Czechia", "CAS / IFRS", "CZK", "Kč ", 2, "DPH", 0.21, 0.12, "Srážková daň", 0.15, "Sociální & Zdravotní", 0.116, 176000.0, "Daň z příjmu", "Pohoda / CAS CSV", 250000.0),
    ("TR", "Turkey", "TFRS / IFRS", "TRY", "₺", 2, "KDV", 0.20, 0.10, "Stopaj", 0.20, "SGK", 0.15, 150000.0, "Gelir Vergisi", "Luca / TFRS CSV", 300000.0),
    ("JP", "Japan", "J-GAAP / IFRS", "JPY", "¥", 0, "Consumption Tax (Shōhizei)", 0.10, 0.08, "Gensen Chōshū (WHT)", 0.1021, "Shakai Hoken", 0.145, 650000.0, "Shotokuzei", "Yayoi / J-GAAP CSV", 1500000.0),
    ("KR", "South Korea", "K-IFRS / K-GAAP", "KRW", "₩", 0, "VAT (부가가치세)", 0.10, 0.00, "WHT (원천징수)", 0.033, "4 Major Insurances", 0.094, 6170000.0, "Earned Income Tax", "Douzone / K-IFRS CSV", 10000000.0),
    ("CN", "China", "CAS (PRC GAAP) / IFRS", "CNY", "¥", 2, "VAT (增值税)", 0.13, 0.09, "WHT (预提所得税)", 0.10, "Social Ins. & Housing", 0.105, 35000.0, "IIT (个人所得税)", "Kingdee / CAS CSV", 70000.0),
    ("HK", "Hong Kong", "HKFRS / IFRS", "HKD", "HK$", 2, "GST / VAT (Zero)", 0.00, 0.00, "WHT (Royalty/Non-Res.)", 0.0495, "MPF Employee", 0.05, 30000.0, "Salaries Tax", "HKFRS Standard CSV", 80000.0),
    ("TW", "Taiwan", "TIFRS", "TWD", "NT$", 0, "VAT / Business Tax", 0.05, 0.00, "WHT", 0.10, "Labor & NHI", 0.045, 45800.0, "Income Tax", "TIFRS Ledger CSV", 300000.0),
    ("SG", "Singapore", "SFRS(I) / IFRS", "SGD", "S$", 2, "GST", 0.09, 0.00, "IRAS WHT", 0.15, "CPF (Employee)", 0.20, 6800.0, "IRAS Income Tax", "IRAS / SFRS(I) CSV", 10000.0),
    ("ID", "Indonesia (Optional - SAK)", "SAK (PSAK / SAK EP)", "IDR", "Rp ", 0, "PPN", 0.11, 0.12, "PPh 23", 0.02, "BPJS (Kes + TK)", 0.04, 12000000.0, "PPh 21 TER", "Accurate / Coretax CSV", 50000000.0),
    ("MY", "Malaysia", "MFRS / MPERS", "MYR", "RM ", 2, "SST / Service Tax", 0.08, 0.06, "WHT", 0.10, "EPF + SOCSO + EIS", 0.117, 0.0, "PCB / MTD Tax", "SQL Acc / MFRS CSV", 40000.0),
    ("TH", "Thailand", "TFRS", "THB", "฿", 2, "VAT", 0.07, 0.00, "WHT (3%)", 0.03, "Social Security (SSF)", 0.05, 15000.0, "PND 1", "Peak / TFRS CSV", 300000.0),
    ("VN", "Vietnam", "VAS / IFRS", "VND", "₫", 0, "VAT (GTGT)", 0.10, 0.08, "FCT / WHT", 0.05, "BHXH / BHYT / BHTN", 0.105, 46800000.0, "PIT (TNCN)", "MISA / VAS CSV", 200000000.0),
    ("PH", "Philippines", "PFRS", "PHP", "₱", 2, "VAT", 0.12, 0.00, "EWT", 0.02, "SSS + PhilHealth + Pag-IBIG", 0.065, 30000.0, "BIR Withholding", "BIR / PFRS CSV", 500000.0),
    ("IN", "India", "Ind AS / IFRS", "INR", "₹", 2, "GST (CGST+SGST/IGST)", 0.18, 0.12, "TDS (Sec 194J)", 0.10, "EPF + ESI", 0.12, 15000.0, "Income Tax (TDS)", "Tally / Ind AS CSV", 800000.0),
    ("AU", "Australia", "AASB / IFRS", "AUD", "A$", 2, "GST", 0.10, 0.00, "PAYG No-ABN / WHT", 0.10, "Medicare Levy", 0.02, 0.0, "PAYG Withholding", "Xero / MYOB AU CSV", 15000.0),
    ("NZ", "New Zealand", "NZ IFRS", "NZD", "NZ$", 2, "GST", 0.15, 0.00, "NRWT / WHT", 0.15, "KiwiSaver + ACC", 0.046, 0.0, "PAYE", "Xero NZ CSV", 15000.0),
    ("CA", "Canada", "IFRS / ASPE", "CAD", "C$", 2, "HST / GST", 0.13, 0.05, "Non-Res WHT", 0.15, "CPP + EI", 0.076, 5700.0, "CRA Tax Deduction", "QuickBooks CA CSV", 12000.0),
    ("BR", "Brazil", "CPC / IFRS", "BRL", "R$ ", 2, "ICMS / IBS Est.", 0.17, 0.07, "IRRF / ISS", 0.05, "INSS", 0.11, 7786.0, "IRPF", "SPED / CPC CSV", 50000.0),
    ("MX", "Mexico", "NIF / IFRS", "MXN", "MX$", 2, "IVA", 0.16, 0.08, "ISR Retención", 0.10, "IMSS", 0.025, 0.0, "ISR", "CONTPAQi / CFDI CSV", 180000.0),
    ("AR", "Argentina", "NCPA / IFRS", "ARS", "AR$", 2, "IVA", 0.21, 0.105, "Retención Ganancias", 0.06, "Jubilación + OS", 0.17, 0.0, "Impuesto Ganancias", "AFIP / IFRS CSV", 5000000.0),
    ("CL", "Chile", "IFRS (Chile)", "CLP", "CL$", 0, "IVA", 0.19, 0.00, "Retención Honorarios", 0.1375, "AFP + Salud", 0.17, 2500000.0, "Impuesto Único", "SII / IFRS CSV", 8000000.0),
    ("AE", "United Arab Emirates", "IFRS", "AED", "AED ", 2, "UAE VAT", 0.05, 0.00, "WHT (0%)", 0.00, "GPSSA (Nationals)", 0.05, 50000.0, "Personal Tax (0%)", "FTA / IFRS CSV", 35000.0),
    ("SA", "Saudi Arabia", "SOCPA / IFRS", "SAR", "SAR ", 2, "ZATCA VAT", 0.15, 0.00, "ZATCA WHT", 0.05, "GOSI", 0.0975, 45000.0, "Income Tax (0%)", "ZATCA / SOCPA CSV", 35000.0),
    ("QA", "Qatar", "IFRS", "QAR", "QAR ", 2, "Excise / VAT (0%)", 0.00, 0.00, "GTA WHT", 0.05, "GRSIA (Nationals)", 0.07, 0.0, "Personal Tax (0%)", "GTA / IFRS CSV", 35000.0),
    ("ZA", "South Africa", "IFRS", "ZAR", "R ", 2, "SA VAT", 0.15, 0.00, "SARS WHT", 0.15, "UIF", 0.01, 17712.0, "PAYE", "Sage Pastel / IFRS CSV", 180000.0),
    ("NG", "Nigeria", "IFRS (FRCN)", "NGN", "₦", 2, "FIRS VAT", 0.075, 0.00, "WHT", 0.05, "Pension + NHF", 0.105, 0.0, "PAYE (PITA)", "FIRS / IFRS CSV", 1000000.0),
]


def _build_country_standards() -> Dict[str, Dict[str, Any]]:
    out: Dict[str, Dict[str, Any]] = {}
    for (
        code, name, acct_std, currency, symbol, decimals, tax_name,
        std_rate, red_rate, wht_name, wht_rate, social_name, social_rate,
        social_cap, payroll_tax_name, export_preset, sample_base
    ) in _JURISDICTION_SPECS:
        if code == "ID":
            schemes = [
                ("PPN 11% (Standard)", "std", 0.11),
                ("PPN 12% DPP Nilai Lain (11% eff.)", "reduced", 0.11),
                ("PPN 12% Full (Luxury)", "luxury", 0.12),
                ("Zero-Rated / Exempt (0%)", "zero", 0.00),
            ]
        else:
            schemes = [(f"{tax_name} Standard ({std_rate * 100:g}%)", "std", std_rate)]
            if red_rate > 0 and red_rate != std_rate:
                schemes.append((f"{tax_name} Reduced ({red_rate * 100:g}%)", "reduced", red_rate))
            schemes.append((f"Zero-Rated / Exempt (0%)", "zero", 0.00))

        out[code] = {
            "code": code,
            "name": name,
            "accounting_std": acct_std,
            "currency": currency,
            "symbol": symbol,
            "decimals": decimals,
            "tax_name": tax_name,
            "std_rate": std_rate,
            "tax_schemes": schemes,
            "wht_name": wht_name,
            "wht_rate": wht_rate,
            "social_name": social_name,
            "social_rate": social_rate,
            "social_cap": social_cap,
            "payroll_tax_name": payroll_tax_name,
            "export_preset": export_preset,
            "sample_base": sample_base,
        }
    return out


COUNTRY_STANDARDS: Dict[str, Dict[str, Any]] = _build_country_standards()


def list_accounting_standards(include_intl: bool = True) -> List[Dict[str, Any]]:
    """Return ordered list of IFRS baseline + 43 country standards."""
    items = list(COUNTRY_STANDARDS.values())
    if not include_intl:
        items = [x for x in items if x["code"] != "INTL"]
    return items


def get_country_standard(country_code: Optional[str] = None) -> Dict[str, Any]:
    key = str(country_code or "INTL").strip().upper()
    return COUNTRY_STANDARDS.get(key, COUNTRY_STANDARDS["INTL"])


def format_money(val: float, country_code: Optional[str] = None) -> str:
    cfg = get_country_standard(country_code)
    dec = int(cfg["decimals"])
    sym = str(cfg["symbol"])
    if dec == 0:
        return f"{sym}{round(val):,}"
    return f"{sym}{val:,.{dec}f}"


def _num(val: Any) -> float:
    if isinstance(val, bool) or val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    raw = re.sub(r"[^\d.,\-]", "", str(val).strip())
    if not raw or raw in ("-", ".", ","):
        return 0.0
    if "," in raw and "." in raw:
        s = raw.replace(".", "").replace(",", ".") if raw.rfind(",") > raw.rfind(".") else raw.replace(",", "")
    elif "," in raw:
        parts = raw.split(",")
        s = raw.replace(",", ".") if len(parts) == 2 and len(parts[1]) in (1, 2) else raw.replace(",", "")
    else:
        s = raw
    try:
        return float(s)
    except ValueError:
        return 0.0


def _cell_val(model: WorkbookModel, sheet: str, r: int, c: int) -> Any:
    ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
    if not ci:
        return None
    return ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw


def _find_col(model: WorkbookModel, sheet: str, aliases: Tuple[str, ...], fallback: int) -> int:
    _, max_c = model.sheet_dims.get(sheet, (1, 1))
    headers = [
        (c, str(model.col_headers.get((sheet, c)) or _cell_val(model, sheet, 1, c) or "").strip().lower())
        for c in range(1, max_c + 1)
    ]
    for a in aliases:
        for c, hdr in headers:
            if a in hdr:
                return c
    return fallback


def validate_journal_sheet(model: WorkbookModel, sheet: str) -> List[Dict[str, Any]]:
    """Group journal lines by voucher (No Bukti) and return unbalanced vouchers."""
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    c_bukti = _find_col(model, sheet, ("no bukti", "bukti", "voucher", "no_bukti", "ref"), 2)
    c_deb = _find_col(model, sheet, ("debit", "debet"), 6)
    c_kred = _find_col(model, sheet, ("kredit", "credit"), 7)

    by_voucher: Dict[str, Dict[str, Any]] = {}
    for r in range(2, max_r + 1):
        no = str(_cell_val(model, sheet, r, c_bukti) or "").strip()
        if not no:
            continue
        ent = by_voucher.setdefault(no, {"no_bukti": no, "debit": 0.0, "kredit": 0.0, "rows": []})
        ent["debit"] += _num(_cell_val(model, sheet, r, c_deb))
        ent["kredit"] += _num(_cell_val(model, sheet, r, c_kred))
        ent["rows"].append(r)

    issues: List[Dict[str, Any]] = []
    for ent in by_voucher.values():
        diff = round(ent["debit"] - ent["kredit"], 2)
        if abs(diff) > 0.01:
            ent["diff"] = diff
            issues.append(ent)
    return issues


def auto_balance_journal_voucher(model: WorkbookModel, sheet: str, no_bukti: str) -> bool:
    """Adjust the last line of an unbalanced voucher so total Debit equals total Kredit."""
    issues = [x for x in validate_journal_sheet(model, sheet) if x["no_bukti"] == no_bukti]
    if not issues:
        return False
    ent = issues[0]
    last_row = ent["rows"][-1]
    diff = float(ent["diff"])
    c_deb = _find_col(model, sheet, ("debit", "debet"), 6)
    c_kred = _find_col(model, sheet, ("kredit", "credit"), 7)
    if diff > 0:
        cur_k = _num(_cell_val(model, sheet, last_row, c_kred))
        model.set_cell(sheet, f"{idx_to_col(c_kred)}{last_row}", round(cur_k + diff, 2))
    else:
        cur_d = _num(_cell_val(model, sheet, last_row, c_deb))
        model.set_cell(sheet, f"{idx_to_col(c_deb)}{last_row}", round(cur_d + abs(diff), 2))
    model.recalculate()
    return True


def compute_financial_statements(model: WorkbookModel, sheet: str) -> Dict[str, Any]:
    """Compute Trial Balance, Income Statement, and Balance Sheet from a Journal sheet."""
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    c_kode = _find_col(model, sheet, ("kode akun", "kode", "accountno", "acc"), 3)
    c_nama = _find_col(model, sheet, ("nama akun", "akun", "account"), 4)
    c_tipe = _find_col(model, sheet, ("tipe", "type", "kategori"), 5)
    c_deb = _find_col(model, sheet, ("debit", "debet"), 6)
    c_kred = _find_col(model, sheet, ("kredit", "credit"), 7)

    accounts: Dict[str, Dict[str, Any]] = {}
    for r in range(2, max_r + 1):
        kode = str(_cell_val(model, sheet, r, c_kode) or "").strip()
        nama = str(_cell_val(model, sheet, r, c_nama) or "").strip()
        tipe = str(_cell_val(model, sheet, r, c_tipe) or "").strip()
        if not kode and not nama:
            continue
        key = kode or nama
        row = accounts.setdefault(key, {"kode": kode, "nama": nama or kode, "tipe": tipe, "debit": 0.0, "kredit": 0.0})
        row["debit"] += _num(_cell_val(model, sheet, r, c_deb))
        row["kredit"] += _num(_cell_val(model, sheet, r, c_kred))

    trial_balance = sorted(accounts.values(), key=lambda x: x["kode"])
    totals = {"debit": 0.0, "kredit": 0.0, "pendapatan": 0.0, "beban": 0.0, "aset": 0.0, "kewajiban": 0.0, "ekuitas": 0.0}
    for acc in trial_balance:
        totals["debit"] += acc["debit"]
        totals["kredit"] += acc["kredit"]
        tp = acc["tipe"].lower()
        is_normal_debit = any(k in tp for k in ("aset", "asset", "kas", "beban", "expense", "biaya"))
        saldo = (acc["debit"] - acc["kredit"]) if is_normal_debit else (acc["kredit"] - acc["debit"])
        if "pendapatan" in tp or "revenue" in tp or "income" in tp:
            totals["pendapatan"] += saldo
        elif "beban" in tp or "expense" in tp or "biaya" in tp:
            totals["beban"] += saldo
        elif "aset" in tp or "asset" in tp:
            totals["aset"] += saldo
        elif "kewajiban" in tp or "utang" in tp or "liab" in tp:
            totals["kewajiban"] += saldo
        elif "ekuitas" in tp or "modal" in tp or "equity" in tp:
            totals["ekuitas"] += saldo

    net_income = totals["pendapatan"] - totals["beban"]
    total_pasiva = totals["kewajiban"] + totals["ekuitas"] + net_income
    return {
        "trial_balance": trial_balance,
        "total_debit": totals["debit"],
        "total_kredit": totals["kredit"],
        "pendapatan": totals["pendapatan"],
        "beban": totals["beban"],
        "laba_bersih": net_income,
        "aset": totals["aset"],
        "kewajiban": totals["kewajiban"],
        "ekuitas": totals["ekuitas"],
        "total_pasiva": total_pasiva,
        "balanced": abs(totals["aset"] - total_pasiva) < 0.01,
    }


def _parse_date(val: Any) -> Optional[date]:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val or "").strip()[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def compute_ar_aging(model: WorkbookModel, sheet: str, ref_date: Optional[date] = None) -> Dict[str, Any]:
    """Compute Accounts Receivable aging schedule from an invoice sheet."""
    cutoff = ref_date or date.today()
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    c_inv = _find_col(model, sheet, ("invoice", "no inv", "faktur", "no bukti"), 1)
    c_cust = _find_col(model, sheet, ("pelanggan", "customer", "klien", "nama"), 2)
    c_due = _find_col(model, sheet, ("jatuh tempo", "due"), 4)
    c_nom = _find_col(model, sheet, ("nominal", "jumlah", "amount", "total"), 5)
    c_stat = _find_col(model, sheet, ("status", "ket"), 6)

    buckets: Dict[str, float] = {
        "Belum Jatuh Tempo": 0.0,
        "1-30 Hari": 0.0,
        "31-60 Hari": 0.0,
        "61-90 Hari": 0.0,
        ">90 Hari": 0.0,
    }
    rows: List[Dict[str, Any]] = []
    for r in range(2, max_r + 1):
        inv = str(_cell_val(model, sheet, r, c_inv) or "").strip()
        if not inv:
            continue
        status = str(_cell_val(model, sheet, r, c_stat) or "").strip().lower()
        if status == "lunas" or status == "paid":
            continue
        due = _parse_date(_cell_val(model, sheet, r, c_due))
        days = (cutoff - due).days if due else 0
        nom = _num(_cell_val(model, sheet, r, c_nom))
        if days > 90:
            b = ">90 Hari"
        elif days > 60:
            b = "61-90 Hari"
        elif days > 30:
            b = "31-60 Hari"
        elif days > 0:
            b = "1-30 Hari"
        else:
            b = "Belum Jatuh Tempo"
        buckets[b] += nom
        rows.append({
            "invoice": inv,
            "pelanggan": str(_cell_val(model, sheet, r, c_cust) or ""),
            "days": max(0, days),
            "bucket": b,
            "nominal": nom,
        })
    return {"cutoff": cutoff.isoformat(), "buckets": buckets, "total_ar": sum(buckets.values()), "rows": rows}


def compute_standard_tax(
    base_amount: float,
    country_code: Optional[str] = "INTL",
    scheme_key: str = "std",
    apply_wht: bool = False,
) -> Dict[str, Any]:
    """Compute indirect tax (VAT/GST/Sales Tax) & optional withholding tax for International or any of 43 countries."""
    cfg = get_country_standard(country_code)
    rate_map = {k: r for _lbl, k, r in cfg["tax_schemes"]}
    # Support legacy RI keys cleanly
    legacy_alias = {"11": "std", "12_lain": "reduced", "12_mewah": "luxury"}
    norm_key = legacy_alias.get(scheme_key, scheme_key)
    tax_rate = float(rate_map.get(norm_key, cfg["std_rate"]))
    wht_rate = float(cfg["wht_rate"]) if apply_wht else 0.0
    dec = int(cfg["decimals"])
    tax_amt = round(base_amount * tax_rate, dec if dec > 0 else 2)
    wht_amt = round(base_amount * wht_rate, dec if dec > 0 else 2)
    return {
        "country": cfg["code"],
        "currency": cfg["currency"],
        "tax_name": cfg["tax_name"],
        "tax_rate": tax_rate,
        "wht_name": cfg["wht_name"],
        "wht_rate": float(cfg["wht_rate"]),
        "base": base_amount,
        "tax": tax_amt,
        "wht": wht_amt,
        "total_net": base_amount + tax_amt - wht_amt,
    }


def compute_indonesian_tax(dpp: float, scheme: str = "11", with_pph23: bool = True) -> Dict[str, float]:
    """Optional Indonesia (RI) preset wrapper: PPN (11% / 12% DPP Nilai Lain / 12% Luxury) & PPh 23 (2%)."""
    res = compute_standard_tax(dpp, country_code="ID", scheme_key=scheme, apply_wht=with_pph23)
    return {"dpp": dpp, "ppn": res["tax"], "pph23": res["wht"], "total_net": res["total_net"]}


def export_journal_csv(model: WorkbookModel, sheet: str, out_path: str, country_code: Optional[str] = "INTL") -> int:
    """Export journal sheet to IFRS/GAAP standard CSV (or country ERP format such as Accurate CSV for ID)."""
    cfg = get_country_standard(country_code)
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    c_tgl = _find_col(model, sheet, ("tanggal", "date"), 1)
    c_no = _find_col(model, sheet, ("no bukti", "bukti", "voucher"), 2)
    c_acc = _find_col(model, sheet, ("kode akun", "kode", "accountno"), 3)
    c_nm = _find_col(model, sheet, ("nama akun", "account name", "akun"), 4)
    c_deb = _find_col(model, sheet, ("debit", "debet"), 6)
    c_kred = _find_col(model, sheet, ("kredit", "credit"), 7)
    c_ket = _find_col(model, sheet, ("keterangan", "desc", "memo"), 8)

    use_id_preset = (cfg["code"] == "ID")
    count = 0
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if use_id_preset:
            w.writerow(["TRANSACTIONDATE", "TRANSACTIONNO", "ACCOUNTNO", "DEBIT", "CREDIT", "DESCRIPTION"])
        else:
            w.writerow(["DATE", "VOUCHER_NO", "ACCOUNT_CODE", "ACCOUNT_NAME", "DEBIT", "CREDIT", "CURRENCY", "STANDARD", "DESCRIPTION"])
        for r in range(2, max_r + 1):
            tgl = _cell_val(model, sheet, r, c_tgl)
            no = _cell_val(model, sheet, r, c_no)
            if not tgl and not no:
                continue
            if use_id_preset:
                w.writerow([
                    tgl or "",
                    no or "",
                    _cell_val(model, sheet, r, c_acc) or "",
                    _num(_cell_val(model, sheet, r, c_deb)),
                    _num(_cell_val(model, sheet, r, c_kred)),
                    _cell_val(model, sheet, r, c_ket) or "",
                ])
            else:
                w.writerow([
                    tgl or "",
                    no or "",
                    _cell_val(model, sheet, r, c_acc) or "",
                    _cell_val(model, sheet, r, c_nm) or "",
                    _num(_cell_val(model, sheet, r, c_deb)),
                    _num(_cell_val(model, sheet, r, c_kred)),
                    cfg["currency"],
                    cfg["accounting_std"],
                    _cell_val(model, sheet, r, c_ket) or "",
                ])
            count += 1
    return count


def compute_standard_payroll(model: WorkbookModel, sheet: str, country_code: Optional[str] = "INTL") -> List[Dict[str, Any]]:
    """Compute Payroll social contributions, progressive income tax & Net Pay for International or any of 43 countries."""
    cfg = get_country_standard(country_code)
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    c_nik = _find_col(model, sheet, ("nik", "emp_id", "id"), 1)
    c_nama = _find_col(model, sheet, ("nama", "name", "employee"), 2)
    c_jab = _find_col(model, sheet, ("jabatan", "role", "title"), 3)
    c_gp = _find_col(model, sheet, ("gaji_pokok", "gaji pokok", "base salary", "gaji", "salary"), 4)
    c_tj = _find_col(model, sheet, ("tunjangan", "allowance", "bonus"), 5)
    c_lem = _find_col(model, sheet, ("lembur", "ot", "overtime"), 6)
    c_ptkp = _find_col(model, sheet, ("ptkp", "tax_status", "filing", "status"), 7)

    social_rate = float(cfg["social_rate"])
    social_cap = float(cfg["social_cap"])
    is_zero_tax_country = cfg["code"] in ("AE", "SA", "QA")
    dec = int(cfg["decimals"])

    out: List[Dict[str, Any]] = []
    for r in range(2, max_r + 1):
        nama = str(_cell_val(model, sheet, r, c_nama) or "").strip()
        if not nama:
            continue
        gp = _num(_cell_val(model, sheet, r, c_gp))
        tj = _num(_cell_val(model, sheet, r, c_tj))
        lem_hrs = _num(_cell_val(model, sheet, r, c_lem))
        lem_pay = lem_hrs * round(gp / 173.0, dec) if gp > 0 else 0.0
        gross = gp + tj + lem_pay

        if cfg["code"] == "ID":
            bpjs_kes = min(gross, 12_000_000.0) * 0.01
            bpjs_tk = gross * 0.03
            social_amt = round(bpjs_kes + bpjs_tk)
            tax_rate = 0.09 if gross > 18_000_000 else (0.05 if gross > 12_000_000 else (0.02 if gross > 8_000_000 else 0.005))
            income_tax = round(gross * tax_rate)
        else:
            capped_base = min(gross, social_cap) if social_cap > 0 else gross
            social_amt = round(capped_base * social_rate, dec)
            if is_zero_tax_country:
                income_tax = 0.0 if dec > 0 else 0
            else:
                ref = float(cfg["sample_base"] or 10000.0)
                ratio = gross / ref if ref > 0 else 0.0
                eff_rate = 0.22 if ratio > 1.8 else (0.14 if ratio > 1.0 else (0.08 if ratio > 0.5 else 0.03))
                income_tax = round(gross * eff_rate, dec)

        net_pay = round(gross - social_amt - income_tax, dec)
        out.append({
            "nik": str(_cell_val(model, sheet, r, c_nik) or ""),
            "nama": nama,
            "jabatan": str(_cell_val(model, sheet, r, c_jab) or ""),
            "ptkp": str(_cell_val(model, sheet, r, c_ptkp) or ("TK/0" if cfg["code"] == "ID" else "Standard")),
            "bruto": round(gross, dec),
            "bpjs": social_amt,
            "pph21": income_tax,
            "thp": net_pay,
        })
    return out


def compute_payroll_ter(model: WorkbookModel, sheet: str) -> List[Dict[str, Any]]:
    """Optional Indonesia PPh 21 TER payroll wrapper (preserves API compatibility)."""
    return compute_standard_payroll(model, sheet, country_code="ID")


def compute_bep(fixed_cost: float, variable_cost: float, price: float) -> Dict[str, float]:
    """Compute Break-Even Point (units & revenue) and Contribution Margin."""
    cm = price - variable_cost
    if cm <= 0 or price <= 0:
        return {"cm": cm, "margin_pct": 0.0, "bep_units": 0.0, "bep_revenue": 0.0}
    margin_pct = (cm / price) * 100.0
    units = float(math.ceil(max(0.0, fixed_cost) / cm))
    return {"cm": cm, "margin_pct": margin_pct, "bep_units": units, "bep_revenue": units * price}


def create_enterprise_sample_workbook() -> WorkbookModel:
    """Create a multi-sheet Enterprise workbook (Jurnal_Umum, Piutang_AR, Payroll_Karyawan)."""
    wb = WorkbookModel.create_blank()
    wb.file_path = "Enterprise_Accounting_Suite.xlsx"
    wb.rename_sheet("Sheet1", "Jurnal_Umum")
    j_rows = [
        ["Tanggal", "No Bukti", "Kode Akun", "Nama Akun", "Tipe", "Debit", "Kredit", "Keterangan"],
        ["2026-11-01", "JU-001", "1101", "Kas & Bank", "Aset", 250000000, 0, "Setoran Modal Awal"],
        ["2026-11-01", "JU-001", "3101", "Modal Disetor", "Ekuitas", 0, 250000000, "Setoran Modal Awal"],
        ["2026-11-04", "JU-002", "1201", "Peralatan Kantor", "Aset", 45000000, 0, "Beli Laptop & Server"],
        ["2026-11-04", "JU-002", "1101", "Kas & Bank", "Aset", 0, 45000000, "Beli Laptop & Server"],
        ["2026-11-08", "JU-003", "1101", "Kas & Bank", "Aset", 85000000, 0, "Penjualan Lisensi Software"],
        ["2026-11-08", "JU-003", "4101", "Pendapatan Usaha", "Pendapatan", 0, 85000000, "Penjualan Lisensi Software"],
        ["2026-11-12", "JU-004", "1102", "Piutang Usaha", "Aset", 60000000, 0, "Penjualan Kredit PT Sinar"],
        ["2026-11-12", "JU-004", "4101", "Pendapatan Usaha", "Pendapatan", 0, 60000000, "Penjualan Kredit PT Sinar"],
        ["2026-11-18", "JU-005", "5101", "Beban Gaji", "Beban", 38000000, 0, "Gaji Karyawan Nov 2026"],
        ["2026-11-18", "JU-005", "1101", "Kas & Bank", "Aset", 0, 38000000, "Gaji Karyawan Nov 2026"],
        ["2026-11-22", "JU-006", "5102", "Beban Sewa & Listrik", "Beban", 12000000, 0, "Sewa Kantor & Utilitas"],
        ["2026-11-22", "JU-006", "2101", "Utang Usaha", "Kewajiban", 0, 12000000, "Sewa Belum Dibayar"],
        ["2026-11-28", "JU-007", "5103", "Beban Pemasaran", "Beban", 9500000, 0, "Iklan Digital (Tidak Balance)"],
        ["2026-11-28", "JU-007", "1101", "Kas & Bank", "Aset", 0, 8000000, "Selisih 1.5 Juta untuk Uji"],
    ]
    ar_rows = [
        ["No Invoice", "Pelanggan", "Tanggal Invoice", "Jatuh Tempo", "Nominal", "Status"],
        ["INV-2601", "PT Sinar Abadi", "2026-08-10", "2026-08-25", 42000000, "Belum Lunas"],
        ["INV-2602", "CV Maju Jaya", "2026-09-15", "2026-09-30", 18500000, "Belum Lunas"],
        ["INV-2603", "PT Nusantara Tech", "2026-10-12", "2026-10-27", 31000000, "Belum Lunas"],
        ["INV-2604", "UD Karya Mandiri", "2026-11-05", "2026-11-20", 14750000, "Belum Lunas"],
        ["INV-2605", "PT Global Solusi", "2026-11-18", "2026-12-03", 27500000, "Belum Lunas"],
        ["INV-2606", "CV Bintang Timur", "2026-11-28", "2026-12-20", 19200000, "Belum Lunas"],
        ["INV-2607", "PT Prima Logistik", "2026-12-01", "2026-12-28", 55000000, "Belum Lunas"],
        ["INV-2608", "PT Mega Retail", "2026-10-01", "2026-10-15", 22000000, "Lunas"],
    ]
    pay_rows = [
        ["NIK", "Nama", "Jabatan", "Gaji_Pokok", "Tunjangan", "Lembur_Jam", "Status_PTKP"],
        ["EMP-01", "Budi Santoso", "Finance Manager", 16000000, 4500000, 4, "K/2"],
        ["EMP-02", "Siti Rahma", "Senior Accountant", 10500000, 2500000, 8, "K/1"],
        ["EMP-03", "Andi Pratama", "Data Analyst", 9500000, 2000000, 6, "TK/0"],
        ["EMP-04", "Dewi Lestari", "HR & Payroll", 8000000, 1500000, 5, "K/0"],
        ["EMP-05", "Rizky Hidayat", "Sales Executive", 7000000, 3000000, 10, "TK/0"],
    ]
    for sh_name, rows in (("Jurnal_Umum", j_rows), ("Piutang_AR", ar_rows), ("Payroll_Karyawan", pay_rows)):
        if sh_name not in wb.sheets:
            wb.add_sheet(sh_name)
        for r_idx, row in enumerate(rows, 1):
            for c_idx, val in enumerate(row, 1):
                wb.set_cell(sh_name, f"{idx_to_col(c_idx)}{r_idx}", val)
                if r_idx == 1:
                    wb.set_cell_style(sh_name, f"{idx_to_col(c_idx)}1", bold=True, bg_color="#107C41", fg_color="#FFFFFF", h_align="center")
                elif isinstance(val, (int, float)) and val >= 1000:
                    wb.set_cell_style(sh_name, f"{idx_to_col(c_idx)}{r_idx}", number_format="#,##0")
    wb.recalculate()
    return wb
