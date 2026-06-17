"""
中国建设银行(CCB) PDF 银行流水解析器 - 稳定版
"""

import re
from pdfminer.high_level import extract_text

OUR_BANK = "中国建设银行"
OUR_ACCOUNT = "12001679100052501360"


def _amt(s):
    s = s.replace(",", "").replace("\n", "").strip()
    try: return float(s) if s else 0.0
    except ValueError: return 0.0


def _norm(s):
    return s.replace("\n", "").replace(" ", "").strip()


def parse_ccb_pdf(pdf_path):
    text = extract_text(pdf_path)

    our_company = "天津临港产业园发展有限公司"

    raw = [l.strip() for l in text.split("\n")]

    # Tokenization
    tokens = []
    i = 0
    while i < len(raw):
        l = raw[i]
        if not l: i += 1; continue
        if any(kw in l for kw in ["温馨提示","打印日期","本次查询","账户明细信息",
            "中国建设银行","本方户名","账户明细编号","企业流水号",
            "凭证种类","凭证号","交易介质编号"]):
            i += 1; continue
        if i + 2 < len(raw):
            if l == "12001679" and raw[i+1] == "10005250" and raw[i+2] == "1360":
                i += 3; continue
        if re.match(r'^\d{8}$', l) and i+1 < len(raw) and re.match(r'^\d{2}:\d{2}:\d{2}$', raw[i+1]):
            tokens.append(("dt", "%s-%s-%s" % (l[:4], l[4:6], l[6:8])))
            i += 2; continue
        if re.match(r'^[\d,]+\.?\d*$', l):
            result = l; c = 1
            while i+c < len(raw) and re.match(r'^[\d,.]+$', raw[i+c]):
                result += raw[i+c]; c += 1
            tokens.append(("amt", _amt(result)))
            i += c; continue
        if re.match(r'^\d+$', l) and len(l) <= 4: i += 1; continue
        if re.match(r'^[\u4e00-\u9fff（）\(\)\u3001\u3002\u2014]+$', l):
            result = l; c = 1
            while i+c < len(raw) and re.match(r'^[\u4e00-\u9fff（）\(\)\u3001\u3002\u2014]+$', raw[i+c]):
                result += raw[i+c]; c += 1
            tokens.append(("cn", result))
            i += c; continue
        tokens.append(("txt", l))
        i += 1

    # Extract transactions and counterparty info
    transactions = []
    cp_names = []
    cp_banks = []

    for typ, val in tokens:
        if typ == "dt":
            transactions.append({
                "date": val, "amounts": [], "remark": "",
                "cp_name": "", "cp_bank": "", "serno": "",
            })
        elif typ == "amt":
            if transactions:
                transactions[-1]["amounts"].append(val)
        elif typ == "cn":
            vn = _norm(val)
            if "人民币" in vn: pass
            elif "银行" in vn or "分行" in vn or "支行" in vn or "信用社" in vn:
                cp_banks.append(vn)
            elif "有限" in vn or "公司" in vn:
                if vn != our_company:
                    cp_names.append(vn)
            else:
                if transactions:
                    transactions[-1]["remark"] += vn
        elif typ == "txt":
            vn = _norm(val)
            if re.match(r'^\d{15,25}$', vn) and not vn.startswith("12001679"):
                pass
            else:
                if transactions:
                    transactions[-1]["remark"] += vn

    # Assign amounts by position
    for txn in transactions:
        a = txn["amounts"]
        txn["debit"] = a[0] if len(a) >= 1 else 0.0
        txn["credit"] = a[1] if len(a) >= 2 else 0.0
        txn["balance"] = a[2] if len(a) >= 3 else 0.0
        del txn["amounts"]

    # Determine payment type and fee status
    for txn in transactions:
        d, c = txn["debit"], txn["credit"]
        remark = txn["remark"]
        
        # Fee detection: debit only, small amount
        if d > 0 and c == 0:
            # Check if it's a fee (银行手续费)
            if d < 1000 or "手续费" in remark:
                txn["payment_type"] = "手续费"
            elif "缴税" in remark or "教育" in remark or "城市维护" in remark or "房产税" in remark:
                txn["payment_type"] = "缴税"
            else:
                txn["payment_type"] = "电子转账"
        elif c > 0:
            if "电子汇入" in remark:
                txn["payment_type"] = "电子汇入"
            else:
                txn["payment_type"] = "电子转账"
        else:
            txn["payment_type"] = "电子转账"

    # Match counterparties (skip fees)
    cp_idx = 0
    for txn in transactions:
        if txn["payment_type"] in ("手续费", "缴税"):
            continue
        if cp_idx < len(cp_names):
            txn["cp_name"] = cp_names[cp_idx]
        if cp_idx < len(cp_banks):
            txn["cp_bank"] = cp_banks[cp_idx]
        cp_idx += 1

    return our_company, transactions


def convert_to_template_format(our_company, transactions):
    """只保留收款（贷记）流水，收款方信息固定为天津临港产业园发展有限公司"""
    output = []
    for txn in transactions:
        c = txn["credit"]
        if c <= 0:
            continue

        output.append({
            "serial_number": txn["serno"],
            "remark": txn["remark"],
            "payment_type": txn["payment_type"],
            "payee": "天津临港产业园发展有限公司",
            "payee_bank": "中国建设银行",
            "payee_account": "12001679100052501360",
            "payer": txn["cp_name"],
            "payer_bank": txn["cp_bank"],
            "payer_account": "",
            "payment_date": txn["date"],
            "amount": "%.2f" % c,
        })
    return output


if __name__ == "__main__":
    import sys, json
    pdf_path = sys.argv[1] if len(sys.argv) > 1 else "../建行基本户1360-2026.4.1至2026.5.31银行流水.pdf"
    company, txns = parse_ccb_pdf(pdf_path)
    rows = convert_to_template_format(company, txns)
    print(json.dumps(rows[:6], ensure_ascii=False, indent=2))
    print("\n... %d total rows" % len(rows))
