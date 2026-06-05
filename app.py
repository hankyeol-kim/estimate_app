"""
카키비주얼 견적서 자동화 웹앱 (Claude API 연동)
"""
import os, io, subprocess, tempfile, json
from datetime import date
from flask import Flask, render_template, request, send_file, jsonify
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
import requests

app = Flask(__name__)

COMPANY = {
    "name_kr": "카키비주얼 주식회사", "reg_no": "532-88-03138",
    "ceo": "김한결, 김기현", "manager": "김한결",
    "phone": "010-3717-0401", "email": "kyeol@khakivisual.com", "valid_days": 15,
}
STAMP = dict(from_col=8, from_col_off=88900, from_row=2, from_row_off=101600,
             to_col=8, to_col_off=914400, to_row=6, to_row_off=114300, size=65)
STAMP_PATH = os.path.join(os.path.dirname(__file__), "stamp.png")

DARK="576A5B"; TOTAL="576A5B"; MID="DCDCDC"; LIGHT="EFEFEF"; SUBH="DCDCDC"
WHITE="FFFFFF"; BLACK="000000"

def S(): return Side(style="thin", color=BLACK)
def b_all(): s=S(); return Border(left=s, right=s, top=s, bottom=s)
def f(c): return PatternFill("solid", fgColor=c)

def apply_cell(c, value="", sz=9, bold=False, fg=BLACK, bg=WHITE, ha="center", va="center"):
    c.value = value
    c.font = Font(name="Arial", size=sz, bold=bold, color=fg)
    c.fill = f(bg)
    c.alignment = Alignment(horizontal=ha, vertical=va)
    c.border = b_all()

def merge(ws, r1, c1, r2, c2, value="", sz=9, bold=False, fg=BLACK, bg=WHITE, ha="center", va="center"):
    to_remove = [str(mc) for mc in ws.merged_cells.ranges
                 if mc.min_row<=r2 and mc.max_row>=r1 and mc.min_col<=c2 and mc.max_col>=c1]
    for mc in to_remove:
        ws.merged_cells.remove(mc)
    for row in range(r1, r2+1):
        for col in range(c1, c2+1):
            c = ws.cell(row=row, column=col)
            c.fill = f(bg); c.border = b_all()
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    c = ws.cell(row=r1, column=c1)
    c.value = value
    c.font = Font(name="Arial", size=sz, bold=bold, color=fg)
    c.alignment = Alignment(horizontal=ha, vertical=va)

def single(ws, r, col, value="", sz=9, bold=False, fg=BLACK, bg=WHITE, ha="center", va="center"):
    apply_cell(ws.cell(row=r, column=col), value, sz, bold, fg, bg, ha, va)

def calc_totals(items):
    s = 0
    for it in items:
        if not it.get("is_subtotal"):
            up  = int(it.get("unit_price",0) or 0)
            qty = it.get("qty",1)
            idx = it.get("index",1)
            q   = qty if isinstance(qty,(int,float)) else 0
            i   = idx if isinstance(idx,(int,float)) else 0
            s  += int(up * q * i)
    vat = round(s * 0.1); return s, vat, s+vat

def group_categories(items):
    normal = [(i,it) for i,it in enumerate(items) if not it.get("is_subtotal")]
    groups = []; i = 0
    while i < len(normal):
        cat = normal[i][1].get("category","")
        if cat:
            j = i+1
            while j < len(normal) and not normal[j][1].get("category",""): j+=1
            groups.append((i,j-1,cat)); i=j
        else: i+=1
    cat_map = {}
    for start,end,cat in groups:
        span = end-start+1
        for k in range(start,end+1):
            cat_map[normal[k][0]] = (cat, span, k==start)
    return cat_map

def build_xlsx(est, stamp=True):
    subtotal, vat, total = calc_totals(est["items"])
    d = est["date"]
    date_str = d.strftime("%-m/%-d/%y") if hasattr(d,"strftime") else str(d)
    wb = Workbook(); ws = wb.active; ws.title = "ESTIMATE"
    col_widths = [11,10,32,13,7,6,15,16,13]
    for i,w in enumerate(col_widths,1):
        ws.column_dimensions[get_column_letter(i)].width = w
    INFO_H=16; ROW_H=15
    r=1
    ws.row_dimensions[r].height=30
    merge(ws,r,1,r,9,"ESTIMATE",sz=18,bold=True,fg=WHITE,bg=DARK); r+=1
    info_rows=[
        ("제 목",est["title"],"등록번호",est.get("reg_no",COMPANY["reg_no"])),
        ("수 신",est["recipient"],"상 호",COMPANY["name_kr"]),
        ("담당자",est["recipient_contact"],"대표이사",COMPANY["ceo"]),
        ("시간/매체",est.get("media") or "-","담당자",COMPANY["manager"]),
        ("견적일",date_str,"전 화",COMPANY["phone"]),
        ("유효기간",f"견적일로부터 {COMPANY['valid_days']}일","이메일",COMPANY["email"]),
    ]
    info_start=r
    for lbl1,val1,lbl2,val2 in info_rows:
        ws.row_dimensions[r].height=INFO_H
        single(ws,r,1,lbl1,bold=True,bg=LIGHT)
        merge(ws,r,2,r,4,val1,ha="left",bg=WHITE)
        single(ws,r,5,lbl2,bold=True,bg=LIGHT)
        merge(ws,r,6,r,8,val2,ha="left",bg=WHITE)
        r+=1
    info_end=r-1
    single(ws,info_start,9,"날 인",bold=True,bg=LIGHT)
    merge(ws,info_start+1,9,info_end,9,"",bg=WHITE)
    ws.row_dimensions[r].height=20
    merge(ws,r,1,r,2,"총금액",sz=10,bold=True,fg=WHITE,bg=TOTAL)
    merge(ws,r,3,r,7,f"₩{total:,}",sz=12,bold=True,fg=WHITE,bg=TOTAL)
    merge(ws,r,8,r,9,"VAT 포함",sz=9,bold=True,fg=WHITE,bg=TOTAL); r+=1
    ws.row_dimensions[r].height=16
    for col,hdr in enumerate(["구분","항목","내역","단가","수량","지수","금액"],1):
        single(ws,r,col,hdr,bold=True,fg=WHITE,bg=DARK)
    merge(ws,r,8,r,9,"비고",bold=True,fg=WHITE,bg=DARK); r+=1
    cat_map=group_categories(est["items"])
    orig_normal_rows={}; temp_r=r
    for i,it in enumerate(est["items"]):
        if not it.get("is_subtotal"): orig_normal_rows[i]=temp_r
        temp_r+=1
    sub_num=0
    for i,it in enumerate(est["items"]):
        ws.row_dimensions[r].height=ROW_H
        if it.get("is_subtotal"):
            sub_num+=1
            label=it.get("subtotal_label",f"소계 {sub_num}")
            amt=it.get("subtotal_amount",0)
            merge(ws,r,1,r,6,label,bold=True,bg=MID)
            single(ws,r,7,f"₩{int(amt):,}" if amt else "",bold=True,bg=MID,ha="right")
            merge(ws,r,8,r,9,"",bg=MID)
        else:
            up=it.get("unit_price",0) or 0
            qty=it.get("qty",1); idx=it.get("index",1)
            q_=qty if isinstance(qty,(int,float)) else 0
            i_=idx if isinstance(idx,(int,float)) else 0
            amt=up*q_*i_
            if i in cat_map:
                cat_text,span,is_first=cat_map[i]
                if is_first:
                    nk=sorted(orig_normal_rows.keys()); pos=nk.index(i)
                    er=[orig_normal_rows[nk[pos+k]] for k in range(span)]
                    if er[0]==er[-1]: single(ws,er[0],1,cat_text,bg=WHITE)
                    else: merge(ws,er[0],1,er[-1],1,cat_text,bg=WHITE)
            else:
                single(ws,r,1,"",bg=WHITE)
            single(ws,r,2,it.get("item",""),bg=WHITE)
            single(ws,r,3,it.get("detail",""),ha="left",bg=WHITE)
            single(ws,r,4,f"{up:,}" if up else "-",ha="right",bg=WHITE)
            single(ws,r,5,str(qty) if qty not in (0,"-",None) else "-",bg=WHITE)
            single(ws,r,6,str(idx) if idx not in (0,"-",None) else "-",bg=WHITE)
            single(ws,r,7,f"{int(amt):,}" if amt else "",ha="right",bg=WHITE)
            merge(ws,r,8,r,9,it.get("note",""),ha="left",bg=WHITE)
        r+=1
    for label,mid_txt,amt_s,bg in [
        ("합계","소계의 합",f"₩{subtotal:,}",MID),
        ("VAT","합계의 10%",f"₩{vat:,}",MID),
        ("총계","",f"₩{total:,}",SUBH),
    ]:
        ws.row_dimensions[r].height=ROW_H
        merge(ws,r,1,r,2,label,bold=True,bg=bg)
        merge(ws,r,3,r,6,mid_txt,bold=True,bg=bg)
        single(ws,r,7,amt_s,bold=True,bg=bg,ha="right")
        merge(ws,r,8,r,9,"",bg=bg); r+=1
    if stamp and os.path.exists(STAMP_PATH):
        img=XLImage(STAMP_PATH); img.width=STAMP["size"]; img.height=STAMP["size"]
        _from=AnchorMarker(col=STAMP["from_col"],colOff=STAMP["from_col_off"],
                           row=STAMP["from_row"],rowOff=STAMP["from_row_off"])
        _to=AnchorMarker(col=STAMP["to_col"],colOff=STAMP["to_col_off"],
                         row=STAMP["to_row"],rowOff=STAMP["to_row_off"])
        img.anchor=TwoCellAnchor(_from=_from,to=_to); ws.add_image(img)
    ws.page_setup.paperSize=ws.PAPERSIZE_A4
    ws.page_setup.fitToPage=True; ws.page_setup.fitToWidth=1
    ws.page_margins.left=ws.page_margins.right=0.5
    ws.page_margins.top=ws.page_margins.bottom=0.5
    return wb

def xlsx_to_pdf(xlsx_path, pdf_path):
    out_dir = os.path.dirname(pdf_path)
    candidates = ["/Applications/LibreOffice.app/Contents/MacOS/soffice","libreoffice","soffice"]
    lo_cmd = None
    for c in candidates:
        if "/" in c:
            if os.path.exists(c): lo_cmd = c; break
        else:
            r = subprocess.run(["which",c], capture_output=True)
            if r.returncode == 0: lo_cmd = c; break
    if not lo_cmd: raise RuntimeError("LibreOffice를 찾을 수 없습니다.")
    subprocess.run([lo_cmd,"--headless","--convert-to","pdf","--outdir",out_dir,xlsx_path],
                   capture_output=True, timeout=60)
    base = os.path.splitext(os.path.basename(xlsx_path))[0]
    lo_pdf = os.path.join(out_dir, base+".pdf")
    if os.path.exists(lo_pdf) and lo_pdf != pdf_path:
        os.rename(lo_pdf, pdf_path)

def call_claude_api(prompt):
    """Claude API로 견적 내용 파싱"""
    api_key = os.environ.get("ANTHROPIC_API_KEY","")
    if not api_key:
        raise RuntimeError("API 키가 없습니다.")

    system_prompt = """당신은 촬영 견적서 작성 전문가입니다.
사용자가 견적 내용을 자유롭게 설명하면, 이를 구조화된 JSON으로 변환해주세요.

반드시 아래 JSON 형식으로만 응답하세요 (다른 텍스트 없이):
{
  "title": "견적서 제목",
  "recipient": "수신 회사명",
  "recipient_contact": "담당자명",
  "media": "시간/매체 (없으면 -)",
  "groups": [
    {
      "category": "구분명 (예: 제작 기술, 기자재, 편집, 촬영 경비 등)",
      "rows": [
        {
          "item": "항목명",
          "detail": "내역 설명",
          "unit_price": 단가숫자,
          "qty": 수량숫자,
          "index": 지수숫자,
          "note": "비고"
        }
      ]
    }
  ]
}

규칙:
- 총 견적금액이 주어지면 항목들의 합이 그 금액(VAT 제외)이 되도록 맞추세요
- 단가x수량x지수 = 금액
- 촬영 관련 항목은 제작 기술, 기자재, 촬영 경비, 편집, 후반작업 등으로 구분하세요
- 금액이 명시된 항목은 unit_price에 넣고 qty=1, index=1로 설정
- 모든 숫자는 정수로"""

    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={
            "Content-Type": "application/json",
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01"
        },
        json={
            "model": "claude-haiku-4-5-20251001",
            "max_tokens": 1000,
            "system": system_prompt,
            "messages": [{"role": "user", "content": prompt}]
        },
        timeout=30
    )
    resp.raise_for_status()
    result = resp.json()
    text = result["content"][0]["text"].strip()
    if "```" in text:
        text = text.split("```")[1]
        if text.startswith("json"): text = text[4:]
    return json.loads(text.strip())

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/parse", methods=["POST"])
def parse():
    """AI로 자연어 파싱"""
    data = request.json
    prompt = data.get("prompt","")
    try:
        parsed = call_claude_api(prompt)
        return jsonify({"ok": True, "data": parsed})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/generate", methods=["POST"])
def generate():
    data = request.json
    fmt = data.get("format","xlsx")
    today = date.today()
    raw_groups = data.get("items",[])
    items = []
    sub_num = 0
    for g in raw_groups:
        rows = g.get("rows",[])
        for idx2, row in enumerate(rows):
            items.append({
                "category": g.get("category","") if idx2==0 else "",
                "item": row.get("item",""),
                "detail": row.get("detail",""),
                "unit_price": int(row.get("unit_price",0) or 0),
                "qty": float(row.get("qty",1) or 1),
                "index": float(row.get("index",1) or 1),
                "note": row.get("note",""),
            })
        sub_amt = sum(int(r.get("unit_price",0) or 0)*float(r.get("qty",1) or 1)*float(r.get("index",1) or 1) for r in rows)
        sub_num += 1
        items.append({"is_subtotal":True,"subtotal_label":f"소계 {sub_num}","subtotal_amount":int(sub_amt)})
    est = {
        "title": data.get("title",""),
        "recipient": data.get("recipient",""),
        "recipient_contact": data.get("recipient_contact",""),
        "media": data.get("media","-") or "-",
        "items": items,
        "date": today,
        "reg_no": COMPANY["reg_no"],
    }
    stamp = data.get("stamp", True)
    ver = data.get("version","1")
    client = data.get("recipient","client").replace(" ","")
    fname = f"_카키__{client}_EST_{today.strftime('%y%m%d')}_V{ver}"
    with tempfile.TemporaryDirectory() as tmpdir:
        xlsx_path = os.path.join(tmpdir, fname+".xlsx")
        pdf_path = os.path.join(tmpdir, fname+".pdf")
        wb = build_xlsx(est, stamp=stamp)
        wb.save(xlsx_path)
        if fmt == "pdf":
            xlsx_to_pdf(xlsx_path, pdf_path)
            with open(pdf_path,"rb") as fh: data_bytes=fh.read()
            return send_file(io.BytesIO(data_bytes), mimetype="application/pdf",
                             as_attachment=True, download_name=fname+".pdf")
        else:
            with open(xlsx_path,"rb") as fh: data_bytes=fh.read()
            return send_file(io.BytesIO(data_bytes),
                             mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             as_attachment=True, download_name=fname+".xlsx")

if __name__ == "__main__":
    print("="*50)
    print("카키비주얼 견적서 자동화")
    print("브라우저에서 http://localhost:5000 접속")
    print("="*50)
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=False, host="0.0.0.0", port=port)
