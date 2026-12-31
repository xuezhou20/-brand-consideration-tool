import io
import re
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Brand Consideration Processor", layout="wide")
st.title("Brand Consideration Matrix Processor")
st.caption("按目标品牌列提取交叉考虑度、计算 Index，并导出 Excel")

DEFAULT = "Yves Saint Laurent\nL'Oréal Paris\nLancôme\nGiorgio Armani\nPrada\nYue Sai\nAesop\nBiotherm\nCeraVe\nKiehl's\nLa Roche-Posay\nSkinCeuticals\nCARITA\nDr.G\nHelena Rubinstein\nTAKAMI"
ALIASES = {"YSL":"Yves Saint Laurent", "兰蔻":"Lancôme", "伊索":"Aesop", "欧莱雅":"L'Oréal Paris", "巴黎欧莱雅":"L'Oréal Paris", "阿玛尼":"Giorgio Armani", "普拉达":"Prada", "羽西":"Yue Sai", "碧欧泉":"Biotherm", "适乐肤":"CeraVe", "科颜氏":"Kiehl's", "理肤泉":"La Roche-Posay", "修丽可":"SkinCeuticals", "凯芮黛":"CARITA", "蒂迩肌":"Dr.G", "赫莲娜":"Helena Rubinstein"}
def norm(s):
    return re.sub(r"[\s\-’'\u2019]+", "", str(s)).casefold()

def process(content, raw_targets):
    wb=load_workbook(io.BytesIO(content), data_only=True)
    ws=wb.active
    # Locate a brand-by-brand matrix: one header row, one row-label column, and a Total column.
    matches=[]
    for hr in range(1,min(ws.max_row,15)+1):
        for label_col in range(1,min(ws.max_column,6)+1):
            for total_col in range(label_col+1,min(ws.max_column,8)+1):
                if norm(ws.cell(hr,total_col).value)!="total": continue
                headers={norm(ws.cell(hr,c).value):(str(ws.cell(hr,c).value),c) for c in range(total_col+1,ws.max_column+1) if ws.cell(hr,c).value is not None}
                for start in range(hr+1,min(ws.max_row,hr+12)+1):
                    labels={norm(ws.cell(r,label_col).value):(str(ws.cell(r,label_col).value),r) for r in range(start,ws.max_row+1) if ws.cell(r,label_col).value is not None}
                    overlap=sum(k in labels for k in headers)
                    if overlap>=5 and norm(ws.cell(start,label_col).value) in headers and ws.cell(start,headers[norm(ws.cell(start,label_col).value)][1]).value==100 and str(ws.cell(start-2,label_col).value or "").lower().startswith("base") and str(ws.cell(start-1,label_col).value or "").lower().startswith("base"): matches.append((overlap,hr,label_col,total_col,start,headers,labels))
    if not matches: raise ValueError("无法识别品牌交叉矩阵。请确认品牌名称同时出现在表头和数据行，且存在 Total 列。")
    _,hr,label_col,total_col,start,headers,labels=max(matches,key=lambda x:(x[0],-x[4]))
    canonical={k for k in headers if k in labels}
    targets=[];missing=[]
    for item in raw_targets:
        k=norm(ALIASES.get(item.strip(),item.strip()))
        if k not in canonical: missing.append(item)
        elif k not in targets: targets.append(k)
    if missing: raise ValueError("未匹配到以下目标品牌："+"、".join(missing)+"。请使用原始表中的英文品牌名称。")
    if not targets: raise ValueError("请输入至少一个有效目标品牌。")
    targets.sort(key=lambda k:-(float(ws.cell(labels[k][1],total_col).value or 0)))
    output=load_workbook(io.BytesIO(content))
    original=output.active
    original.title="Original Data"
    if "16 Brands Ranked" in output.sheetnames: del output["16 Brands Ranked"]
    out=output.create_sheet("16 Brands Ranked",0)
    out.sheet_view.showGridLines=False
    for i,k in enumerate(targets):
        title, col=headers[k];base_row=labels[k][1]
        c=1+i*3
        out.merge_cells(start_row=1,start_column=c,end_row=1,end_column=c+2)
        cell=out.cell(1,c,title);cell.font=Font(name="Arial",size=11,bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="233B64");cell.alignment=Alignment(horizontal="center")
        out.cell(2,c,"Base (Unweighted)");out.cell(3,c,"Base (Weighted)")
        # The two rows immediately preceding the first brand row are the bases in the supplied matrix.
        out.cell(2,c+1,ws.cell(start-2,col).value)
        out.cell(3,c+1,ws.cell(start-1,col).value)
        for j,text in enumerate(("Other Brand","Consideration (%)","Index")):
            x=out.cell(4,c+j,text);x.font=Font(bold=True,name="Arial");x.fill=PatternFill("solid",fgColor="CCCCFF")
        candidates=[]
        for other in canonical:
            if other==k or "noneoftheabove" in other or "noneofthese" in other:continue
            name,r=labels[other];v=ws.cell(r,col).value;total=ws.cell(r,total_col).value
            if not isinstance(v,(int,float)) or not isinstance(total,(int,float)):continue
            candidates.append((name,float(v),float(total)))
        candidates.sort(key=lambda t:-t[1])
        for rr,(name,v,total) in enumerate(candidates,5):
            out.cell(rr,c,name);out.cell(rr,c+1,v).number_format="0.00"
            if total!=0: out.cell(rr,c+2,v/total*100).number_format="0"
            for j in range(3):
                x=out.cell(rr,c+j);x.font=Font(name="Arial",size=10)
                if rr%2==0:x.fill=PatternFill("solid",fgColor="EEF2F7")
        for j,width in enumerate((24,20,12)):out.column_dimensions[get_column_letter(c+j)].width=width
    out.freeze_panes="A5";out.row_dimensions[1].height=30
    buf=io.BytesIO();output.save(buf)
    return buf.getvalue(),[(headers[k][0],float(ws.cell(labels[k][1],total_col).value)) for k in targets],len(canonical)

uploaded=st.file_uploader("上传原始交叉矩阵 Excel (.xlsx)",type=["xlsx"])
text=st.text_area("目标品牌名单（每行一个，也可用逗号分隔）",value=DEFAULT,height=260)
if st.button("生成排序结果",type="primary"):
    if not uploaded:st.error("请先上传原始 Excel。")
    else:
        try:
            names=[x.strip() for x in re.split(r"[,，;；\n]+",text) if x.strip()]
            result,ordered,n=process(uploaded.getvalue(),names)
            st.success(f"完成：{len(ordered)} 个目标品牌；每组按交叉考虑度降序排列，Index = 交叉考虑度 / Total 考虑度 × 100。")
            st.dataframe({"目标品牌":[a for a,b in ordered],"Total Consideration (%)":[round(b,2) for a,b in ordered]},hide_index=True)
            st.download_button("下载最终 Excel",result,file_name="Consideration_Processed.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as e:st.error(str(e))
