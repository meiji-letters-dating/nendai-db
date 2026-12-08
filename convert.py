"""年代比定データ（管理用Excel）→ サイト用 data.json
使い方: python convert.py 年代比定データ_管理用.xlsx 出力フォルダ
公開するのは「審査状態＝承認」の比定のうち、「公開可否」が「不可」「保留」でないもの。"""
import sys, json, re, datetime, warnings
import pandas as pd
warnings.filterwarnings("ignore")
src, out = sys.argv[1], sys.argv[2]
BASE = datetime.date(1899,12,30)
ERA = {"明治":1867,"大正":1911,"慶応":1864}

def clean(v):
    if v is None or (isinstance(v,float) and pd.isna(v)): return None
    if isinstance(v,float) and v.is_integer(): return int(v)
    if isinstance(v,str):
        v=v.strip(); return None if v in ("","NaN") else v
    return v
def md(v, sep):
    """Excelに日付と誤認された「1月23日」「12-13」を元に戻す"""
    v=clean(v)
    if isinstance(v,(int,float)) and v>30000:
        d=BASE+datetime.timedelta(days=int(v)); return f"{d.month}{sep[0]}{d.day}{sep[1]}"
    if isinstance(v,(datetime.datetime,pd.Timestamp)): return f"{v.month}{sep[0]}{v.day}{sep[1]}"
    return None if v is None else str(v)
def ad(y, era):
    y=clean(y)
    if y is None or isinstance(y,str): return None
    y=int(y); return y if y>=1868 else y+ERA.get(era,1867)
def short(col):
    m=re.search(r"『([^』]+)』",col or ""); return m.group(1) if m else col

d=pd.read_excel(src,sheet_name="比定データ",header=1,keep_default_na=False)
d=d[d["書簡番号"]!=""]
t=pd.read_excel(src,sheet_name="典拠",header=1,keep_default_na=False)
t=t[t["管理ID"]!=""]
letters={}; skipped=[]
for _,r in d.iterrows():
    g=lambda k:clean(r[k])
    if g("審査状態")!="承認" or g("公開可否") in ("不可","保留"):
        skipped.append(f'{g("書簡番号")}（審査状態：{g("審査状態") or "空欄"}、公開可否：{g("公開可否") or "空欄"}）'); continue
    era=g("元号") or "明治"; col=g("史料集・史料群名")
    key=f'{col}|{g("巻") or ""}|{g("書簡番号")}'
    L=letters.setdefault(key,dict(key=key,col=col,short=short(col),vol=g("巻"),page=md(r["頁"],("-","")),
        no=g("書簡番号"),sender=g("差出人"),to=g("宛先"),orig=g("原記載年月日"),ests=[]))
    L["ests"].append(dict(id=g("管理ID"),inst=g("開講機関"),dept=g("研究科・学部"),course=g("授業名"),fy=g("年度"),
        teacher=g("担当教員（責任者）"),
        s1=ad(r["推定開始年"],era),s2=ad(r["推定終了年"],era),sconf=g("学生の確度"),basis=g("比定の根拠"),
        by=g("推定者") if g("氏名公開同意")=="有" else None,
        t1=ad(r["確定開始年"],era),t2=ad(r["確定終了年"],era),tmd=md(r["確定月日"],("月","日")),
        tconf=g("担当教員の確度"),tnote=g("担当教員コメント"),note=g("備考")))
ids={e["id"] for L in letters.values() for e in L["ests"]}
sources=[dict(lid=clean(r["管理ID"]),doc=clean(r["文献"]),loc=clean(r["該当箇所"]),use=clean(r["用途"]),
              route=clean(r["発見経路"]),med=clean(r["閲覧した媒体"]),note=clean(r["備考"]))
         for _,r in t.iterrows() if clean(r["管理ID"]) in ids]
data=dict(letters=list(letters.values()),sources=sources,built=datetime.date.today().isoformat())
json.dump(data,open(f"{out}/data.json","w",encoding="utf-8"),ensure_ascii=False,indent=1)
print(f"書簡 {len(letters)} 通・比定 {len(ids)} 件・典拠 {len(sources)} 件")
for s in skipped: print("  非公開:",s)
