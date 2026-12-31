import io,re,openpyxl,json,gzip,os,glob,tempfile,datetime,unicodedata,warnings,sys,time
from concurrent.futures import ProcessPoolExecutor
from hashlib import pbkdf2_hmac,sha256
import base64,shutil,subprocess,hmac,pickle
warnings.filterwarnings("ignore")
# TÀI KHOẢN lấy từ file TAIKHOAN.xlsx cạnh build.py (sửa file Excel, lưu, rồi chạy CAPNHAT.bat)
CA_HAI = ("Quản lý", "Sản xuất")
# Tab thuộc nhóm Quản lý; các tab còn lại thuộc Sản xuất
TAB_QUANLY = ["KH CP", "BC CP", "VTTH - Kho", "Giao Hàng"]
THUMUC = [r"C:\Users\Admin\OneDrive - Tan Long Group\Xuân Thảo\5. TONG HOP BOM",
          r"C:\Users\Admin\OneDrive - Tan Long Group\Xuân Thảo\Chi Phí Nhà Máy Cà Mau - BC",
          r"C:\Users\Admin\OneDrive - Tan Long Group\Xuân Thảo\3. SAP\1. Nhap kho"]
XT,KHO,GH="XT*TONG*HOP*BOM*.xlsm","SIBA*VTHH*.xlsm","SIBA*Giao*Hang*.xlsm"
TABS=[("Bom ban hành",XT,"Bom ban hanh"),("Tổng quan",XT,"Tong Quan"),("Tiến độ sản xuất",XT,"Tien Do"),
      ("VTTH - Kho",KHO,"MB51"),("Giao Hàng",GH,"MB51"),
      ("Khối lượng",XT,"Khối Lượng"),("BCSX","1*BCSX*.xls[mx]","BCSX")]
HERE=os.path.dirname(os.path.abspath(__file__))
TK=os.path.join(HERE,"TAIKHOAN.xlsx")
norm=lambda s:unicodedata.normalize("NFC",s).strip().lower()
def find(pat,dirs=None):
    found=[f for d in (sys.argv[1:] or dirs or THUMUC) for f in glob.glob(os.path.join(glob.escape(d),pat)) if not os.path.basename(f).startswith("~$")]
    if not found: raise FileNotFoundError(f"Không tìm thấy file {pat}")
    return max(found,key=os.path.getmtime)
def load(path,fast=True):
    print("Đọc:",path,flush=True)
    with open(path,"rb") as f: b=io.BytesIO(f.read())
    return openpyxl.load_workbook(b,data_only=True,read_only=fast,keep_links=False)
def sheet(wb,name):
    ws=next((wb[n] for n in wb.sheetnames if norm(n)==norm(name)),None)
    if ws is None: raise ValueError(f"Không có sheet {name}")
    if wb.read_only and (ws.max_row in (None,1) or ws.max_column in (None,1)): ws.reset_dimensions()
    return ws
def pad(r,n): return r if len(r)>=n else tuple(r)+(None,)*(n-len(r))
def fmt(v,nf="General"):
    if v is None: return ""
    if isinstance(v,(datetime.datetime,datetime.date)): return v.strftime("%d/%m/%Y")
    if isinstance(v,(int,float)) and not isinstance(v,bool):
        pct="%" in nf
        k=re.search(r"[0#](,+)(?![0#,])",nf.split(";")[0])
        if k: v/=1000**len(k.group(1))
        s=f"{v*100 if pct else v:,.{1 if pct else 2}f}"
        s=s.rstrip("0").rstrip(".").translate(str.maketrans(",.",".,"))
        return s+("%" if pct else "")
    return str(v)
def table(ws):
    it=ws.iter_rows(min_row=4,values_only=True); head=[str(h or "") for h in next(it)]
    rows=[[fmt(v) for v in pad(r,len(head))] for r in it if any(v not in (None,"") for v in r)]
    keep=[i for i,h in enumerate(head) if h or any(r[i] for r in rows)]
    return {"type":"table","head":[head[i] for i in keep],"rows":[[r[i] for i in keep] for r in rows]}
def dash(ws,view):
    if view=="tq":
        return {"type":"dash","view":view,"rows":[[str(a),str(b),str(c)] for a,b,c,ok in ws.iter_rows(min_row=17,min_col=10,max_col=13,values_only=True) if ok==1]}
    t=lambda v:str(v if v is not None else "").strip()
    n=lambda v:v if isinstance(v,(int,float)) else 0
    day=lambda v:v.strftime("%Y-%m-%d") if isinstance(v,datetime.datetime) else ""
    wb=ws.parent; cd={}
    for k,c in zip(wb["CD_KEY"].iter_rows(min_row=2,max_col=1,values_only=True),wb["CD_BCSX"].iter_rows(min_row=2,max_col=4,values_only=True)):
        cd.setdefault(t(k[0]).lower(),[t(x) for x in c[1:4]])
    bo=["br ra phôi","ra phôi","laser tấm","laser ống","tiện cnc","cắt","cưa vòng",","," "]
    rows=[]
    for r in ws.iter_rows(min_row=4,max_col=20,values_only=True):
        da,hm,cum,ma=[t(x) for x in r[1:5]]; c1=t(r[7]); vt=t(r[9])
        if not ma or not c1: continue
        c=cd.get("|".join([da,cum,ma]).lower()); x=(c[1]+","+c[2]).lower() if c else ""
        for w in bo: x=x.replace(w,"")
        rows.append([da,hm,cum,ma,t(r[5]),n(r[6]),n(r[11]),c1,vt,(c and c[0]) or c1,(c and c[1]) or (c and c[0]) or c1,c[2] if c else "",
            t(r[8]),t(r[10]),t(r[13]),day(r[14]),day(r[15]),n(r[16]),n(r[17]),n(r[18]),n(r[19]),int(bool(vt and x))])
    return {"type":"dash","view":view,"rows":rows}
def move(ws,view):
    it=ws.iter_rows(values_only=True); h={str(v):i for i,v in enumerate(next(it)) if v}
    n=lambda v:float(v or 0); gia={}
    if view=="vt":
        m=ws.parent["MM60"].iter_rows(values_only=True); k={str(v):i for i,v in enumerate(next(m)) if v}
        for r in m: gia[str(r[k["Material"]])]=n(r[k["Price"]])/(n(r[k["Price unit"]]) or 1)
    rows=[]
    wide=max(h.values())+1
    for r in it:
        r=pad(r,wide); d=r[h["Posting Date"]]; ma=str(r[h["Material"]] or "")
        if not ma or not d: continue
        g=lambda c:r[h[c]]
        if view=="vt":
            mv=str(g("Movement type"))
            if mv not in ("201","202","Z17","Z18"): continue
            q=-n(g("Quantity")); x=["201+202" if mv[0]=="2" else "Z17+Z18",q,-n(g("Amt.in Loc.Cur.")),q*gia.get(ma,0),0]
        else:
            x=[str(g("Dạng giao hàng") or ""),n(g("SL giao")),n(g("Giá trị")),n(g("GT thực tế (VND)")),n(g("KL giao (tấn)"))]
            if not x[0]: continue
        rows.append([d.strftime("%Y-%m"),ma,str(g("Material Description") or "")]+x)
    return {"type":"move","view":view,"rows":rows}
def cols(ws,c1,c2):
    data=list(ws.iter_rows(min_col=c1,max_col=c2,values_only=True))
    h=max(range(min(10,len(data))),key=lambda i:sum(isinstance(v,str) and v.strip()!="" for v in data[i]))
    head=[str(v or "").strip() for v in data[h]]
    rows=[[fmt(v) for v in r] for r in data[h+1:] if any(v not in (None,"") for v in r)]
    keep=[i for i,x in enumerate(head) if x or any(r[i] for r in rows)]
    return {"type":"table","head":[head[i] for i in keep],"rows":[[r[i] for i in keep] for r in rows]}
def bccp(ws):
    v=lambda r,c:ws.cell(r,c).value
    t=lambda r,c:str(v(r,c) or "").strip()
    def find(text,start=1):
        for r in range(start,ws.max_row+1):
            if t(r,2).startswith(text): return r
        raise ValueError(f"Không thấy mục '{text}' trong sheet TONG QUAN")
    def block(section,head,last,cs=None):
        h=find(head,find(section)); e=find(last,h+1)
        cs=cs or [2]+[c for c in range(4,ws.max_column+1) if re.match(r"T\d\d/\d{4}",t(h,c))]
        num=lambda x:x if isinstance(x,(int,float)) else (None if x in (None,"") else str(x))
        return {"head":[t(h,c) for c in cs],"rows":[[num(v(r,c)) for c in cs] for r in range(h+1,e+1) if t(r,2)]}
    kpi=[]
    for c,unit in zip((2,4,6,8,10,12),(" tỷ","",""," tỷ"," NV","")):
        x=v(8,c); s=fmt(x,ws.cell(8,c).number_format)
        if c in (4,6) and isinstance(x,(int,float)) and x>0: s="+"+s
        kpi.append([t(7,c),s+unit,t(10,c)])
    pie=[[t(r,9),v(r,11)] for r in range(46,52) if t(r,9) and isinstance(v(r,11),(int,float))]
    def area(head,col,cs):
        h=next(r for r in range(head,ws.max_row+1) if t(r,col)=="Tháng")
        rows=[]
        for r in range(h+1,ws.max_row+1):
            if not re.match(r"T\d\d/\d{4}|TỔNG",t(r,col)): break
            rows.append([v(r,c) if isinstance(v(r,c),(int,float)) else (t(r,c) if c==col else None) for c in cs])
        return {"head":[t(h,c) for c in cs],"rows":rows}
    s6=find("6.")
    return {"type":"cp","nhom":area(find("4."),16,list(range(16,23))),"xh":area(find("4."),16,[16,26,29]),
        "m6":area(s6,2,list(range(2,8))),"ten6":t(find("Chọn hạng mục",s6),4),
        "notes":[t(r,2) for r in range(find("Nhận xét",s6),ws.max_row+1) if t(r,2)],"month":t(5,4),"kpi":kpi,"pie":pie,
        "ct":block("3.","Khoản mục","TỔNG CỘNG",[2,4,5,6,7,8,9,10,11]),
        "th":block("4.","Tháng","CỘNG DỒN",list(range(2,10))),
        "km":block("5.","Khoản mục","TỔNG CỘNG")}
def nen(obj): return gzip.compress(json.dumps(obj,ensure_ascii=False,separators=(",",":")).encode(),6,mtime=0)
# IV tính từ nội dung: dữ liệu không đổi thì file .bin giống hệt, git không phải đẩy lại
def pack(b,key):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    iv=hmac.new(key,b,sha256).digest()[:12]
    return hmac.new(key,b"salt",sha256).digest()[:16]+iv+AESGCM(key).encrypt(iv,b,None)
# khóa giữ nguyên để người đang xem không bị đăng xuất; chỉ đổi khi TAIKHOAN.xlsx đổi tài khoản
def khoa_nhom(users):
    p=os.path.join(HERE,"KHOA.key"); tk=sha256(json.dumps(users,sort_keys=True).encode()).hexdigest()
    try:
        with open(p) as f: c=json.load(f)
        if c["tk"]==tk: return {g:base64.b64decode(k) for g,k in c["k"].items()}
    except (OSError,ValueError,KeyError): pass
    keys={g:os.urandom(32) for g in CA_HAI}
    with open(p,"w") as f: json.dump({"tk":tk,"k":{g:base64.b64encode(k).decode() for g,k in keys.items()}},f)
    return keys
# bộ nhớ tạm trong máy: file nguồn nào không đổi thì không phải đọc lại
CACHE=os.path.join(tempfile.gettempdir(),"camau_cache")
def dau(paths): return [[p,x.st_mtime_ns,x.st_size] for p in [__file__,*paths] for x in [os.stat(p)]]
def nho(ten):
    try:
        with open(os.path.join(CACHE,ten),"rb") as f: return pickle.load(f)
    except Exception: return None,None
def ghi(ten,d,v):
    os.makedirs(CACHE,exist_ok=True)
    with open(os.path.join(CACHE,ten),"wb") as f: pickle.dump((d,v),f)
OD=r"C:\Users\Admin\OneDrive - Tan Long Group"
CP="SIBA*DANH*GIA*HIEU*SUAT*NMCM*.xls[xm]"
def files(d,pat):
    if sys.argv[1:]: d=sys.argv[1]
    r=[x for x in glob.glob(os.path.join(glob.escape(d),pat)) if not os.path.basename(x).startswith("~$") and x.lower().endswith((".xlsx",".xlsm"))]
    if not r: raise FileNotFoundError(f"Không thấy file {pat} trong {d}")
    return sorted(r)
def grid(path,sheet=None,c1=1,c2=None):
    wb=load(path)
    ws=next(w for w in wb.worksheets if (norm(w.title)==norm(sheet) if sheet else w.sheet_state=="visible"))
    data=[list(r[c1-1:c2]) for r in ws.iter_rows(values_only=True)]
    filled=lambda r:sum(isinstance(v,str) and v.strip()!="" for v in r)
    h=max(range(min(15,len(data))),key=lambda i:(filled(data[i]),-i))
    head=[" ".join(str(v or "").split()) for v in data[h]]
    rows=[[fmt(v) for v in r] for r in data[h+1:] if any(v not in (None,"") for v in r)]
    keep=[i for i,n in enumerate(head) if n]
    return [head[i] for i in keep],[[r[i] if i<len(r) else "" for i in keep] for r in rows]
# Định mức: tên cột viết khác nhau giữa các file thì gộp về một cột
def ten_cot(h):
    k=unicodedata.normalize("NFC",h).strip().lower()
    for chuan,pat in (("Mã chi tiết",r"mã (số )?(chi tiết|ct)"),("Công đoạn",r"(tên )?công đoạn"),("Cụm chi tiết",r"(tên )?cụm( chi tiết)?")):
        if re.fullmatch(pat,k): return chuan,norm(chuan)
    return h,k
def cac_sheet(path):
    wb=load(path); lay=0
    for ws in wb.worksheets:
        if ws.sheet_state!="visible": continue
        ws.reset_dimensions()   # không tin kích thước ghi sẵn trong file, tránh đọc thiếu dòng
        data=[list(r) for r in ws.iter_rows(values_only=True)]
        if not data: continue
        filled=lambda r:sum(isinstance(v,str) and v.strip()!="" for v in r)
        h=max(range(min(15,len(data))),key=lambda i:(filled(data[i]),-i))
        cot={}; ten={}
        for i,v in enumerate(data[h]):
            goc=" ".join(str(v or "").split())
            if norm(goc)=="column1": break   # từ cột này trở đi là cột phụ
            if goc:
                t,k=ten_cot(goc)
                if k not in cot: cot[k]=i; ten[k]=t
        du=norm("Mã chi tiết") in cot and norm("Công đoạn") in cot and any(k.startswith(norm("định mức")) for k in cot)
        # chỉ lấy sheet đang hiện và đủ cột định mức (bỏ sheet danh mục máy, routing)
        if not du: continue
        lay+=1
        rows=[{k:fmt(r[i]) if i<len(r) else "" for k,i in cot.items()} for r in data[h+1:] if any(v not in (None,"") for v in r)]
        print(f"  {os.path.basename(path)} / {ws.title}: {len(rows)} dòng",flush=True)
        yield ten,rows
    if not lay: raise ValueError(f"{os.path.basename(path)}: không có sheet nào đủ cột định mức")
def merge(paths):
    head={}; parts=[]
    # file sửa gần nhất nằm cuối, để "dòng cuối cùng" là định mức mới nhất
    for p in sorted(paths,key=os.path.getmtime):
        for ten,rows in cac_sheet(p):
            for k,t in ten.items(): head.setdefault(k,t)
            parts.append((os.path.basename(p),rows))
    tat=[(f,r) for f,rows in parts for r in rows]
    # xếp theo cột CẬP NHẬT: dòng cuối là lần cập nhật gần nhất (dòng không ghi ngày đứng trước)
    tat.sort(key=lambda x:"".join(reversed(x[1].get(norm("cập nhật"),"").split("/"))))
    return ["Nguồn file"]+list(head.values()),[[f]+[r.get(k,"") for k in head] for f,r in tat]
BUILD=[lambda wb:table(sheet(wb,TABS[0][2])),lambda wb:dash(sheet(wb,TABS[1][2]),"tq"),lambda wb:dash(sheet(wb,TABS[2][2]),"td"),
       lambda wb:move(sheet(wb,"MB51"),"vt"),lambda wb:move(sheet(wb,"MB51"),"gh"),
       lambda wb:cols(sheet(wb,TABS[5][2]),1,5),lambda wb:cols(sheet(wb,TABS[6][2]),2,38)]
CPTABS=[("KH CP",lambda wb:cols(sheet(wb,"Kế hoạch"),1,sheet(wb,"Kế hoạch").max_column)),("BC CP",lambda wb:bccp(sheet(wb,"TONG QUAN")))]
# BẢN VẼ THAM KHẢO: mọi file PDF trong thư mục này (kể cả thư mục con)
BANVE=r"C:\Users\Admin\OneDrive - Tan Long Group\Xuân Thảo\5. TONG HOP BOM\PDF TONG HOP"
BV_TAB="Bản vẽ tham khảo"
BV_MAX=95*1024**2              # GitHub không nhận file quá 100 MB
SO_KHO=5                       # bản vẽ chia vào các kho <tên kho web>-bv1 … -bv5
BV_KHO=950*1024**2             # mỗi trang GitHub Pages tối đa khoảng 1 GB
BV_DIR=os.path.dirname(os.path.abspath(__file__))+"-bv"
def git(d,*a,out=False):
    r=subprocess.run(["git","-C",d,*a],check=True,capture_output=out,encoding="utf-8")
    return r.stdout if out else None
def kho_web():
    url=git(HERE,"remote","get-url","origin",out=True).strip()
    m=re.search(r"github\.com[:/]([^/]+)/(.+?)(\.git)?/?$",url)
    if not m: raise ValueError(f"Không đọc được địa chỉ kho GitHub: {url}")
    return m.group(1),m.group(2)
def remote_kho(chu,kho,n): return f"https://github.com/{chu}/{kho}-bv{n}.git"
def day_kho(d,url):
    if not os.path.isdir(os.path.join(d,".git")):
        git(d,"init","-q"); git(d,"symbolic-ref","HEAD","refs/heads/main")
        git(d,"remote","add","origin",url); git(d,"config","core.autocrlf","false")
        git(d,"config","http.postBuffer","524288000")
    k=os.path.join(d,".git","index.lock")
    if os.path.exists(k): os.remove(k)
    open(os.path.join(d,".nojekyll"),"a").close()
    doi=[x[3:] for x in git(d,"status","--porcelain","-uall",out=True).splitlines()]
    # chia nhỏ mỗi đợt khoảng 150 MB để đứt mạng thì chạy lại là đẩy tiếp
    dot=[]; co=0
    def day():
        git(d,"push","--force","-u","origin","main")
    def luu():
        for i in range(0,len(dot),400): git(d,"add","-A","--",*dot[i:i+400])
        git(d,"commit","-q","-m","Cap nhat ban ve"); day()
    for p in doi:
        dot.append(p); q=os.path.join(d,p)
        co+=os.path.getsize(q) if os.path.exists(q) else 0
        if co>150*1024**2: luu(); dot=[]; co=0
    if dot: return luu()
    try:
        if not git(d,"rev-list","origin/main..main",out=True).strip(): return
    except subprocess.CalledProcessError: pass
    day()
def pdfs():
    d=sys.argv[1] if sys.argv[1:] else BANVE
    r=[os.path.join(p,f) for p,_,fs in os.walk(d) for f in fs if f.lower().endswith(".pdf") and not f.startswith("~$")]
    if not r: raise FileNotFoundError(f"Không thấy file PDF trong {d}")
    return sorted(r)
def banve(paths,data):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    # khóa riêng cố định để file không đổi thì không phải mã hóa và đẩy lên lại
    kf=os.path.join(HERE,"BANVE.key")
    if not os.path.exists(kf):
        with open(kf,"wb") as f: f.write(os.urandom(32))
    with open(kf,"rb") as f: key=f.read()
    root=sys.argv[1] if sys.argv[1:] else BANVE
    chu,kho=kho_web()
    dirs={n:os.path.join(BV_DIR,f"bv{n}") for n in range(1,SO_KHO+1)}
    for d in dirs.values(): os.makedirs(d,exist_ok=True)
    rows=[]; loi=[]; dung=dict.fromkeys(dirs,0); giu=set()
    def ma_hoa(p):
        with open(p,"rb") as f: b=f.read()
        iv=os.urandom(12)
        return iv+AESGCM(key).encrypt(iv,b,None)
    for p in sorted(paths,key=os.path.getmtime,reverse=True):
        rel=os.path.relpath(p,root)
        try:
            st=os.stat(p)
            ten=sha256(key+f"{rel}|{st.st_size}|{st.st_mtime_ns}".encode()).hexdigest()[:32]+".bin"
            n=int(ten[:8],16)%SO_KHO+1
            if st.st_size>BV_MAX or dung[n]+st.st_size>BV_KHO:
                print("KHÔNG đưa lên (quá lớn hoặc hết dung lượng):",rel); continue
            dich=os.path.join(dirs[n],ten)
            if not os.path.exists(dich):
                with open(dich+".tmp","wb") as f: f.write(ma_hoa(p))
                os.replace(dich+".tmp",dich)
            dung[n]+=st.st_size; giu.add(ten)
            rows.append([os.path.basename(p)[:-4],os.path.dirname(rel).replace("\\","/"),
                datetime.datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y"),st.st_size,f"{n}/{ten}"])
        except OSError as e: loi.append(f"{BV_TAB}, file {rel} - {e!r}")
    rows.sort(key=lambda r:(r[1].lower(),r[0].lower()))
    for n,d in dirs.items():
        if not loi:
            for x in os.listdir(d):
                if x.endswith((".bin",".tmp")) and x not in giu: os.remove(os.path.join(d,x))
        print(f"Đẩy kho bản vẽ {n}/{SO_KHO}: {dung[n]/1024**2:.0f} MB",flush=True)
        try: day_kho(d,remote_kho(chu,kho,n))
        except (subprocess.CalledProcessError,OSError) as e: loi.append(f"{BV_TAB}, chưa đẩy được kho {kho}-bv{n} - {e}")
    shutil.rmtree(os.path.join(data,"bv"),ignore_errors=True)
    print(f"Xong: {BV_TAB} ({len(rows)} file, {sum(dung.values())/1024**2:.0f} MB)")
    return {"type":"files","key":base64.b64encode(key).decode(),"rows":rows,"base":f"https://{chu.lower()}.github.io/{kho}-bv"},loi
# GIÁ TRỊ SẢN XUẤT: tự đọc 2 file MB51 (tên có chữ "con lai" và "chot", dấu hay không dấu đều được)
GT_DIR=OD+r"\Xuân Thảo\3. SAP\2. Tra Cuu Giao Dich"
GT_TAB="GT MB51"
def khong_dau(s): return "".join(c for c in unicodedata.normalize("NFD",s.lower()) if not unicodedata.combining(c))
def gt_files():
    ds=files(GT_DIR,"*.xls*"); ra=[]
    for tu in ("con lai","chot"):
        r=[x for x in ds if tu in re.sub(r"[ _.\-]+"," ",khong_dau(os.path.basename(x)))]
        if not r: raise FileNotFoundError(f"Không thấy file MB51 có chữ '{tu}' trong {GT_DIR}. Đang có: {', '.join(map(os.path.basename,ds))}")
        ra.append(max(r,key=os.path.getmtime))
    return tuple(ra)
def gt_so(v):
    if isinstance(v,(int,float)): return v
    t=str(v or "").strip(); am=t.startswith("-") or t.endswith("-"); t=t.replace("-","")
    t=t.replace(".","").replace(",",".") if t.rfind(",")>t.rfind(".") else t.replace(",","")
    try: x=float(t)
    except ValueError: x=0
    return -x if am else x
def gt_ngay(v):
    if isinstance(v,(datetime.datetime,datetime.date)): return v.strftime("%Y-%m-%d")
    m=re.match(r"(\d{1,2})[./](\d{1,2})[./](\d{4})",str(v))
    return f"{m[3]}-{m[2]:0>2}-{m[1]:0>2}" if m else str(v)[:10]
def gt_doc(path):
    wb=load(path); it=sheet(wb,wb.sheetnames[0]).iter_rows(values_only=True)
    h=[re.sub(r"[^a-z0-9]","",str(x or "").lower()) for x in next(it)]
    cot=lambda *t:next((h.index(x) for x in t if x in h),-1)
    n=cot("postingdate"); kho=cot("storagelocation","sloc"); mv=cot("movementtype","mvt")
    q=cot("quantity","qtyinunitofentry","qtyinune"); a=cot("amtinloccur","amountinlc")
    c=cot("materialdocument","matdoc"); dong=cot("materialdocitem","item"); nam=cot("materialdocumentyear")
    vl=cot("material"); ten=cot("materialdescription")
    # MB51 có thể có nhiều cột trùng tên (cột đầu trống, cột cuối mới có dữ liệu): lấy hết các cột
    cac=lambda *t:[i for i,x in enumerate(h) if x in t]
    wbs=cac("wbselement","wbs"); so=cac("salesorder","salesdocument"); soi=cac("salesorderitem","salesdocumentitem")
    thieu=[t for i,t in ((vl,"Material"),(n,"Posting Date"),(kho,"Storage location"),(mv,"Movement type"),(q,"Quantity"),(a,"Amt.in Loc.Cur.")) if i<0]
    if thieu: raise ValueError(f"{os.path.basename(path)}: thiếu cột {', '.join(thieu)}")
    so_nguyen=lambda v:str(int(v)) if isinstance(v,float) and v.is_integer() else str("" if v is None else v).strip()
    # Mã dự án: WBS Element, không có thì Sales Order / Sales order item
    lay=lambda r,ds:next((v for v in (so_nguyen(r[i]) for i in ds) if v not in ("","0")),"")
    rows=[]
    for r in it:
        r=pad(r,len(h)); m=so_nguyen(r[mv])
        if not r[n] or so_nguyen(r[kho])!="3002" or m not in ("101","102"): continue
        dau_=-1 if m=="102" else 1
        khoa=None if c<0 or dong<0 else "|".join(so_nguyen(r[i]) if i>=0 else "" for i in (c,dong,nam))
        rows.append([gt_ngay(r[n]),m,dau_*abs(gt_so(r[q])),dau_*abs(gt_so(r[a])),khoa,so_nguyen(r[vl]),str(r[ten] or "") if ten>=0 else "",lay(r,wbs) or "/".join(x for x in (lay(r,so),lay(r,soi) if lay(r,so) else "") if x)])
    print(f"  {os.path.basename(path)}: {len(rows)} dòng kho 3002 (101, 102)",flush=True)
    # báo rõ vì sao cột Mã dự án trên web bị trống
    goc=[str(x or "") for x in next(sheet(load(path),wb.sheetnames[0]).iter_rows(values_only=True))]
    for nhan,i in (("WBS Element",wbs),("Sales Order",so),("Sales order item",soi)):
        print(f"    cột {nhan}: {'CÓ ' + str(len(i)) + ' cột' if i else 'KHÔNG THẤY'}",flush=True)
    print(f"    có Mã dự án: {sum(bool(r[7]) for r in rows)}/{len(rows)} dòng",flush=True)
    if not any(r[7] for r in rows): print("    Tiêu đề cột đang có:", " | ".join(x for x in goc if x),flush=True)
    return rows
def plan():
    jobs={}; skipped=[]
    for i,(title,pat,_) in enumerate(TABS):
        jobs.setdefault(("tabs",find(pat)),[]).append(i)
    try: jobs[("dm",tuple(files(OD+r"\Nguyen Thi Loan - ĐỊNH MỨC","*")))]=[7]
    except Exception as e: skipped.append(f"Định mức - {e}")
    try: jobs[("cp",find(CP))]=[8,9]
    except Exception as e: skipped.append(f"KH CP, BC CP - {e}")
    try: jobs[("gt",gt_files())]=[10]
    except Exception as e: skipped.append(f"Giá trị sản xuất - {e}")
    return jobs,skipped
def group(title): return CA_HAI[0] if norm(title) in map(norm,TAB_QUANLY) else CA_HAI[1]
def read_accounts():
    if not os.path.exists(TK): sys.exit("Không thấy file TAIKHOAN.xlsx cạnh build.py")
    ignore_accounts()
    wb=load(TK); users={}
    for n,r in enumerate(sheet(wb,"TaiKhoan").iter_rows(min_row=2,max_col=6,values_only=True),2):
        u,ten,mk,ql,sx,khoa=[str(int(v) if isinstance(v,float) and v.is_integer() else v).strip() if v is not None else "" for v in pad(r,6)]
        if not u or norm(khoa) in (norm("Khóa"),norm("Khoá"),"x"): continue
        u=u.lower(); quyen=[g for g,x in zip(CA_HAI,(ql,sx)) if x]
        if not mk: sys.exit(f"TAIKHOAN.xlsx dòng {n}: chưa nhập mật khẩu")
        if not quyen: sys.exit(f"TAIKHOAN.xlsx dòng {n}: chưa đánh x ở Quản lý hoặc Sản xuất")
        if u in users: sys.exit(f"TAIKHOAN.xlsx dòng {n}: trùng tên đăng nhập {u}")
        users[u]=(ten or u,mk,quyen)
    if not users: sys.exit("TAIKHOAN.xlsx chưa có tài khoản nào đang mở")
    return users
# không cho git đưa file mật khẩu lên mạng
def ignore_accounts():
    p=os.path.join(HERE,".gitignore"); old=""
    if os.path.exists(p):
        with open(p,encoding="utf-8") as f: old=f.read()
    if "*TAIKHOAN*" not in old.split():
        with open(p,"a",encoding="utf-8") as f: f.write("\n*TAIKHOAN*\n")
    if "*.key" not in old.split():
        with open(p,"a",encoding="utf-8") as f: f.write("\n*.key\n")
    if "SUA_TOKEN*" not in old.split():
        with open(p,"a",encoding="utf-8") as f: f.write("\nSUA_TOKEN*\n")
# Quyền sửa Bom sản xuất và quyền chọn Bỏ qua ở Đối chiếu là riêng nhau; token GitHub để trong SUA_TOKEN.key
NGUOI_SUA="minhdang"      # sửa Công đoạn 2 ở Bom sản xuất
NGUOI_BO_QUA="xuanthao"   # chọn Bỏ qua ở cột Ghi chú (Đối chiếu)
def cau_hinh_sua():
    kf=os.path.join(HERE,"SUA.key")
    if not os.path.exists(kf):
        with open(kf,"wb") as f: f.write(os.urandom(32))
    with open(kf,"rb") as f: key=base64.b64encode(f.read()).decode()
    tp=os.path.join(HERE,"SUA_TOKEN.key"); token=""
    # Notepad hay tự thêm đuôi .txt, vẫn nhận
    if not os.path.exists(tp) and os.path.exists(tp+".txt"): tp+=".txt"
    if os.path.exists(tp):
        with open(tp,encoding="utf-8-sig") as f: token=f.read().strip()
    duoc={NGUOI_SUA,NGUOI_BO_QUA}
    if duoc and not token: print("CHƯA có SUA_TOKEN.key nên chưa ai sửa được Bom sản xuất hay chọn Bỏ qua")
    chu,kho=kho_web()
    return {"repo":f"{chu}/{kho}-sua","key":key},token,duoc
def accounts(keys,users_in):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    b64=lambda b:base64.b64encode(b).decode(); users=[]
    sua,token,duoc=cau_hinh_sua()
    for x in duoc:
        if CA_HAI[1] not in users_in.get(x,("","",[]))[2]: print(f"Tài khoản {x} chưa có, đang khóa hoặc thiếu quyền Sản xuất nên chưa sửa được")
    for u,(ten,mk,quyen) in users_in.items():
        s,iv=os.urandom(16),os.urandom(12)
        kek=pbkdf2_hmac("sha256",mk.encode(),s,200000,32)
        goi={"k":{g:b64(keys[g]) for g in quyen},"ten":ten}
        if CA_HAI[1] in quyen: goi["sua"]={**sua,**({"token":token,"cd2":u==NGUOI_SUA,"bq":u==NGUOI_BO_QUA} if token and u in duoc else {})}
        d=json.dumps(goi).encode()
        users.append({"u":sha256(u.strip().lower().encode()).hexdigest(),"s":b64(s),"iv":b64(iv),"d":b64(AESGCM(kek).encrypt(iv,d,None))})
    return users
def run(job):
    (kind,src),ids=job; out=[]; skipped=[]
    paths=[src] if isinstance(src,str) else list(src)
    ten=f"{kind}{ids[0]}"+sha256(repr(ids).encode()).hexdigest()[:6]; d=dau(paths); cu,ket=nho(ten)
    if cu==d and os.environ.get("BOQUA")=="1":
        print("Giữ nguyên:",", ".join(x[1] for x in ket),flush=True); return ket,[]
    stamp=lambda t:datetime.datetime.fromtimestamp(t).strftime("%d/%m/%Y %H:%M")
    def done(i,title,obj,mt):
        out.append((i,title,nen(obj),stamp(mt))); print("Xong:",title,flush=True)
    if kind=="tabs":
        mt=os.path.getmtime(src); wb=load(src)
        for i in ids: done(i,TABS[i][0],BUILD[i](wb),mt)
    elif kind=="dm":
        try:
            head,rows=merge(src); done(7,"Định mức",{"type":"table","head":head,"rows":rows},max(map(os.path.getmtime,src)))
        except Exception as e: skipped.append(f"Định mức - {e!r}")
    elif kind=="gt":
        try:
            ten_file=[n+os.path.basename(p) for n,p in zip(("Còn lại: ","Chốt: "),src)]
            done(10,GT_TAB,{"type":"gt","tep":[gt_doc(p) for p in src],"ten":ten_file},max(map(os.path.getmtime,src)))
        except Exception as e: skipped.append(f"Giá trị sản xuất - {e!r}")
    else:
        try:
            mt=os.path.getmtime(src); wb=load(src,False)
            for i,(title,make) in zip(ids,CPTABS):
                try: done(i,title,make(wb),mt)
                except Exception as e: skipped.append(f"{title} - {e!r}")
        except Exception as e: skipped.append(f"KH CP, BC CP - {e!r}")
    if not skipped: ghi(ten,d,out)
    elif ket:
        # đọc lỗi thì giữ bản đúng gần nhất thay vì làm mất tab
        co={x[0] for x in out}; out+=[x for x in ket if x[0] not in co]
    return out,skipped
# Giao Hàng: dòng MB51 trống KL giao thì tính = SL giao x khối lượng ở sheet Khối Lượng (kg/cái, đổi ra tấn)
def bu_khoi_luong(out):
    at={x[1]:i for i,x in enumerate(out)}
    if "Giao Hàng" not in at or "Khối lượng" not in at: return
    doc=lambda t:json.loads(gzip.decompress(out[at[t]][2]))
    gh,kl=doc("Giao Hàng"),doc("Khối lượng")
    head=[norm(" ".join(h.split())) for h in kl["head"]]
    w=next((i for i,h in enumerate(head) if "khối lượng" in h),None)
    if w is None: return print("Khối lượng: không thấy cột khối lượng, không bù được Giao Hàng")
    ma=lambda v:norm(str(v))
    can={ma(r[1]) for r in gh["rows"]}
    c=next((i for i,h in enumerate(head) if re.search(r"mã (số )?(chi tiết|ct\b)",h)),None)
    if c is None: c=max(range(len(head)),key=lambda i:sum(ma(r[i]) in can for r in kl["rows"]))
    def so(v):
        s=str(v).strip()
        if "," in s or re.fullmatch(r"-?[1-9]\d{0,2}(\.\d{3})+",s): s=s.replace(".","").replace(",",".")
        try: return float(s)
        except ValueError: return 0
    bang={}
    for r in kl["rows"]:
        if so(r[w])>0: bang.setdefault(ma(r[c]),set()).add(so(r[w]))
    he=1 if "tấn" in head[w] else 1000
    bu=0; thieu=set()
    for r in gh["rows"]:
        if r[7] or not r[4]: continue
        k=ma(r[1]); v=bang.get(k) or bang.get((re.split(r"[ _(]",k) or [k])[0])
        # một mã có nhiều khối lượng khác nhau thì không đoán
        if v and len(v)==1: r[7]=r[4]*next(iter(v))/he; bu+=1
        else: thieu.add(str(r[1]))
    i=at["Giao Hàng"]; out[i]=(out[i][0],out[i][1],nen(gh),out[i][3])
    print(f"Giao Hàng: bù khối lượng {bu} dòng từ cột '{kl['head'][w]}'")
    if thieu: print(f"Giao Hàng: {len(thieu)} mã vẫn chưa có khối lượng, ví dụ: {', '.join(sorted(thieu)[:10])}")
def signature(jobs):
    paths=[__file__,TK]+[p for _,src in jobs for p in ([src] if isinstance(src,str) else src)]
    return json.dumps([[p,os.path.getmtime(p),os.path.getsize(p)] for p in sorted(paths)])
def main():
    start=time.time()
    taikhoan=read_accounts(); jobs,skipped=plan(); data=os.path.join(HERE,"data"); mark=os.path.join(tempfile.gettempdir(),"capnhat_camau.sig")
    try: bv=pdfs()
    except Exception as e: bv=[]; skipped.append(f"{BV_TAB} - {e}")
    sig=signature(jobs)+json.dumps([[p,os.path.getmtime(p),os.path.getsize(p)] for p in bv])
    # TUDONG.bat đặt BOQUA=1: file nguồn không đổi thì không làm lại
    if os.environ.get("BOQUA")=="1" and os.path.exists(mark) and os.path.exists(os.path.join(data,"meta.json")):
        with open(mark,encoding="utf-8") as f:
            if f.read()==sig: print("Dữ liệu không đổi, bỏ qua"); return
    keys=khoa_nhom(taikhoan)
    size=lambda k:sum(map(os.path.getsize,[k[1]] if isinstance(k[1],str) else k[1]))
    work=[(k,jobs[k]) for k in sorted(jobs,key=size,reverse=True)]
    with ProcessPoolExecutor(max_workers=min(len(work),os.cpu_count() or 1,4)) as pool:
        results=list(pool.map(run,work))
    out=sorted((x for r,_ in results for x in r),key=lambda x:x[0])
    skipped+=[x for _,s in results for x in s]
    try: bu_khoi_luong(out)
    except Exception as e: print(f"Không bù được khối lượng Giao Hàng - {e!r}")
    # chỉ ghi khi mọi tab bắt buộc đã xử lý xong, tránh dữ liệu dở dang
    os.makedirs(data,exist_ok=True)
    if bv:
        d=dau(bv); cu,obj=nho("banve")
        if cu!=d or os.environ.get("BOQUA")!="1":
            obj,loi=banve(bv,data); skipped+=loi
            if not loi: ghi("banve",d,obj)
        out.append((len(out),BV_TAB,nen(obj),datetime.datetime.fromtimestamp(max(map(os.path.getmtime,bv))).strftime("%d/%m/%Y %H:%M")))
    ver=[]
    for n,(_,t,b,_) in enumerate(out):
        blob=pack(b,keys[group(t)]); ver.append(sha256(blob).hexdigest()[:16])
        with open(os.path.join(data,f"{n}.bin"),"wb") as f: f.write(blob)
    for f in glob.glob(os.path.join(glob.escape(data),"*.bin")):
        stem=os.path.basename(f)[:-4]
        if stem.isdigit() and int(stem)>=len(out): os.remove(f)
    with open(os.path.join(data,"meta.json"),"w",encoding="utf-8") as f:
        json.dump({"enc":True,"users":accounts(keys,taikhoan),"tabs":[{"title":t,"time":tm,"g":group(t),"v":v} for (_,t,_,tm),v in zip(out,ver)]},f,ensure_ascii=False)
    for x in skipped: print("BỎ QUA tab",x)
    if not skipped:
        with open(mark,"w",encoding="utf-8") as f: f.write(sig)
    elif os.path.exists(mark): os.remove(mark)
    print(f"Hoàn tất {len(out)} tab trong {time.time()-start:.1f} giây")
if __name__=="__main__":
    try: main()
    except Exception as e: sys.exit(f"LỖI: {e}")
