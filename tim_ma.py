# Cách dùng: python tim_ma.py HAD754199
import sys,glob,os,openpyxl
import build
ma=sys.argv[1].strip().lower(); sys.argv=sys.argv[:1]
tong=0
for p in build.files(build.OD+r"\Nguyen Thi Loan - ĐỊNH MỨC","*"):
    for ws in openpyxl.load_workbook(p,read_only=True,data_only=True).worksheets:
        ws.reset_dimensions()
        for n,r in enumerate(ws.iter_rows(values_only=True),1):
            if any(ma in str(v).lower() for v in r if v is not None):
                tong+=1; print(f"{os.path.basename(p)} | sheet {ws.title} ({ws.sheet_state}) | dòng {n}")
print("Tổng số dòng tìm thấy:",tong)
