import sys; import os; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from sheetkit.model import Workbook
from sheetkit import formula as F
ok=0; bad=0
def chk(label, got, exp):
    global ok,bad
    if got==exp: ok+=1
    else: bad+=1; print("FAIL",label,"got",got,"expected",exp)
wb=Workbook(); S="Sheet1"
data=[("Name","City","Sales"),("Ann","Köln",30),("bob","Bonn",10),("Cid","Köln",20),("Ann","Köln",30),("Dee","Essen",5)]
items=[]
for r,row in enumerate(data):
    for c,v in enumerate(row): items.append((r,c,str(v)))
wb.set_values(S,items)
def grid(r,c,h,w): return [[wb.cell_value(S,r+i,c+j) for j in range(w)] for i in range(h)]
wb.set_values(S,[(0,5,'=SEQUENCE(3,2,10,5)')])
chk("SEQUENCE",grid(0,5,3,2),[[10,15],[20,25],[30,35]])
chk("SEQUENCE display",wb.display(S,2,6)[0],"35")
wb.set_values(S,[(10,0,'=FILTER(A2:C6,B2:B6="Köln")')])
chk("FILTER",grid(10,0,4,3),[["Ann","Köln",30],["Cid","Köln",20],["Ann","Köln",30],[None,None,None]])
wb.set_values(S,[(20,0,'=FILTER(A2:A6,C2:C6>100,"none")')]); chk("FILTER if_empty",wb.cell_value(S,20,0),"none")
wb.set_values(S,[(21,0,'=FILTER(A2:A6,C2:C6>100)')]); chk("FILTER empty CALC",wb.cell_value(S,21,0),F.CALC)
wb.set_values(S,[(30,0,'=SORT(A2:C6,3,-1)')])
chk("SORT desc",[r[2] for r in grid(30,0,5,3)],[30,30,20,10,5])
wb.set_values(S,[(40,0,'=SORT(A2:A6)')]); chk("SORT text case-insens",[r[0] for r in grid(40,0,5,1)],["Ann","Ann","bob","Cid","Dee"])
wb.set_values(S,[(50,0,'=SORTBY(A2:A6,C2:C6,1)')]); chk("SORTBY",[r[0] for r in grid(50,0,5,1)],["Dee","bob","Cid","Ann","Ann"])
wb.set_values(S,[(60,0,'=UNIQUE(B2:B6)')]); chk("UNIQUE",[r[0] for r in grid(60,0,4,1)],["Köln","Bonn","Essen",None])
wb.set_values(S,[(70,0,'=UNIQUE(A2:A6,FALSE,TRUE)')]); chk("UNIQUE once",[r[0] for r in grid(70,0,4,1)],["bob","Cid","Dee",None])
wb.set_values(S,[(80,0,'=LET(x,5,y,x*2,x+y)')]); chk("LET",wb.cell_value(S,80,0),15)
wb.set_values(S,[(81,0,'=LET(s,C2:C6,SUM(s)/COUNT(s))')]); chk("LET range",wb.cell_value(S,81,0),19)
wb.set_values(S,[(82,0,'=LET(k,"Köln",ROWS(FILTER(A2:A6,B2:B6=k)))')]); chk("LET+FILTER",wb.cell_value(S,82,0),3)
wb.set_values(S,[(83,0,'=SUM(SEQUENCE(100))')]); chk("SUM(SEQUENCE)",wb.cell_value(S,83,0),5050)
# spill blocked
wb.set_values(S,[(91,0,'x'),(90,0,'=SEQUENCE(3)')]); chk("SPILL blocked",wb.cell_value(S,90,0),F.SPILL)
wb.set_values(S,[(91,0,'')]); chk("SPILL clears",grid(90,0,3,1),[[1],[2],[3]])
# referencing spilled cells and whole column
wb.set_values(S,[(0,10,'=SEQUENCE(4)'),(0,11,'=SUM(K:K)'),(0,12,'=K3*10')])
chk("whole column over spill",wb.cell_value(S,0,11),10); chk("ref spilled cell",wb.cell_value(S,0,12),30)
chk("spill_cells", len(wb.spill_cells(S))>10, True)
chk("anchor of spilled",wb.spill_anchor(S,2,10),(0,10))
r=wb.cell_value  # RANDARRAY
wb.set_values(S,[(100,0,'=RANDARRAY(2,2,1,6,TRUE)')]); vals=[v for row in grid(100,0,2,2) for v in row]; chk("RANDARRAY", all(1<=v<=6 and v==int(v) for v in vals), True)
# old formulas unchanged: range without dyn fn = top-left only
wb.set_values(S,[(110,0,'=C2:C4*2')]); chk("no spill for plain ranges",grid(110,0,2,1),[[60],[None]])
print("arrays", ok, "/", ok+bad)
sys.exit(1 if bad else 0)
