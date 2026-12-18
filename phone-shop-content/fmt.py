import json, sys
TIMES = [("09:00","blue"),("10:30","green"),("12:00","yellow"),("14:00","orange"),("16:00","purple"),("17:30","magenta")]
def col(h,s): return {"kind":"standard","hue":h,"shade":s}
def rules(N):
    R=[]
    R.append({"cells":[f"A3:G{N}"],"effect":{"kind":"formatWhere","allOf":[{"tested":{"kind":"sameRowInColumn","c":"H"},"condition":{"kind":"textIs","text":"โพสต์แล้ว"}}],"format":{"font":{"color":col("gray",600),"strikethrough":True}}}})
    R.append({"cells":[f"C3:C{N}"],"effect":{"kind":"formatWhere","allOf":[{"tested":{"kind":"theCellItself"},"condition":{"kind":"textIs","text":"วิดีโอ"}}],"format":{"font":{"bold":True,"color":col("red",600)}}}})
    R.append({"cells":[f"C3:C{N}"],"effect":{"kind":"formatWhere","allOf":[{"tested":{"kind":"theCellItself"},"condition":{"kind":"textIs","text":"รูป"}}],"format":{"font":{"bold":True,"color":col("blue",600)}}}})
    for t,h in TIMES:
        R.append({"cells":[f"B3:B{N}"],"effect":{"kind":"formatWhere","allOf":[{"tested":{"kind":"theCellItself"},"condition":{"kind":"textIs","text":t}}],"format":{"fillColor":col(h,300),"font":{"bold":True}}}})
    for t,h in TIMES:
        R.append({"cells":[f"A3:K{N}"],"effect":{"kind":"formatWhere","allOf":[{"tested":{"kind":"sameRowInColumn","c":"B"},"condition":{"kind":"textIs","text":t}}],"format":{"fillColor":col(h,100)}}})
    return R
def edits(sheet, days, fp):
    N = 2 + days*6
    firsts = [3+6*i for i in range(days)]
    others = [f"A{r}" for r in range(3,N+1) if r not in firsts]
    return [
      {"kind":"formatCells","sheet":sheet,"ranges":[f"A3:K{N}"],"format":{"fillColor":{"kind":"none"}}},
      {"kind":"formatCells","sheet":sheet,"ranges":[f"B3:C{N}"],"format":{"alignment":{"horizontal":"center"}}},
      {"kind":"formatCells","sheet":sheet,"ranges":[f"A{r}:K{r}" for r in firsts],"format":{"border":{"top":{"kind":"line","style":"medium","color":{"kind":"none"}}}}},
      {"kind":"formatCells","sheet":sheet,"ranges":others,"format":{"font":{"color":col("gray",400),"bold":False}}},
      {"kind":"setSheetSettings","sheet":sheet,"settings":{"lastFrozenColumn":"B"}},
      {"kind":"replaceConditionalFormats","sheet":sheet,"inPlaceOf":fp,"rules":rules(N)},
    ]
days=int(sys.argv[1]); base=int(sys.argv[2]); fp=sys.argv[3]
E=[]
for b in range(1,7): E+=edits(f"สาขา {b}",days,fp)
print(json.dumps({"kind":"applyEdits","base":base,"edits":E},ensure_ascii=False,separators=(',',':')))
