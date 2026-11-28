import sys
a=[l.strip().lstrip('\ufeff').replace(',','.').split(';') for l in open(sys.argv[1],encoding='utf-8-sig') if l.strip()]
b=[l.strip().split(';') for l in open(sys.argv[2],encoding='utf8') if l.strip()]
bad=0
for ra,rb in zip(a,b):
    for x,y in zip(ra,rb):
        try:
            if abs(float(x)-float(y))>1e-6*max(1,abs(float(y))): bad+=1; print('DIFF',ra[0],x,y)
        except ValueError:
            if x!=y: bad+=1; print('DIFF',ra[0],x,y)
print('rows',len(a),len(b),'diffs',bad)
