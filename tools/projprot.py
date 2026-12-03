# Re-encrypt CMG/DPB/GC in a VBA PROJECT stream for a new project ID (MS-OVBA 2.4.3)
import re
def projkey(pid): return sum(pid.encode('ascii')) & 0xFF
def decrypt(h):
    b=bytes.fromhex(h); seed=b[0]; ver=seed^b[1]; pk=seed^b[2]
    u1=pk; e1=b[2]; e2=b[1]; out=[]
    for c in b[3:]:
        d=c^((e2+u1)&0xFF); out.append(d); e2=e1; e1=c; u1=d
    ign=(seed&6)//2
    rest=bytes(out[ign:]); n=int.from_bytes(rest[:4],'little')
    return seed, bytes(out[:ign]), rest[4:4+n], pk
def encrypt(seed, ignored, data, pk):
    ver=2; venc=seed^ver; pkenc=seed^pk
    res=[seed,venc,pkenc]; u1=pk; e1=pkenc; e2=venc
    for d in ignored+len(data).to_bytes(4,'little')+data:
        c=d^((e2+u1)&0xFF); res.append(c); e2=e1; e1=c; u1=d
    return bytes(res).hex().upper()
def fix(text):
    pid=re.search(r'^ID="(\{[^}]+\})"',text,re.M).group(1); pk=projkey(pid)
    def rep(m):
        seed,ign,data,old=decrypt(m.group(2))
        return '%s="%s"'%(m.group(1),encrypt(seed,ign,data,pk))
    return re.sub(r'^(CMG|DPB|GC)="([0-9A-Fa-f]+)"',rep,text,flags=re.M), pk
