"""Bounded, read-only CFB/HWP 5 text-record extractor. No macros or external execution.
Text inventory, not a layout renderer; tables, controls and visual objects require review.
본 제품은 한글과컴퓨터의 한글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.
"""
import struct,zlib
from pathlib import Path
FREE=0xffffffff; END=0xfffffffe; FAT=0xfffffffd; DIF=0xfffffffc; MAX=128*1024*1024

def require(ok,msg):
 if not ok:raise ValueError(msg)
class CFB:
 def __init__(self,data):
  self.d=data;require(len(data)>=512 and len(data)<=MAX and data[:8]==bytes.fromhex('d0cf11e0a1b11ae1'),'not supported CFB')
  self.major=struct.unpack_from('<H',data,26)[0];require(self.major in (3,4) and data[28:30]==b'\xfe\xff','invalid CFB version/byte order');shift,mini=struct.unpack_from('<HH',data,30);require(shift==(9 if self.major==3 else 12) and mini==6,'unsupported sector size');self.ss=1<<shift;self.ms=64;require(len(data)%self.ss==0,'truncated CFB');self.n=len(data)//self.ss-1
  ndir,nfat,firstdir,_,cut,firstmini,nmini,firstdif,ndif=struct.unpack_from('<9I',data,40);require(cut==4096 and nfat<=self.n and ndif<=self.n and nmini<=self.n,'invalid CFB counts');self.cut=cut
  ids=[x for x in struct.unpack_from('<109I',data,76) if x!=FREE];seen=set();cur=firstdif
  for _ in range(ndif):
   require(cur not in seen,'DIFAT cycle');seen.add(cur);v=self.words(self.sector(cur));ids.extend(x for x in v[:-1] if x!=FREE);cur=v[-1]
  require(len(ids)==nfat and len(set(ids))==nfat,'invalid FAT inventory');self.fat=[]
  for i in ids:self.fat.extend(self.words(self.sector(i)))
  dr=self.read(firstdir,self.fat,self.ss,self.sector);require(len(dr)%128==0,'invalid directory');self.entries=[]
  for p in range(0,len(dr),128):
   e=dr[p:p+128];ln=struct.unpack_from('<H',e,64)[0];typ=e[66];left,right,child=struct.unpack_from('<III',e,68);st=struct.unpack_from('<I',e,116)[0];size=struct.unpack_from('<Q',e,120)[0];require(not typ or (2<=ln<=64 and ln%2==0),'invalid entry name');name=e[:max(0,ln-2)].decode('utf-16le','strict') if typ else '';self.entries.append((name,typ,left,right,child,st,size))
  require(self.entries and self.entries[0][1]==5,'root directory missing');self.mfat=[]
  if nmini:
   raw=self.read(firstmini,self.fat,self.ss,self.sector);require(len(raw)==nmini*self.ss,'miniFAT length mismatch');self.mfat=self.words(raw)
  root=self.entries[0];self.mini=self.read(root[5],self.fat,self.ss,self.sector,root[6]) if root[6] else b'';self.paths={};visited=set()
  def walk(i,prefix,depth=0):
   if i==FREE:return
   require(depth<128 and 0<=i<len(self.entries) and i not in visited,'invalid/cyclic directory tree');visited.add(i);name,typ,l,r,c,st,size=self.entries[i];require(typ in (1,2) and '/' not in name and '\\' not in name,'invalid directory entry');walk(l,prefix,depth+1);path=prefix+name;require(path not in self.paths,'duplicate stream');self.paths[path]=(typ,st,size)
   if typ==1:walk(c,path+'/',depth+1)
   walk(r,prefix,depth+1)
  walk(root[4],'')
 def words(self,b):return list(struct.unpack('<'+str(len(b)//4)+'I',b))
 def sector(self,i):
  require(0<=i<self.n,'sector outside CFB');return self.d[(i+1)*self.ss:(i+2)*self.ss]
 def mini_sector(self,i):
  require(0<=i and (i+1)*self.ms<=len(self.mini),'mini sector outside root');return self.mini[i*self.ms:(i+1)*self.ms]
 def read(self,start,table,unit,get,size=None):
  require(size is None or 0<=size<=MAX,'stream too large');cur=start;seen=set();out=bytearray()
  while cur!=END:
   require(0<=cur<len(table) and cur not in seen and len(out)+unit<=MAX,'invalid/cyclic sector chain');seen.add(cur);out.extend(get(cur));cur=table[cur]
  if size is not None:require(len(out)>=size and len(out)-size<unit,'stream size mismatch');return bytes(out[:size])
  return bytes(out)
 def stream(self,path):
  typ,st,size=self.paths[path];require(typ==2,'not a stream')
  if not size:return b''
  return self.read(st,self.mfat,self.ms,self.mini_sector,size) if size<self.cut else self.read(st,self.fat,self.ss,self.sector,size)

def decompress(raw):
 z=zlib.decompressobj(-15);out=z.decompress(raw,MAX+1);require(len(out)<=MAX and z.eof and not z.unconsumed_tail,'invalid or oversized compressed HWP stream')
 # Real Hancom files may append a gzip-style CRC32 and ISIZE footer after raw DEFLATE.
 if z.unused_data:
  require(len(z.unused_data)==8 and struct.unpack('<II',z.unused_data)==(zlib.crc32(out)&0xffffffff,len(out)&0xffffffff),'invalid compressed HWP checksum/size footer')
 return out

def records(raw):
 p=0;n=0
 while p<len(raw):
  require(len(raw)-p>=4,'truncated HWP record header');h=struct.unpack_from('<I',raw,p)[0];p+=4;tag=h&1023;level=(h>>10)&1023;size=h>>20
  if size==4095:require(len(raw)-p>=4,'truncated extended size');size=struct.unpack_from('<I',raw,p)[0];p+=4
  require(size<=len(raw)-p,'truncated HWP record');n+=1;require(n<=2_000_000,'record limit exceeded');yield n,tag,level,raw[p:p+size];p+=size

def text_record(b):
 require(len(b)%2==0,'odd UTF-16 HWP text');words=struct.unpack('<'+str(len(b)//2)+'H',b);out=[];controls=[];i=0
 # HWP inline and extended controls occupy eight UTF-16 code units.
 wide={1,2,3,4,5,6,7,8,9,11,12,14,15,16,17,18,19,20,21,22,23}
 while i<len(words):
  x=words[i]
  if x in wide:
   require(i+8<=len(words) and words[i+7]==x,'truncated/malformed inline control');controls.append(x);out.append(9 if x==9 else 32);i+=8
  elif x<32:
   if x in (10,13):out.append(10)
   elif x==24:out.append(45);controls.append(x)
   elif x in (30,31):out.append(32);controls.append(x)
   else:controls.append(x)
   i+=1
  else:out.append(x);i+=1
 return struct.pack('<'+str(len(out))+'H',*out).decode('utf-16le','strict'),controls

def extract(path):
 p=Path(path);require(p.stat().st_size<=MAX,'HWP file too large');c=CFB(p.read_bytes());h=c.stream('FileHeader');require(len(h)>=40 and h[:17]==b'HWP Document File','not HWP 5');version=struct.unpack_from('<I',h,32)[0];require(version>>24==5,'unsupported HWP version');flags=struct.unpack_from('<I',h,36)[0];require(not flags & ((1<<1)|(1<<2)|(1<<4)|(1<<8)|(1<<10)),'protected/distribution/DRM HWP unsupported');compressed=bool(flags&1)
 import re
 names=sorted((n for n in c.paths if re.fullmatch(r'BodyText/Section\d+',n)),key=lambda n:int(n.split('Section')[-1]));require(names,'HWP BodyText sections missing');require([int(n.split('Section')[-1]) for n in names]==list(range(len(names))),'missing HWP section');out=[];total=0
 for name in names:
  raw=c.stream(name);raw=decompress(raw) if compressed else raw;total+=len(raw);require(total<=MAX,'HWP expanded size limit');cnt=0
  for idx,tag,level,b in records(raw):
   if tag==67:
    t,ctl=text_record(b);cnt+=1
    if t.strip():out.append({'locator':f'{name}:record:{idx}','text':t,'kind':'text','review_required':bool(ctl)})
   elif tag not in (66,68,69,70):out.append({'locator':f'{name}:record:{idx}:tag:{tag}','text':'','kind':'structure','review_required':True})
  require(cnt,'section contains no paragraph text records');out.append({'locator':name+':layout-review','text':'','kind':'visual','review_required':True})
 for n in sorted(c.paths):
  if n.startswith(('BinData/','Scripts/','DocOptions/','DocHistory/','XMLTemplate/')) or n.startswith('\x05') or n=='DocInfo':out.append({'locator':n,'text':'','kind':'embedded_or_metadata','review_required':True})
 return out
