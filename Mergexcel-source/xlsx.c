/* Minimal XLSX reader/writer for BrewStock Mergexcel (C99, zlib) */
#include <stdlib.h>
#include <string.h>
#include <stdio.h>
#include <zlib.h>
#include "xlsx.h"

/* ---------- string builder ---------- */
void sb_add(SB *b, const char *s, size_t n){
  if(b->n+n+1>b->cap){ size_t c=b->cap?b->cap:1024; while(c<b->n+n+1)c*=2; b->p=realloc(b->p,c); b->cap=c; }
  memcpy(b->p+b->n,s,n); b->n+=n; b->p[b->n]=0;
}
void sb_s(SB *b, const char *s){ sb_add(b,s,strlen(s)); }
void sb_i(SB *b, long v){ char t[32]; sprintf(t,"%ld",v); sb_s(b,t); }
static void sb_xml(SB *b, const char *s){
  for(;*s;s++){ unsigned char c=(unsigned char)*s;
    if(c=='&')sb_s(b,"&amp;"); else if(c=='<')sb_s(b,"&lt;"); else if(c=='>')sb_s(b,"&gt;");
    else if(c=='"')sb_s(b,"&quot;");
    else if(c<0x20 && c!='\t' && c!='\n' && c!='\r') ; /* invalid in XML */
    else sb_add(b,s,1); }
}

/* ---------- zip read ---------- */
static unsigned u16(const unsigned char*p){return p[0]|(p[1]<<8);}
static unsigned long u32(const unsigned char*p){return (unsigned long)p[0]|((unsigned long)p[1]<<8)|((unsigned long)p[2]<<16)|((unsigned long)p[3]<<24);}

/* returns malloc'd, NUL-terminated content of entry or NULL */
static char *zip_get(const unsigned char *z, size_t n, const char *name){
  size_t i, eocd=(size_t)-1; size_t lim = n>65557? n-65557:0;
  if(n<22) return NULL;
  for(i=n-22;;i--){ if(u32(z+i)==0x06054b50UL){eocd=i;break;} if(i==lim)break; }
  if(eocd==(size_t)-1) return NULL;
  { unsigned cnt=u16(z+eocd+10); size_t off=u32(z+eocd+16); unsigned k;
    for(k=0;k<cnt;k++){
      if(off+46>n || u32(z+off)!=0x02014b50UL) return NULL;
      { unsigned meth=u16(z+off+10); unsigned long cs=u32(z+off+20), us=u32(z+off+24);
        unsigned nl=u16(z+off+28), xl=u16(z+off+30), cl=u16(z+off+32); size_t lo=u32(z+off+42);
        const char *nm=(const char*)z+off+46;
        int match = strlen(name)==nl && memcmp(nm,name,nl)==0;
        if(!match && nl==strlen(name)){ /* case-insensitive fallback */
          unsigned j; match=1; for(j=0;j<nl;j++){ char a=nm[j],b=name[j]; if(a>='A'&&a<='Z')a+=32; if(b>='A'&&b<='Z')b+=32; if(a=='\\')a='/'; if(a!=b){match=0;break;} } }
        if(match){
          size_t d; char *out;
          if(lo+30>n || u32(z+lo)!=0x04034b50UL) return NULL;
          d = lo+30+u16(z+lo+26)+u16(z+lo+28);
          if(d+cs>n) return NULL;
          out=malloc(us+1); if(!out) return NULL;
          if(meth==0){ if(cs!=us){free(out);return NULL;} memcpy(out,z+d,us); }
          else if(meth==8){ z_stream s; int r; memset(&s,0,sizeof s);
            if(inflateInit2(&s,-15)!=Z_OK){free(out);return NULL;}
            s.next_in=(Bytef*)(z+d); s.avail_in=cs; s.next_out=(Bytef*)out; s.avail_out=us;
            r=inflate(&s,Z_FINISH); inflateEnd(&s);
            if(r!=Z_STREAM_END){free(out);return NULL;} }
          else { free(out); return NULL; }
          out[us]=0; return out;
        }
        off += 46+nl+xl+cl;
      }
    }
  }
  return NULL;
}

/* ---------- xml helpers ---------- */
static int is_bound(char c){ return c==' '||c=='>'||c=='/'||c=='\t'||c=='\r'||c=='\n'; }
/* p points at '<'. checks element name (ignoring any ns prefix like x:) */
static int el_is(const char *p, const char *name){
  const char *q=p+1, *colon; size_t l=strlen(name);
  colon=q; while(*colon && !is_bound(*colon) && *colon!=':') colon++;
  if(*colon==':') q=colon+1;
  return strncmp(q,name,l)==0 && is_bound(q[l]);
}
static int el_close_is(const char *p, const char *name){ /* "</name>" */
  const char *q=p+2, *colon; size_t l=strlen(name);
  if(p[1]!='/') return 0;
  colon=q; while(*colon && *colon!='>' && *colon!=':') colon++;
  if(*colon==':') q=colon+1;
  return strncmp(q,name,l)==0 && (q[l]=='>'||q[l]==' ');
}
static const char *tag_end(const char *p){ while(*p && *p!='>') p++; return p; }
static int self_closing(const char *gt){ return gt[-1]=='/'; }
/* get attribute value of start tag at p (until '>'), copy into out */
static int get_attr(const char *p, const char *attr, char *out, size_t outn){
  const char *e=tag_end(p), *q=p; size_t l=strlen(attr);
  while(q<e){
    q=strstr(q,attr); if(!q||q>=e) return 0;
    if(is_bound(q[-1]) && (q[l]=='='||q[l]==' ')){
      const char *v=q+l; char quote; size_t k=0;
      while(*v==' '||*v=='=') v++;
      quote=*v; if(quote!='"'&&quote!='\'') return 0; v++;
      while(*v && *v!=quote && k+1<outn) out[k++]=*v++;
      out[k]=0; return 1;
    }
    q+=l;
  }
  return 0;
}
static void put_utf8(SB *b, unsigned long cp){
  char t[4]; size_t n;
  if(cp<0x80){t[0]=(char)cp;n=1;}
  else if(cp<0x800){t[0]=(char)(0xC0|(cp>>6));t[1]=(char)(0x80|(cp&63));n=2;}
  else if(cp<0x10000){t[0]=(char)(0xE0|(cp>>12));t[1]=(char)(0x80|((cp>>6)&63));t[2]=(char)(0x80|(cp&63));n=3;}
  else {t[0]=(char)(0xF0|(cp>>18));t[1]=(char)(0x80|((cp>>12)&63));t[2]=(char)(0x80|((cp>>6)&63));t[3]=(char)(0x80|(cp&63));n=4;}
  sb_add(b,t,n);
}
/* append decoded text from [s,e) */
static void text_dec(SB *b, const char *s, const char *e){
  while(s<e){
    if(*s=='&'){
      const char *semi=s; while(semi<e && *semi!=';' && semi-s<12) semi++;
      if(semi<e && *semi==';'){
        size_t l=semi-s-1; const char *n=s+1;
        if(l==3&&!strncmp(n,"amp",3)) sb_s(b,"&");
        else if(l==2&&!strncmp(n,"lt",2)) sb_s(b,"<");
        else if(l==2&&!strncmp(n,"gt",2)) sb_s(b,">");
        else if(l==4&&!strncmp(n,"quot",4)) sb_s(b,"\"");
        else if(l==4&&!strncmp(n,"apos",4)) sb_s(b,"'");
        else if(n[0]=='#'){ unsigned long cp = (n[1]=='x'||n[1]=='X')? strtoul(n+2,NULL,16) : strtoul(n+1,NULL,10); put_utf8(b,cp); }
        else sb_add(b,s,semi-s+1);
        s=semi+1; continue;
      }
    }
    sb_add(b,s,1); s++;
  }
}
/* collect text of all <t> children inside [p,end), skipping <rPh> */
static char *collect_t(const char *p, const char *end){
  SB b={0}; sb_add(&b,"",0);
  while(p<end){
    const char *lt=strchr(p,'<'); const char *gt;
    if(!lt||lt>=end) break;
    if(el_is(lt,"rPh")){ const char *c=strstr(lt,"rPh>"); if(!c||c>end) break; /* skip to closing */
      { const char *x=lt; while((x=strstr(x+1,"</"))&&x<end){ if(el_close_is(x,"rPh")) break; } if(!x||x>=end) break; p=tag_end(x)+1; continue; } }
    gt=tag_end(lt); if(!*gt) break;
    if(el_is(lt,"t") && !self_closing(gt)){
      const char *x=gt+1, *c=x;
      while((c=strstr(c,"</"))&&!el_close_is(c,"t")) c++;
      if(!c||c>end) break;
      text_dec(&b,x,c); p=tag_end(c)+1; continue;
    }
    p=gt+1;
  }
  return b.p;
}

/* ---------- sheet model ---------- */
typedef struct { long row; int col; char *v; int num; } Cell;
typedef struct { Cell *c; size_t n,cap; } Cells;

static void cells_add(Cells *cs,long row,int col,char *v,int num){
  if(cs->n==cs->cap){cs->cap=cs->cap?cs->cap*2:1024; cs->c=realloc(cs->c,cs->cap*sizeof(Cell));}
  cs->c[cs->n].row=row; cs->c[cs->n].col=col; cs->c[cs->n].v=v; cs->c[cs->n].num=num; cs->n++;
}

static void parse_ref(const char *r,long *row,int *col){
  int c=0; long rw=0;
  while((*r>='A'&&*r<='Z')||(*r>='a'&&*r<='z')){ c=c*26+((*r&~32)-'A'+1); r++; }
  while(*r>='0'&&*r<='9'){ rw=rw*10+(*r-'0'); r++; }
  *col=c-1; *row=rw;
}

static void trim(char *s){
  char *a=s, *e;
  for(;;){ if(*a==' '||*a=='\t'||*a=='\r'||*a=='\n') a++; else if((unsigned char)a[0]==0xC2&&(unsigned char)a[1]==0xA0) a+=2; else break; }
  if(a!=s) memmove(s,a,strlen(a)+1);
  e=s+strlen(s);
  while(e>s){ if(e[-1]==' '||e[-1]=='\t'||e[-1]=='\r'||e[-1]=='\n') e--; else if(e-s>=2&&(unsigned char)e[-2]==0xC2&&(unsigned char)e[-1]==0xA0) e-=2; else break; }
  *e=0;
}

static int ieq_ascii(const char *a,const char *b){
  for(;*a&&*b;a++,b++){ char x=*a,y=*b; if(x>='a'&&x<='z')x-=32; if(y>='a'&&y<='z')y-=32; if(x!=y) return 0; }
  return *a==*b;
}

static char *xstrdup(const char *s){ size_t l=strlen(s); char *d=malloc(l+1); memcpy(d,s,l+1); return d; }

int xlsx_read(const unsigned char *z, size_t n, Row **rows_out, int *nrows_out, const char **err){
  char *wb=NULL,*rels=NULL,*sst_xml=NULL,*sheet=NULL; char **sst=NULL; size_t nsst=0;
  char path[512]="xl/worksheets/sheet1.xml";
  Cells cs={0}; const char *p; long currow=0; int curcol=-1; size_t i;
  long hrow=-1; int cid=-1,cdesc=-1,catof=-1,cret=-1;
  Row *rows=NULL; int nrows=0, caprows=0;
  *err=NULL;

  wb=zip_get(z,n,"xl/workbook.xml");
  if(!wb){ *err="δεν είναι έγκυρο αρχείο .xlsx"; return 0; }
  rels=zip_get(z,n,"xl/_rels/workbook.xml.rels");
  if(rels){
    char rid[64]="";
    for(p=wb;(p=strchr(p,'<'));p++) if(el_is(p,"sheet")){ get_attr(p,"r:id",rid,sizeof rid); break; }
    if(rid[0]) for(p=rels;(p=strchr(p,'<'));p++) if(el_is(p,"Relationship")){
      char id[64],tg[400];
      if(get_attr(p,"Id",id,sizeof id)&&!strcmp(id,rid)&&get_attr(p,"Target",tg,sizeof tg)){
        if(tg[0]=='/') snprintf(path,sizeof path,"%s",tg+1); else snprintf(path,sizeof path,"xl/%s",tg);
        break; } }
  }
  sst_xml=zip_get(z,n,"xl/sharedStrings.xml");
  if(sst_xml){
    size_t cap=0;
    for(p=sst_xml;(p=strchr(p,'<'));){
      if(el_is(p,"si")){
        const char *gt=tag_end(p), *e; char *s;
        if(self_closing(gt)){ s=xstrdup(""); e=gt; }
        else { e=gt; while((e=strstr(e,"</"))&&!el_close_is(e,"si")) e++; if(!e) break; s=collect_t(gt+1,e); }
        if(nsst==cap){cap=cap?cap*2:256; sst=realloc(sst,cap*sizeof(char*));}
        sst[nsst++]=s; p=e+1;
      } else p++;
    }
  }
  sheet=zip_get(z,n,path);
  if(!sheet){ *err="δεν βρέθηκε το φύλλο μέσα στο αρχείο"; goto fail; }
  for(p=sheet;(p=strchr(p,'<'));){
    if(el_is(p,"row")){ char r[32]; currow = get_attr(p,"r",r,sizeof r)? atol(r) : currow+1; curcol=-1; p++; continue; }
    if(el_is(p,"c")){
      char r[32]="", t[16]="n"; const char *gt=tag_end(p); long rw=currow; int col=curcol+1;
      if(get_attr(p,"r",r,sizeof r)) parse_ref(r,&rw,&col);
      get_attr(p,"t",t,sizeof t);
      curcol=col;
      if(self_closing(gt)){ p=gt+1; continue; }
      { const char *e=gt; char *val=NULL; int num=0;
        while((e=strstr(e,"</"))&&!el_close_is(e,"c")) e++;
        if(!e) break;
        if(!strcmp(t,"inlineStr")){ val=collect_t(gt+1,e); }
        else { const char *v=gt+1;
          while((v=strchr(v,'<'))&&v<e&&!el_is(v,"v")) v++;
          if(v&&v<e){ const char *vg=tag_end(v);
            if(!self_closing(vg)){ const char *ve=strstr(vg,"</"); SB b={0}; sb_add(&b,"",0); if(ve&&ve<=e) text_dec(&b,vg+1,ve); val=b.p; } } 
          if(val && !strcmp(t,"s")){ long k=atol(val); free(val); val = (k>=0 && (size_t)k<nsst)? xstrdup(sst[k]) : xstrdup(""); }
          else if(val && (!strcmp(t,"n")||t[0]==0)) num=1;
        }
        if(val){ trim(val); if(val[0]) cells_add(&cs,rw,col,val,num); else free(val); }
        p=e+1; continue;
      }
    }
    p++;
  }
  /* header */
  for(i=0;i<cs.n;i++) if(cs.c[i].row<=30 && ieq_ascii(cs.c[i].v,"ID")){ hrow=cs.c[i].row; break; }
  if(hrow<0){ *err="δεν βρέθηκε στήλη ID"; goto fail; }
  for(i=0;i<cs.n;i++) if(cs.c[i].row==hrow){
    const char *v=cs.c[i].v;
    if(ieq_ascii(v,"ID")&&cid<0) cid=cs.c[i].col;
    else if(!strcmp(v,"ΠΕΡΙΓΡΑΦΗ")&&cdesc<0) cdesc=cs.c[i].col;
    else if(!strcmp(v,"ΑΤΟΦΙΕΣ")&&catof<0) catof=cs.c[i].col;
    else if(!strcmp(v,"ΡΕΤΑΛΙΑ")&&cret<0) cret=cs.c[i].col;
  }
  if(catof<0||cret<0){ *err="δεν βρέθηκαν οι στήλες ΑΤΟΦΙΕΣ και ΡΕΤΑΛΙΑ"; goto fail; }
  { long cur=-1; Row rw; memset(&rw,0,sizeof rw);
    for(i=0;i<=cs.n;i++){
      if(i==cs.n || cs.c[i].row!=cur){
        if(cur>hrow && rw.id.s){
          if(nrows==caprows){caprows=caprows?caprows*2:512; rows=realloc(rows,caprows*sizeof(Row));}
          if(!rw.desc.s) rw.desc.s=xstrdup("");
          rows[nrows++]=rw;
        } else { free(rw.id.s); free(rw.desc.s); free(rw.a.s); free(rw.r.s); }
        memset(&rw,0,sizeof rw);
        if(i==cs.n) break;
        cur=cs.c[i].row;
      }
      if(cur<=hrow) continue;
      { Cell *c=&cs.c[i]; Val *dst=NULL;
        if(c->col==cid) dst=&rw.id; else if(c->col==cdesc) dst=&rw.desc; else if(c->col==catof) dst=&rw.a; else if(c->col==cret) dst=&rw.r;
        if(dst && !dst->s){ dst->s=xstrdup(c->v); dst->num=c->num; } }
    }
  }
  for(i=0;i<cs.n;i++) free(cs.c[i].v); free(cs.c);
  for(i=0;i<nsst;i++) free(sst[i]); free(sst);
  free(wb); free(rels); free(sst_xml); free(sheet);
  *rows_out=rows; *nrows_out=nrows; return 1;
fail:
  for(i=0;i<cs.n;i++) free(cs.c[i].v); free(cs.c);
  for(i=0;i<nsst;i++) free(sst[i]); free(sst);
  free(wb); free(rels); free(sst_xml); free(sheet);
  return 0;
}

void rows_free(Row *r,int n){ int i; for(i=0;i<n;i++){ free(r[i].id.s); free(r[i].desc.s); free(r[i].a.s); free(r[i].r.s);} free(r); }

/* ---------- writer ---------- */
typedef struct { const char *name; SB data; unsigned long crc; unsigned long off; } ZEnt;

static void w16(SB *b,unsigned v){ char t[2]={(char)(v&255),(char)(v>>8)}; sb_add(b,t,2); }
static void w32(SB *b,unsigned long v){ char t[4]={(char)(v&255),(char)((v>>8)&255),(char)((v>>16)&255),(char)((v>>24)&255)}; sb_add(b,t,4); }

static void colname(int c,char *out){ char t[8]; int k=0,i; c++; while(c>0){ int m=(c-1)%26; t[k++]=(char)('A'+m); c=(c-1)/26; } for(i=0;i<k;i++) out[i]=t[k-1-i]; out[k]=0; }

static void cell(SB *s,int col,long row,const Val *v,int style){
  char ref[16]; if(!v||!v->s||!v->s[0]) return;
  colname(col,ref); sprintf(ref+strlen(ref),"%ld",row);
  sb_s(s,"<c r=\""); sb_s(s,ref); sb_s(s,"\"");
  if(style){ sb_s(s," s=\""); sb_i(s,style); sb_s(s,"\""); }
  if(v->num){ sb_s(s,"><v>"); sb_xml(s,v->s); sb_s(s,"</v></c>"); }
  else { sb_s(s," t=\"inlineStr\"><is><t xml:space=\"preserve\">"); sb_xml(s,v->s); sb_s(s,"</t></is></c>"); }
}

int xlsx_write(const char *sheetname, int ncols, const char **headers, const int *widths,
               int nrows, const Val *cells /* nrows*ncols */, SB *out){
  ZEnt e[6]; int ne=0,i,j; SB cd={0}; unsigned long cdoff; char last[16];
  const char *XH="<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
  memset(e,0,sizeof e);
  e[0].name="[Content_Types].xml"; sb_s(&e[0].data,XH); sb_s(&e[0].data,
    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
    "</Types>");
  e[1].name="_rels/.rels"; sb_s(&e[1].data,XH); sb_s(&e[1].data,
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
    "</Relationships>");
  colname(ncols-1,last);
  e[2].name="xl/workbook.xml"; sb_s(&e[2].data,XH); sb_s(&e[2].data,
    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
    "<bookViews><workbookView/></bookViews><sheets><sheet name=\""); sb_xml(&e[2].data,sheetname);
  sb_s(&e[2].data,"\" sheetId=\"1\" r:id=\"rId1\"/></sheets><definedNames><definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">'");
  sb_xml(&e[2].data,sheetname); sb_s(&e[2].data,"'!$A$1:$"); sb_s(&e[2].data,last); sb_s(&e[2].data,"$"); sb_i(&e[2].data,nrows+1);
  sb_s(&e[2].data,"</definedName></definedNames></workbook>");
  e[3].name="xl/_rels/workbook.xml.rels"; sb_s(&e[3].data,XH); sb_s(&e[3].data,
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
    "</Relationships>");
  e[4].name="xl/styles.xml"; sb_s(&e[4].data,XH); sb_s(&e[4].data,
    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
    "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts>"
    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
    "<cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/></cellXfs>"
    "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
    "</styleSheet>");
  { SB *s=&e[5].data; e[5].name="xl/worksheets/sheet1.xml"; sb_s(s,XH);
    sb_s(s,"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
    sb_s(s,"<dimension ref=\"A1:"); sb_s(s,last); sb_i(s,nrows+1); sb_s(s,"\"/>");
    sb_s(s,"<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>");
    sb_s(s,"<sheetFormatPr defaultRowHeight=\"15\"/><cols>");
    for(j=0;j<ncols;j++){ sb_s(s,"<col min=\""); sb_i(s,j+1); sb_s(s,"\" max=\""); sb_i(s,j+1); sb_s(s,"\" width=\""); sb_i(s,widths[j]); sb_s(s,"\" customWidth=\"1\"/>"); }
    sb_s(s,"</cols><sheetData><row r=\"1\">");
    for(j=0;j<ncols;j++){ Val v; v.s=(char*)headers[j]; v.num=0; cell(s,j,1,&v,1); }
    sb_s(s,"</row>");
    for(i=0;i<nrows;i++){ sb_s(s,"<row r=\""); sb_i(s,i+2); sb_s(s,"\">");
      for(j=0;j<ncols;j++) cell(s,j,i+2,&cells[(size_t)i*ncols+j],0);
      sb_s(s,"</row>"); }
    sb_s(s,"</sheetData><autoFilter ref=\"A1:"); sb_s(s,last); sb_i(s,nrows+1); sb_s(s,"\"/>");
    sb_s(s,"<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>");
  }
  ne=6;
  out->n=0;
  for(i=0;i<ne;i++){
    /* deflate each part */
    uLongf clen=compressBound(e[i].data.n); unsigned char *cbuf=malloc(clen+16); z_stream zs; size_t nl=strlen(e[i].name);
    memset(&zs,0,sizeof zs); deflateInit2(&zs,Z_DEFAULT_COMPRESSION,Z_DEFLATED,-15,8,Z_DEFAULT_STRATEGY);
    zs.next_in=(Bytef*)e[i].data.p; zs.avail_in=e[i].data.n; zs.next_out=cbuf; zs.avail_out=clen+16;
    deflate(&zs,Z_FINISH); clen=zs.total_out; deflateEnd(&zs);
    e[i].crc=crc32(0,(const Bytef*)e[i].data.p,e[i].data.n); e[i].off=out->n;
    w32(out,0x04034b50UL); w16(out,20); w16(out,0); w16(out,8); w16(out,0); w16(out,0x21);
    w32(out,e[i].crc); w32(out,clen); w32(out,e[i].data.n); w16(out,nl); w16(out,0); sb_add(out,e[i].name,nl);
    sb_add(out,(char*)cbuf,clen); free(cbuf);
    w32(&cd,0x02014b50UL); w16(&cd,20); w16(&cd,20); w16(&cd,0); w16(&cd,8); w16(&cd,0); w16(&cd,0x21);
    w32(&cd,e[i].crc); w32(&cd,clen); w32(&cd,e[i].data.n); w16(&cd,nl); w16(&cd,0); w16(&cd,0); w16(&cd,0); w16(&cd,0); w32(&cd,0); w32(&cd,e[i].off);
    sb_add(&cd,e[i].name,nl);
  }
  cdoff=out->n; sb_add(out,cd.p,cd.n);
  w32(out,0x06054b50UL); w16(out,0); w16(out,0); w16(out,ne); w16(out,ne); w32(out,cd.n); w32(out,cdoff); w16(out,0);
  free(cd.p); for(i=0;i<ne;i++) free(e[i].data.p);
  return 1;
}
