/* Merge + ID check logic (platform independent, UTF-8) */
#include <stdlib.h>
#include <string.h>
#include <stdio.h>
#include "merge.h"

static int find_id(const Row *r,int n,const char *id){ int i; for(i=0;i<n;i++) if(!strcmp(r[i].id.s,id)) return i; return -1; }
static void addline(SB *b,int *cnt,const char *s){ if(*cnt<25) sb_s(b,s); (*cnt)++; }

int merge_check(int nf, const char **names, Row **rows, const int *nrows, SB *rep){
  int i,k,cnt=0; char line[1400];
  sb_add(rep,"",0);
  for(k=0;k<nf;k++)
    for(i=0;i<nrows[k];i++){ int j; for(j=0;j<i;j++) if(!strcmp(rows[k][i].id.s,rows[k][j].id.s)) break;
      if(j<i){ snprintf(line,sizeof line,"• %s: το ID %s υπάρχει 2 φορές\r\n",names[k],rows[k][i].id.s); addline(rep,&cnt,line); } }
  for(k=1;k<nf;k++){
    for(i=0;i<nrows[0];i++){ const Row *r0=&rows[0][i]; int j=find_id(rows[k],nrows[k],r0->id.s);
      if(j<0){ snprintf(line,sizeof line,"• Λείπει από το %s:\r\n      %s   %s\r\n",names[k],r0->id.s,r0->desc.s); addline(rep,&cnt,line); }
      else if(strcmp(rows[k][j].desc.s,r0->desc.s)){ snprintf(line,sizeof line,"• Το ID %s έχει άλλη περιγραφή στο %s:\r\n      «%s» αντί για «%s»\r\n",r0->id.s,names[k],rows[k][j].desc.s,r0->desc.s); addline(rep,&cnt,line); } }
    for(i=0;i<nrows[k];i++) if(find_id(rows[0],nrows[0],rows[k][i].id.s)<0){
      snprintf(line,sizeof line,"• Λείπει από το %s:\r\n      %s   %s\r\n",names[0],rows[k][i].id.s,rows[k][i].desc.s); addline(rep,&cnt,line); }
    if(cnt==0 && nrows[k]==nrows[0]){ int same=1; for(i=0;i<nrows[k]&&same;i++) if(strcmp(rows[k][i].id.s,rows[0][i].id.s)) same=0;
      if(!same){ snprintf(line,sizeof line,"• Το %s έχει τα ίδια ID αλλά με άλλη σειρά από το %s\r\n",names[k],names[0]); addline(rep,&cnt,line); } }
  }
  if(cnt>25){ snprintf(line,sizeof line,"... και άλλες %d διαφορές\r\n",cnt-25); sb_s(rep,line); }
  return cnt;
}

static int u8len(const char *s){ int n=0; for(;*s;s++) if(((unsigned char)*s&0xC0)!=0x80) n++; return n; }

int merge_build(int nf, const char **labels, Row **rows, const int *nrows, SB *out){
  typedef struct { const char *id; const Val *idv, *desc; } Key;
  Key *keys=NULL; int nk=0,capk=0,i,k,ncols=2+2*nf; Val *cells; const char **hdr; int *wid;
  for(k=0;k<nf;k++) for(i=0;i<nrows[k];i++){ const Row *r=&rows[k][i]; int j;
    for(j=0;j<nk;j++) if(!strcmp(keys[j].id,r->id.s)) break;
    if(j==nk){ if(nk==capk){capk=capk?capk*2:512; keys=realloc(keys,capk*sizeof(Key));} keys[nk].id=r->id.s; keys[nk].idv=&r->id; keys[nk].desc=&r->desc; nk++; }
    else if(!keys[j].desc->s[0] && r->desc.s[0]) keys[j].desc=&r->desc; }
  hdr=calloc(ncols,sizeof(char*)); wid=calloc(ncols,sizeof(int));
  hdr[0]="ID"; hdr[1]="ΠΕΡΙΓΡΑΦΗ"; wid[0]=12; wid[1]=44;
  for(k=0;k<nf;k++){ char num[32]; const char *l=labels[k]; size_t n; char *a,*r; int w;
    if(!l||!l[0]){ sprintf(num,"ΑΡΧΕΙΟ %d",k+1); l=num; }
    n=strlen(l)+32; a=malloc(n); r=malloc(n); sprintf(a,"ΑΤΟΦΙΕΣ %s",l); sprintf(r,"ΡΕΤΑΛΙΑ %s",l);
    hdr[2+k]=a; hdr[2+nf+k]=r; w=u8len(a)+3; wid[2+k]=wid[2+nf+k]= w<12?12:w; }
  cells=calloc((size_t)(nk?nk:1)*ncols,sizeof(Val));
  for(i=0;i<nk;i++){ Val *rw=&cells[(size_t)i*ncols]; rw[0]=*keys[i].idv; rw[1]=*keys[i].desc;
    for(k=0;k<nf;k++){ int j=find_id(rows[k],nrows[k],keys[i].id); if(j>=0){ rw[2+k]=rows[k][j].a; rw[2+nf+k]=rows[k][j].r; } } }
  xlsx_write("Ενεργά Προϊόντα",ncols,hdr,wid,nk,cells,out);
  for(k=0;k<nf;k++){ free((void*)hdr[2+k]); free((void*)hdr[2+nf+k]); }
  free(hdr); free(wid); free(cells); free(keys);
  return nk;
}
