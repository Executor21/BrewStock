/* BrewStock Mergexcel - merges inventory xlsx files (Win32, XP..11) */
#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#include <windows.h>
#include <commctrl.h>
#include <commdlg.h>
#include <shellapi.h>
#include <stdlib.h>
#include <string.h>
#include <stdio.h>
#include "merge.h"

#define APP_TITLE L"BrewStock Mergexcel"
enum { ID_LIST=100, ID_ADD, ID_UP, ID_DOWN, ID_DEL, ID_CLEAR, ID_LABEL, ID_OUT, ID_GO, ID_STATUS };

typedef struct { wchar_t path[1024]; wchar_t name[260]; wchar_t label[128]; Row *rows; int nrows; } InFile;
static InFile *files; static int nfiles, capfiles;
static HWND hMain, hList, hLabel, hOut, hStatus, hGo, hUp, hDown, hDel, hClear;
static HFONT hFont, hBold;
static int suppress;

static char *w2u(const wchar_t *w){ int n=WideCharToMultiByte(CP_UTF8,0,w,-1,NULL,0,NULL,NULL); char *s=malloc(n+1); WideCharToMultiByte(CP_UTF8,0,w,-1,s,n,NULL,NULL); return s; }
static wchar_t *u2w(const char *u){ int n=MultiByteToWideChar(CP_UTF8,0,u,-1,NULL,0); wchar_t *w=malloc((n+1)*sizeof(wchar_t)); MultiByteToWideChar(CP_UTF8,0,u,-1,w,n); return w; }

static void status(const wchar_t *t){ SetWindowTextW(hStatus,t); }

static void label_from_name(const wchar_t *fn, wchar_t *out, int outn){
  wchar_t b[260]; int n,i; wchar_t *dot;
  lstrcpynW(b,fn,260); dot=wcsrchr(b,L'.'); if(dot) *dot=0;
  n=lstrlenW(b);
  for(i=0;i<n;i++){ /* cut at a date like 21-12-2026 */
    int j=i,d1=0,d2=0,d3=0;
    while(j<n&&iswdigit(b[j])&&d1<2){j++;d1++;} if(!d1||j>=n||!(b[j]==L'-'||b[j]==L'_'||b[j]==L'.')) continue; j++;
    while(j<n&&iswdigit(b[j])&&d2<2){j++;d2++;} if(!d2||j>=n||!(b[j]==L'-'||b[j]==L'_'||b[j]==L'.')) continue; j++;
    while(j<n&&iswdigit(b[j])&&d3<4){j++;d3++;} if(d3<2) continue;
    if(i>0 && iswdigit(b[i-1])) continue;
    b[i]=0; break;
  }
  n=lstrlenW(b); while(n>0&&(b[n-1]==L' '||b[n-1]==L'_'||b[n-1]==L'-')) b[--n]=0;
  if(!n) lstrcpynW(b,fn,260);
  lstrcpynW(out,b,outn);
}

static void refresh(int sel){
  int i; wchar_t t[64];
  suppress++;
  ListView_DeleteAllItems(hList);
  for(i=0;i<nfiles;i++){
    LVITEMW it; memset(&it,0,sizeof it);
    it.mask=LVIF_TEXT; it.iItem=i; swprintf(t,64,L"%d",i+1); it.pszText=t;
    SendMessageW(hList,LVM_INSERTITEMW,0,(LPARAM)&it);
    it.iSubItem=1; it.pszText=files[i].name; SendMessageW(hList,LVM_SETITEMTEXTW,i,(LPARAM)&it);
    it.iSubItem=2; it.pszText=files[i].label; SendMessageW(hList,LVM_SETITEMTEXTW,i,(LPARAM)&it);
    swprintf(t,64,L"%d",files[i].nrows); it.iSubItem=3; it.pszText=t; SendMessageW(hList,LVM_SETITEMTEXTW,i,(LPARAM)&it);
  }
  if(sel>=nfiles) sel=nfiles-1;
  if(sel>=0){ ListView_SetItemState(hList,sel,LVIS_SELECTED|LVIS_FOCUSED,LVIS_SELECTED|LVIS_FOCUSED); ListView_EnsureVisible(hList,sel,FALSE); }
  SetWindowTextW(hLabel, sel>=0? files[sel].label : L"");
  EnableWindow(hLabel, sel>=0);
  EnableWindow(hUp, sel>0); EnableWindow(hDown, sel>=0&&sel<nfiles-1); EnableWindow(hDel, sel>=0); EnableWindow(hClear, nfiles>0);
  EnableWindow(hGo, nfiles>=2);
  suppress--;
}
static int cursel(void){ return ListView_GetNextItem(hList,-1,LVNI_SELECTED); }

static int read_whole(const wchar_t *p, unsigned char **buf, size_t *n){
  HANDLE h=CreateFileW(p,GENERIC_READ,FILE_SHARE_READ|FILE_SHARE_WRITE,NULL,OPEN_EXISTING,0,NULL); DWORD sz,rd;
  if(h==INVALID_HANDLE_VALUE) return 0;
  sz=GetFileSize(h,NULL); *buf=malloc(sz+1);
  if(!ReadFile(h,*buf,sz,&rd,NULL)||rd!=sz){ CloseHandle(h); free(*buf); return 0; }
  CloseHandle(h); *n=sz; return 1;
}

static void add_file(const wchar_t *path, wchar_t *errs, int errn){
  unsigned char *z; size_t n; Row *rows; int nr; const char *err=NULL; const wchar_t *fn; InFile *f;
  fn=wcsrchr(path,L'\\'); fn = fn? fn+1 : path;
  if(!read_whole(path,&z,&n)){
    wcsncat(errs,fn,errn-lstrlenW(errs)-1); wcsncat(errs,L": δεν άνοιξε (μήπως είναι ανοιχτό στο Excel;)\r\n",errn-lstrlenW(errs)-1); return; }
  if(!xlsx_read(z,n,&rows,&nr,&err)){
    wchar_t *we=u2w(err?err:"άγνωστο σφάλμα");
    wcsncat(errs,fn,errn-lstrlenW(errs)-1); wcsncat(errs,L": ",errn-lstrlenW(errs)-1); wcsncat(errs,we,errn-lstrlenW(errs)-1); wcsncat(errs,L"\r\n",errn-lstrlenW(errs)-1);
    free(we); free(z); return; }
  free(z);
  if(nfiles==capfiles){ capfiles=capfiles?capfiles*2:8; files=realloc(files,capfiles*sizeof(InFile)); }
  f=&files[nfiles++]; memset(f,0,sizeof *f);
  lstrcpynW(f->path,path,1024); lstrcpynW(f->name,fn,260); label_from_name(fn,f->label,128);
  f->rows=rows; f->nrows=nr;
}

static void add_files_done(wchar_t *errs, int before){
  refresh(nfiles-1);
  if(errs[0]) MessageBoxW(hMain,errs,L"Κάποια αρχεία δεν διαβάστηκαν",MB_ICONWARNING);
  if(nfiles>before){ wchar_t t[128]; swprintf(t,128,L"Προστέθηκαν %d αρχεία. Σύνολο: %d.",nfiles-before,nfiles); status(t); }
}

static void on_add(void){
  static wchar_t buf[65536]; OPENFILENAMEW of; wchar_t errs[4096]=L""; int before=nfiles;
  memset(&of,0,sizeof of); buf[0]=0;
  of.lStructSize=sizeof of; of.hwndOwner=hMain; of.lpstrFile=buf; of.nMaxFile=65536;
  of.lpstrFilter=L"Αρχεία Excel (*.xlsx)\0*.xlsx\0Όλα τα αρχεία\0*.*\0";
  of.Flags=OFN_ALLOWMULTISELECT|OFN_EXPLORER|OFN_FILEMUSTEXIST|OFN_HIDEREADONLY;
  of.lpstrTitle=L"Επιλογή αρχείων Excel";
  if(!GetOpenFileNameW(&of)) return;
  if(buf[lstrlenW(buf)+1]==0) add_file(buf,errs,4096);
  else { wchar_t *dir=buf, *p=buf+lstrlenW(buf)+1; wchar_t full[1024];
    while(*p){ swprintf(full,1024,L"%ls\\%ls",dir,p); add_file(full,errs,4096); p+=lstrlenW(p)+1; } }
  add_files_done(errs,before);
}

static void on_drop(HDROP hd){
  UINT i,n=DragQueryFileW(hd,0xFFFFFFFF,NULL,0); wchar_t p[1024]; wchar_t errs[4096]=L""; int before=nfiles;
  for(i=0;i<n;i++){ DragQueryFileW(hd,i,p,1024); add_file(p,errs,4096); }
  DragFinish(hd);
  add_files_done(errs,before);
}

/* ---------- check + merge ---------- */
static void on_go(void){
  SB rep={0}, out={0}; int diffs,nk,k; const char **names; const char **labels; Row **rows; int *nr;
  wchar_t outname[512], path[1024]; OPENFILENAMEW of; HANDLE h; DWORD wr;
  if(nfiles<2) return;
  names=calloc(nfiles,sizeof(char*)); labels=calloc(nfiles,sizeof(char*)); rows=calloc(nfiles,sizeof(Row*)); nr=calloc(nfiles,sizeof(int));
  for(k=0;k<nfiles;k++){ names[k]=w2u(files[k].name); labels[k]=w2u(files[k].label); rows[k]=files[k].rows; nr[k]=files[k].nrows; }
  diffs=merge_check(nfiles,names,rows,nr,&rep);
  if(diffs){
    wchar_t *w=u2w(rep.p); size_t L=lstrlenW(w)+512; wchar_t *msg=malloc(L*sizeof(wchar_t)); int ans;
    swprintf(msg,L,L"ΠΡΟΣΟΧΗ: Τα αρχεία ΔΕΝ έχουν τα ίδια ID / περιγραφές.\r\n\r\n%ls\r\nΘέλεις να γίνει η ένωση παρ' όλα αυτά;\r\nΝαι (Yes) = ένωση με βάση το ID\r\nΌχι (No) = ακύρωση",w);
    free(w);
    ans=MessageBoxW(hMain,msg,APP_TITLE L" - Έλεγχος ID",MB_YESNO|MB_ICONWARNING|MB_DEFBUTTON2);
    free(msg);
    if(ans!=IDYES){ status(L"Ακυρώθηκε: τα ID δεν είναι ίδια σε όλα τα αρχεία."); goto done; }
  }
  nk=merge_build(nfiles,labels,rows,nr,&out);

  GetWindowTextW(hOut,outname,512);
  { wchar_t *p; for(p=outname;*p;p++) if(wcschr(L"\\/:*?\"<>|",*p)) *p=L'-'; }
  if(!outname[0]) lstrcpyW(outname,L"ΑΠΟΓΡΑΦΗ");
  { int L=lstrlenW(outname); if(L<5 || lstrcmpiW(outname+L-5,L".xlsx")) wcscat(outname,L".xlsx"); }
  { static wchar_t dir[1024]; wchar_t *bs; lstrcpynW(dir,files[0].path,1024); bs=wcsrchr(dir,L'\\'); if(bs) *bs=0; else dir[0]=0;
    lstrcpynW(path,outname,1024);
    memset(&of,0,sizeof of); of.lStructSize=sizeof of; of.hwndOwner=hMain; of.lpstrFile=path; of.nMaxFile=1024;
    of.lpstrFilter=L"Αρχείο Excel (*.xlsx)\0*.xlsx\0"; of.lpstrDefExt=L"xlsx"; of.lpstrInitialDir=dir[0]?dir:NULL;
    of.Flags=OFN_OVERWRITEPROMPT|OFN_PATHMUSTEXIST|OFN_HIDEREADONLY|OFN_EXPLORER; of.lpstrTitle=L"Αποθήκευση ενωμένου αρχείου"; }
  if(!GetSaveFileNameW(&of)){ status(L"Η αποθήκευση ακυρώθηκε."); goto done; }
  h=CreateFileW(path,GENERIC_WRITE,0,NULL,CREATE_ALWAYS,FILE_ATTRIBUTE_NORMAL,NULL);
  if(h==INVALID_HANDLE_VALUE || !WriteFile(h,out.p,(DWORD)out.n,&wr,NULL) || wr!=out.n){
    if(h!=INVALID_HANDLE_VALUE) CloseHandle(h);
    MessageBoxW(hMain,L"Δεν μπόρεσα να γράψω το αρχείο.\r\nΜήπως είναι ανοιχτό στο Excel;",APP_TITLE,MB_ICONERROR); goto done; }
  CloseHandle(h);
  { wchar_t t[1400]; const wchar_t *fn=wcsrchr(path,L'\\'); fn=fn?fn+1:path;
    swprintf(t,1400,L"Έτοιμο: %ls  (%d προϊόντα, %d αρχεία)%ls",fn,nk,nfiles, diffs?L"":L"  -  ID ίδια σε όλα");
    status(t);
    swprintf(t,1400,L"Το αρχείο αποθηκεύτηκε:\r\n%ls\r\n\r\n%d προϊόντα από %d αρχεία.%ls\r\n\r\nΝα ανοίξει τώρα;",path,nk,nfiles,
      diffs?L"":L"\r\nΟ έλεγχος βρήκε ίδια ID και περιγραφές σε όλα τα αρχεία.");
    if(MessageBoxW(hMain,t,APP_TITLE,MB_YESNO|MB_ICONINFORMATION)==IDYES) ShellExecuteW(hMain,L"open",path,NULL,NULL,SW_SHOWNORMAL); }
done:
  for(k=0;k<nfiles;k++){ free((void*)names[k]); free((void*)labels[k]); }
  free(names); free(labels); free(rows); free(nr); free(rep.p); free(out.p);
}

static void move_sel(int d){ int s=cursel(), t=s+d; InFile tmp; if(s<0||t<0||t>=nfiles) return; tmp=files[s]; files[s]=files[t]; files[t]=tmp; refresh(t); }
static void del_sel(void){ int s=cursel(); if(s<0) return; rows_free(files[s].rows,files[s].nrows); memmove(&files[s],&files[s+1],(nfiles-s-1)*sizeof(InFile)); nfiles--; refresh(s); status(L""); }
static void clear_all(void){ int i; for(i=0;i<nfiles;i++) rows_free(files[i].rows,files[i].nrows); nfiles=0; refresh(-1); status(L""); }

static HWND mk(const wchar_t *cls,const wchar_t *txt,DWORD st,int x,int y,int w,int h,int id,DWORD ex){
  HWND c=CreateWindowExW(ex,cls,txt,WS_CHILD|WS_VISIBLE|st,x,y,w,h,hMain,(HMENU)(INT_PTR)id,GetModuleHandleW(NULL),NULL);
  SendMessageW(c,WM_SETFONT,(WPARAM)hFont,TRUE); return c;
}

static void create_ui(void){
  LVCOLUMNW col; SYSTEMTIME st; wchar_t t[128]; HWND s;
  s=mk(L"STATIC",L"Αρχεία για ένωση (σύρε τα εδώ ή πάτα «Προσθήκη»):",0,12,10,500,18,0,0);
  hList=mk(WC_LISTVIEWW,L"",WS_TABSTOP|LVS_REPORT|LVS_SHOWSELALWAYS|LVS_SINGLESEL,12,30,500,200,ID_LIST,WS_EX_CLIENTEDGE);
  SendMessageW(hList,LVM_SETEXTENDEDLISTVIEWSTYLE,0,LVS_EX_FULLROWSELECT|LVS_EX_GRIDLINES);
  memset(&col,0,sizeof col); col.mask=LVCF_TEXT|LVCF_WIDTH|LVCF_FMT;
  col.cx=30; col.pszText=L"#"; SendMessageW(hList,LVM_INSERTCOLUMNW,0,(LPARAM)&col);
  col.cx=250; col.pszText=L"Αρχείο"; SendMessageW(hList,LVM_INSERTCOLUMNW,1,(LPARAM)&col);
  col.cx=135; col.pszText=L"Όνομα στήλης"; SendMessageW(hList,LVM_INSERTCOLUMNW,2,(LPARAM)&col);
  col.cx=64; col.fmt=LVCFMT_RIGHT; col.pszText=L"Προϊόντα"; SendMessageW(hList,LVM_INSERTCOLUMNW,3,(LPARAM)&col);
  mk(L"BUTTON",L"Προσθήκη...",WS_TABSTOP|BS_PUSHBUTTON,524,30,116,30,ID_ADD,0);
  hUp=mk(L"BUTTON",L"Πάνω",WS_TABSTOP|BS_PUSHBUTTON,524,68,116,30,ID_UP,0);
  hDown=mk(L"BUTTON",L"Κάτω",WS_TABSTOP|BS_PUSHBUTTON,524,104,116,30,ID_DOWN,0);
  hDel=mk(L"BUTTON",L"Αφαίρεση",WS_TABSTOP|BS_PUSHBUTTON,524,142,116,30,ID_DEL,0);
  hClear=mk(L"BUTTON",L"Καθαρισμός",WS_TABSTOP|BS_PUSHBUTTON,524,200,116,30,ID_CLEAR,0);
  mk(L"STATIC",L"Όνομα στήλης για το επιλεγμένο αρχείο:",0,12,242,300,18,0,0);
  hLabel=mk(L"EDIT",L"",WS_TABSTOP|ES_AUTOHSCROLL,12,262,300,24,ID_LABEL,WS_EX_CLIENTEDGE);
  SendMessageW(hLabel,EM_LIMITTEXT,100,0);
  mk(L"STATIC",L"Όνομα αρχείου που θα βγει:",0,12,298,300,18,0,0);
  GetLocalTime(&st); swprintf(t,128,L"ΑΠΟΓΡΑΦΗ %02d-%02d-%04d",st.wDay,st.wMonth,st.wYear);
  hOut=mk(L"EDIT",t,WS_TABSTOP|ES_AUTOHSCROLL,12,318,628,24,ID_OUT,WS_EX_CLIENTEDGE);
  hGo=mk(L"BUTTON",L"Έλεγχος, ένωση και αποθήκευση",WS_TABSTOP|BS_DEFPUSHBUTTON,12,356,628,42,ID_GO,0);
  SendMessageW(hGo,WM_SETFONT,(WPARAM)hBold,TRUE);
  hStatus=mk(L"STATIC",L"",SS_LEFTNOWORDWRAP,12,408,628,18,ID_STATUS,0);
  (void)s;
  refresh(-1);
}

static LRESULT CALLBACK WndProc(HWND h,UINT m,WPARAM w,LPARAM l){
  switch(m){
  case WM_CREATE: hMain=h; create_ui(); DragAcceptFiles(h,TRUE); return 0;
  case WM_DROPFILES: on_drop((HDROP)w); return 0;
  case WM_COMMAND:
    switch(LOWORD(w)){
    case ID_ADD: on_add(); break;
    case ID_UP: move_sel(-1); break;
    case ID_DOWN: move_sel(1); break;
    case ID_DEL: del_sel(); break;
    case ID_CLEAR: clear_all(); break;
    case ID_GO: on_go(); break;
    case ID_LABEL: if(HIWORD(w)==EN_CHANGE && !suppress){ int s=cursel(); if(s>=0){ LVITEMW it; memset(&it,0,sizeof it);
        GetWindowTextW(hLabel,files[s].label,128); it.iSubItem=2; it.pszText=files[s].label; SendMessageW(hList,LVM_SETITEMTEXTW,s,(LPARAM)&it); } } break;
    }
    return 0;
  case WM_NOTIFY: {
    NMHDR *nh=(NMHDR*)l;
    if(nh->idFrom==ID_LIST && nh->code==LVN_ITEMCHANGED && !suppress){
      NMLISTVIEW *nv=(NMLISTVIEW*)l;
      if((nv->uChanged&LVIF_STATE) && ((nv->uNewState^nv->uOldState)&LVIS_SELECTED)){
        int s=cursel(); suppress++;
        SetWindowTextW(hLabel, s>=0? files[s].label : L""); EnableWindow(hLabel,s>=0);
        EnableWindow(hUp,s>0); EnableWindow(hDown,s>=0&&s<nfiles-1); EnableWindow(hDel,s>=0);
        suppress--; }
    }
    if(nh->idFrom==ID_LIST && nh->code==LVN_KEYDOWN && ((NMLVKEYDOWN*)l)->wVKey==VK_DELETE) del_sel();
    return 0; }
  case WM_CTLCOLORSTATIC:
    if((HWND)l==hStatus){ SetTextColor((HDC)w,RGB(0,110,40)); SetBkMode((HDC)w,TRANSPARENT); return (LRESULT)GetSysColorBrush(COLOR_BTNFACE); }
    break;
  case WM_DESTROY: PostQuitMessage(0); return 0;
  }
  return DefWindowProcW(h,m,w,l);
}

int WINAPI wWinMain(HINSTANCE hi,HINSTANCE hp,LPWSTR cmd,int show){
  WNDCLASSEXW wc; MSG msg; RECT r={0,0,652,434}; NONCLIENTMETRICSW ncm; INITCOMMONCONTROLSEX icc; LOGFONTW lf;
  DWORD style=WS_OVERLAPPED|WS_CAPTION|WS_SYSMENU|WS_MINIMIZEBOX;
  (void)hp;(void)cmd;
  icc.dwSize=sizeof icc; icc.dwICC=ICC_LISTVIEW_CLASSES|ICC_STANDARD_CLASSES; InitCommonControlsEx(&icc);
  memset(&ncm,0,sizeof ncm); ncm.cbSize=sizeof ncm; /* XP-size struct (WINVER 0x0501) */
  if(SystemParametersInfoW(SPI_GETNONCLIENTMETRICS,ncm.cbSize,&ncm,0)) lf=ncm.lfMessageFont;
  else { memset(&lf,0,sizeof lf); lf.lfHeight=-11; lstrcpyW(lf.lfFaceName,L"Tahoma"); }
  lf.lfCharSet=DEFAULT_CHARSET;
  hFont=CreateFontIndirectW(&lf); lf.lfWeight=FW_BOLD; lf.lfHeight=lf.lfHeight*5/4; hBold=CreateFontIndirectW(&lf);
  memset(&wc,0,sizeof wc); wc.cbSize=sizeof wc; wc.lpfnWndProc=WndProc; wc.hInstance=hi;
  wc.hIcon=LoadIconW(hi,MAKEINTRESOURCEW(1)); wc.hIconSm=(HICON)LoadImageW(hi,MAKEINTRESOURCEW(1),IMAGE_ICON,16,16,0);
  wc.hCursor=LoadCursorW(NULL,(LPCWSTR)IDC_ARROW); wc.hbrBackground=(HBRUSH)(COLOR_BTNFACE+1); wc.lpszClassName=L"BrewStockMergexcel";
  RegisterClassExW(&wc);
  AdjustWindowRect(&r,style,FALSE);
  CreateWindowExW(0,wc.lpszClassName,APP_TITLE,style,CW_USEDEFAULT,CW_USEDEFAULT,r.right-r.left,r.bottom-r.top,NULL,NULL,hi,NULL);
  { RECT wr; GetWindowRect(hMain,&wr); SetWindowPos(hMain,NULL,(GetSystemMetrics(SM_CXSCREEN)-(wr.right-wr.left))/2,(GetSystemMetrics(SM_CYSCREEN)-(wr.bottom-wr.top))/2,0,0,SWP_NOSIZE|SWP_NOZORDER); }
  /* files passed on the command line (e.g. dropped onto the exe) */
  { int argc,i; LPWSTR *argv=CommandLineToArgvW(GetCommandLineW(),&argc); wchar_t errs[4096]=L""; int before=nfiles;
    if(argv){ for(i=1;i<argc;i++) add_file(argv[i],errs,4096); LocalFree(argv); if(argc>1) add_files_done(errs,before); } }
  ShowWindow(hMain,show); UpdateWindow(hMain);
  while(GetMessageW(&msg,NULL,0,0)>0){ if(!IsDialogMessageW(hMain,&msg)){ TranslateMessage(&msg); DispatchMessageW(&msg); } }
  return 0;
}
