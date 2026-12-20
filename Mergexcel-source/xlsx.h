#ifndef XLSX_H
#define XLSX_H
#include <stddef.h>
typedef struct { char *p; size_t n, cap; } SB;
typedef struct { char *s; int num; } Val;
typedef struct { Val id, desc, a, r; } Row;
void sb_add(SB *b, const char *s, size_t n);
void sb_s(SB *b, const char *s);
void sb_i(SB *b, long v);
int xlsx_read(const unsigned char *z, size_t n, Row **rows, int *nrows, const char **err);
void rows_free(Row *r, int n);
int xlsx_write(const char *sheetname, int ncols, const char **headers, const int *widths,
               int nrows, const Val *cells, SB *out);
#endif
