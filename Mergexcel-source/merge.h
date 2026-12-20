#ifndef MERGE_H
#define MERGE_H
#include "xlsx.h"
/* returns number of differences (0 = IDs and descriptions identical); report in rep (UTF-8) */
int merge_check(int nf, const char **names, Row **rows, const int *nrows, SB *rep);
/* builds merged xlsx into out; returns number of products */
int merge_build(int nf, const char **labels, Row **rows, const int *nrows, SB *out);
#endif
