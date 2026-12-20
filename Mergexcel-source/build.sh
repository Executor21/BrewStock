# Build on Linux (Ubuntu): sudo apt install gcc-mingw-w64-i686 libz-mingw-w64-dev
set -e
cd "$(dirname "$0")"
i686-w64-mingw32-windres -c 65001 app.rc -O coff -o app.res.o
i686-w64-mingw32-gcc -std=gnu99 -Os -municode -mwindows -D_WIN32_WINNT=0x0501 -DWINVER=0x0501 -Wall -Wno-misleading-indentation \
  main.c xlsx.c merge.c app.res.o -o "BrewStock Mergexcel.exe" -static -static-libgcc -lz -lcomctl32 -lcomdlg32 -lshell32 \
  -Wl,--major-subsystem-version,5,--minor-subsystem-version,1,--major-os-version,5,--minor-os-version,1 -s
ls -la *.exe
