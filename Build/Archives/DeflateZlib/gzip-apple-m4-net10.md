Decompression (every decoder reads the reference encoder's default output)

| Codec | Input | Library | ms | MiB/s | Allocated MiB |
| --- | --- | --- | ---: | ---: | ---: |
| gzip | text/64KiB | OfficeIMO | 0.218 | 287 | 0.25 |
| gzip | text/64KiB | System.IO.Compression | 0.071 | 884 | 0.06 |
| gzip | text/64KiB | SharpCompress | 0.350 | 179 | 0.13 |
| gzip | text/64KiB | SharpZipLib | 0.197 | 317 | 0.10 |
| gzip | text/64KiB | OneCompress | 0.082 | 765 | 0.09 |
| gzip | json/64KiB | OfficeIMO | 0.077 | 817 | 0.24 |
| gzip | json/64KiB | System.IO.Compression | 0.037 | 1689 | 0.06 |
| gzip | json/64KiB | SharpCompress | 0.267 | 234 | 0.13 |
| gzip | json/64KiB | SharpZipLib | 0.098 | 639 | 0.10 |
| gzip | json/64KiB | OneCompress | 0.028 | 2228 | 0.09 |
| gzip | csv/64KiB | OfficeIMO | 0.121 | 516 | 0.25 |
| gzip | csv/64KiB | System.IO.Compression | 0.068 | 923 | 0.06 |
| gzip | csv/64KiB | SharpCompress | 0.279 | 224 | 0.13 |
| gzip | csv/64KiB | SharpZipLib | 0.157 | 397 | 0.10 |
| gzip | csv/64KiB | OneCompress | 0.045 | 1383 | 0.09 |
| gzip | sheet-xml/64KiB | OfficeIMO | 0.086 | 730 | 0.24 |
| gzip | sheet-xml/64KiB | System.IO.Compression | 0.046 | 1353 | 0.06 |
| gzip | sheet-xml/64KiB | SharpCompress | 0.252 | 248 | 0.13 |
| gzip | sheet-xml/64KiB | SharpZipLib | 0.117 | 533 | 0.10 |
| gzip | sheet-xml/64KiB | OneCompress | 0.032 | 1947 | 0.09 |
| gzip | media/64KiB | OfficeIMO | 0.019 | 3206 | 0.33 |
| gzip | media/64KiB | System.IO.Compression | 0.009 | 7009 | 0.06 |
| gzip | media/64KiB | SharpCompress | 0.189 | 331 | 0.13 |
| gzip | media/64KiB | SharpZipLib | 0.023 | 2666 | 0.10 |
| gzip | media/64KiB | OneCompress | 0.003 | 24540 | 0.06 |
| gzip | text/4MiB | OfficeIMO | 9.167 | 436 | 4.64 |
| gzip | text/4MiB | System.IO.Compression | 6.885 | 581 | 4.00 |
| gzip | text/4MiB | SharpCompress | 20.772 | 193 | 4.07 |
| gzip | text/4MiB | SharpZipLib | 12.881 | 311 | 4.19 |
| gzip | text/4MiB | OneCompress | 3.086 | 1296 | 4.05 |
| gzip | json/4MiB | OfficeIMO | 5.495 | 728 | 4.50 |
| gzip | json/4MiB | System.IO.Compression | 3.184 | 1256 | 4.00 |
| gzip | json/4MiB | SharpCompress | 16.377 | 244 | 4.07 |
| gzip | json/4MiB | SharpZipLib | 7.273 | 550 | 4.12 |
| gzip | json/4MiB | OneCompress | 1.716 | 2331 | 4.04 |
| gzip | csv/4MiB | OfficeIMO | 9.935 | 403 | 4.67 |
| gzip | csv/4MiB | System.IO.Compression | 6.782 | 590 | 4.00 |
| gzip | csv/4MiB | SharpCompress | 21.135 | 189 | 4.07 |
| gzip | csv/4MiB | SharpZipLib | 12.698 | 315 | 4.20 |
| gzip | csv/4MiB | OneCompress | 3.159 | 1266 | 4.05 |
| gzip | sheet-xml/4MiB | OfficeIMO | 6.600 | 606 | 4.50 |
| gzip | sheet-xml/4MiB | System.IO.Compression | 3.898 | 1026 | 4.00 |
| gzip | sheet-xml/4MiB | SharpCompress | 17.355 | 230 | 4.07 |
| gzip | sheet-xml/4MiB | SharpZipLib | 8.709 | 459 | 4.14 |
| gzip | sheet-xml/4MiB | OneCompress | 2.045 | 1956 | 4.03 |
| gzip | media/4MiB | OfficeIMO | 0.728 | 5491 | 4.30 |
| gzip | media/4MiB | System.IO.Compression | 0.564 | 7098 | 4.00 |
| gzip | media/4MiB | SharpCompress | 11.942 | 335 | 4.06 |
| gzip | media/4MiB | SharpZipLib | 1.415 | 2827 | 4.04 |
| gzip | media/4MiB | OneCompress | 0.152 | 26350 | 4.00 |
| gzip | mixed/100MiB | OfficeIMO | 170.175 | 588 | 106.07 |
| gzip | mixed/100MiB | System.IO.Compression | 115.983 | 862 | 100.00 |
| gzip | mixed/100MiB | SharpCompress | 448.007 | 223 | 100.16 |
| gzip | mixed/100MiB | SharpZipLib | 227.763 | 439 | 102.69 |
| gzip | mixed/100MiB | OneCompress | 57.891 | 1727 | 100.06 |

Compression (ratio is compressed size over input size)

| Codec | Input | Library | Level | ms | MiB/s | Allocated MiB | Ratio |
| --- | --- | --- | --- | ---: | ---: | ---: | ---: |
| gzip | text/64KiB | OfficeIMO | fastest | 0.154 | 407 | 1.04 | 34.7 % |
| gzip | text/64KiB | OfficeIMO | fast | 0.190 | 328 | 1.04 | 33.0 % |
| gzip | text/64KiB | OfficeIMO | default | 0.344 | 181 | 1.04 | 32.8 % |
| gzip | text/64KiB | OfficeIMO | best | 1.156 | 54 | 1.07 | 32.2 % |
| gzip | text/64KiB | OfficeIMO | smallest | 1.289 | 48 | 1.15 | 32.1 % |
| gzip | text/64KiB | System.IO.Compression | default | 0.498 | 126 | 0.05 | 32.7 % |
| gzip | text/64KiB | System.IO.Compression | fastest | 0.125 | 498 | 0.06 | 45.0 % |
| gzip | text/64KiB | System.IO.Compression | best | 1.205 | 52 | 0.05 | 32.9 % |
| gzip | text/64KiB | SharpCompress | default | 1.793 | 35 | 0.32 | 32.7 % |
| gzip | text/64KiB | SharpCompress | fastest | 0.440 | 142 | 0.33 | 35.6 % |
| gzip | text/64KiB | SharpCompress | best | 2.047 | 31 | 0.32 | 32.7 % |
| gzip | text/64KiB | SharpZipLib | default | 1.759 | 36 | 0.36 | 32.7 % |
| gzip | text/64KiB | SharpZipLib | fastest | 0.401 | 156 | 0.36 | 35.6 % |
| gzip | text/64KiB | SharpZipLib | best | 1.987 | 31 | 0.36 | 32.7 % |
| gzip | text/64KiB | OneCompress | default | 0.455 | 137 | 1.22 | 33.0 % |
| gzip | text/64KiB | OneCompress | fastest | 0.174 | 360 | 1.47 | 33.2 % |
| gzip | text/64KiB | OneCompress | best | 1.270 | 49 | 1.22 | 32.5 % |
| gzip | json/64KiB | OfficeIMO | fastest | 0.097 | 644 | 1.04 | 22.0 % |
| gzip | json/64KiB | OfficeIMO | fast | 0.115 | 546 | 1.03 | 19.6 % |
| gzip | json/64KiB | OfficeIMO | default | 0.187 | 335 | 1.03 | 18.3 % |
| gzip | json/64KiB | OfficeIMO | best | 0.380 | 164 | 1.06 | 17.5 % |
| gzip | json/64KiB | OfficeIMO | smallest | 0.891 | 70 | 1.13 | 17.0 % |
| gzip | json/64KiB | System.IO.Compression | default | 0.231 | 270 | 0.04 | 17.9 % |
| gzip | json/64KiB | System.IO.Compression | fastest | 0.075 | 837 | 0.05 | 27.2 % |
| gzip | json/64KiB | System.IO.Compression | best | 0.491 | 127 | 0.04 | 17.6 % |
| gzip | json/64KiB | SharpCompress | default | 0.679 | 92 | 0.31 | 18.2 % |
| gzip | json/64KiB | SharpCompress | fastest | 0.353 | 177 | 0.32 | 22.5 % |
| gzip | json/64KiB | SharpCompress | best | 1.809 | 35 | 0.31 | 17.5 % |
| gzip | json/64KiB | SharpZipLib | default | 0.729 | 86 | 0.35 | 18.0 % |
| gzip | json/64KiB | SharpZipLib | fastest | 0.238 | 262 | 0.35 | 22.5 % |
| gzip | json/64KiB | SharpZipLib | best | 1.736 | 36 | 0.35 | 17.5 % |
| gzip | json/64KiB | OneCompress | default | 0.209 | 300 | 1.21 | 18.4 % |
| gzip | json/64KiB | OneCompress | fastest | 0.116 | 538 | 1.47 | 20.2 % |
| gzip | json/64KiB | OneCompress | best | 0.425 | 147 | 1.21 | 17.5 % |
| gzip | csv/64KiB | OfficeIMO | fastest | 0.163 | 384 | 1.05 | 37.1 % |
| gzip | csv/64KiB | OfficeIMO | fast | 0.185 | 338 | 1.04 | 34.7 % |
| gzip | csv/64KiB | OfficeIMO | default | 0.301 | 208 | 1.04 | 32.7 % |
| gzip | csv/64KiB | OfficeIMO | best | 0.750 | 83 | 1.07 | 31.7 % |
| gzip | csv/64KiB | OfficeIMO | smallest | 1.635 | 38 | 1.13 | 31.2 % |
| gzip | csv/64KiB | System.IO.Compression | default | 0.371 | 169 | 0.05 | 33.1 % |
| gzip | csv/64KiB | System.IO.Compression | fastest | 0.128 | 488 | 0.06 | 49.7 % |
| gzip | csv/64KiB | System.IO.Compression | best | 0.907 | 69 | 0.05 | 32.7 % |
| gzip | csv/64KiB | SharpCompress | default | 1.345 | 46 | 0.32 | 33.1 % |
| gzip | csv/64KiB | SharpCompress | fastest | 0.460 | 136 | 0.33 | 38.9 % |
| gzip | csv/64KiB | SharpCompress | best | 2.554 | 24 | 0.32 | 32.5 % |
| gzip | csv/64KiB | SharpZipLib | default | 1.392 | 45 | 0.36 | 32.9 % |
| gzip | csv/64KiB | SharpZipLib | fastest | 0.429 | 146 | 0.36 | 38.9 % |
| gzip | csv/64KiB | SharpZipLib | best | 2.556 | 24 | 0.36 | 32.5 % |
| gzip | csv/64KiB | OneCompress | default | 0.368 | 170 | 1.22 | 33.2 % |
| gzip | csv/64KiB | OneCompress | fastest | 0.177 | 353 | 1.48 | 35.4 % |
| gzip | csv/64KiB | OneCompress | best | 0.815 | 77 | 1.22 | 32.2 % |
| gzip | sheet-xml/64KiB | OfficeIMO | fastest | 0.119 | 527 | 1.04 | 26.0 % |
| gzip | sheet-xml/64KiB | OfficeIMO | fast | 0.139 | 449 | 1.04 | 23.6 % |
| gzip | sheet-xml/64KiB | OfficeIMO | default | 0.193 | 324 | 1.04 | 21.2 % |
| gzip | sheet-xml/64KiB | OfficeIMO | best | 0.525 | 119 | 1.06 | 20.1 % |
| gzip | sheet-xml/64KiB | OfficeIMO | smallest | 2.477 | 25 | 1.12 | 19.9 % |
| gzip | sheet-xml/64KiB | System.IO.Compression | default | 0.339 | 184 | 0.05 | 21.5 % |
| gzip | sheet-xml/64KiB | System.IO.Compression | fastest | 0.096 | 654 | 0.05 | 33.4 % |
| gzip | sheet-xml/64KiB | System.IO.Compression | best | 1.102 | 57 | 0.04 | 21.1 % |
| gzip | sheet-xml/64KiB | SharpCompress | default | 0.826 | 76 | 0.32 | 21.2 % |
| gzip | sheet-xml/64KiB | SharpCompress | fastest | 0.377 | 166 | 0.32 | 26.5 % |
| gzip | sheet-xml/64KiB | SharpCompress | best | 2.933 | 21 | 0.32 | 20.6 % |
| gzip | sheet-xml/64KiB | SharpZipLib | default | 0.866 | 72 | 0.35 | 20.8 % |
| gzip | sheet-xml/64KiB | SharpZipLib | fastest | 0.273 | 229 | 0.36 | 26.5 % |
| gzip | sheet-xml/64KiB | SharpZipLib | best | 2.881 | 22 | 0.35 | 20.6 % |
| gzip | sheet-xml/64KiB | OneCompress | default | 0.239 | 262 | 1.22 | 21.2 % |
| gzip | sheet-xml/64KiB | OneCompress | fastest | 0.140 | 446 | 1.47 | 25.2 % |
| gzip | sheet-xml/64KiB | OneCompress | best | 0.774 | 81 | 1.22 | 20.1 % |
| gzip | media/64KiB | OfficeIMO | fastest | 0.090 | 692 | 1.16 | 100.1 % |
| gzip | media/64KiB | OfficeIMO | fast | 0.088 | 711 | 1.16 | 100.1 % |
| gzip | media/64KiB | OfficeIMO | default | 0.097 | 646 | 1.16 | 100.1 % |
| gzip | media/64KiB | OfficeIMO | best | 0.096 | 651 | 1.16 | 100.1 % |
| gzip | media/64KiB | OfficeIMO | smallest | 0.095 | 654 | 1.16 | 100.1 % |
| gzip | media/64KiB | System.IO.Compression | default | 0.480 | 130 | 0.16 | 100.1 % |
| gzip | media/64KiB | System.IO.Compression | fastest | 0.313 | 199 | 0.29 | 105.5 % |
| gzip | media/64KiB | System.IO.Compression | best | 0.601 | 104 | 0.16 | 100.1 % |
| gzip | media/64KiB | SharpCompress | default | 0.954 | 66 | 0.43 | 100.1 % |
| gzip | media/64KiB | SharpCompress | fastest | 0.947 | 66 | 0.43 | 100.1 % |
| gzip | media/64KiB | SharpCompress | best | 0.947 | 66 | 0.43 | 100.1 % |
| gzip | media/64KiB | SharpZipLib | default | 0.693 | 90 | 0.50 | 100.1 % |
| gzip | media/64KiB | SharpZipLib | fastest | 0.667 | 94 | 0.50 | 100.1 % |
| gzip | media/64KiB | SharpZipLib | best | 0.689 | 91 | 0.50 | 100.1 % |
| gzip | media/64KiB | OneCompress | default | 0.092 | 680 | 1.27 | 100.0 % |
| gzip | media/64KiB | OneCompress | fastest | 0.102 | 611 | 1.52 | 100.0 % |
| gzip | media/64KiB | OneCompress | best | 0.671 | 93 | 1.27 | 100.0 % |
| gzip | text/4MiB | OfficeIMO | fastest | 14.803 | 270 | 4.52 | 34.0 % |
| gzip | text/4MiB | OfficeIMO | fast | 20.212 | 198 | 4.43 | 32.0 % |
| gzip | text/4MiB | OfficeIMO | default | 34.409 | 116 | 4.42 | 31.8 % |
| gzip | text/4MiB | OfficeIMO | best | 106.207 | 38 | 5.66 | 30.8 % |
| gzip | text/4MiB | OfficeIMO | smallest | 117.608 | 34 | 8.88 | 30.8 % |
| gzip | text/4MiB | System.IO.Compression | default | 45.708 | 88 | 3.24 | 31.0 % |
| gzip | text/4MiB | System.IO.Compression | fastest | 9.837 | 407 | 3.77 | 44.2 % |
| gzip | text/4MiB | System.IO.Compression | best | 97.530 | 41 | 3.25 | 31.2 % |
| gzip | text/4MiB | SharpCompress | default | 142.255 | 28 | 3.52 | 31.1 % |
| gzip | text/4MiB | SharpCompress | fastest | 44.141 | 91 | 3.67 | 35.0 % |
| gzip | text/4MiB | SharpCompress | best | 169.519 | 24 | 3.51 | 31.0 % |
| gzip | text/4MiB | SharpZipLib | default | 142.204 | 28 | 3.82 | 31.1 % |
| gzip | text/4MiB | SharpZipLib | fastest | 39.517 | 101 | 3.99 | 35.0 % |
| gzip | text/4MiB | SharpZipLib | best | 168.191 | 24 | 3.81 | 31.0 % |
| gzip | text/4MiB | OneCompress | default | 42.736 | 94 | 6.61 | 31.9 % |
| gzip | text/4MiB | OneCompress | fastest | 16.858 | 237 | 6.87 | 32.1 % |
| gzip | text/4MiB | OneCompress | best | 120.370 | 33 | 6.58 | 31.0 % |
| gzip | json/4MiB | OfficeIMO | fastest | 9.603 | 417 | 3.92 | 20.8 % |
| gzip | json/4MiB | OfficeIMO | fast | 12.736 | 314 | 3.81 | 18.3 % |
| gzip | json/4MiB | OfficeIMO | default | 20.434 | 196 | 3.74 | 16.9 % |
| gzip | json/4MiB | OfficeIMO | best | 36.296 | 110 | 4.42 | 16.3 % |
| gzip | json/4MiB | OfficeIMO | smallest | 77.241 | 52 | 6.01 | 15.8 % |
| gzip | json/4MiB | System.IO.Compression | default | 21.547 | 186 | 2.66 | 16.4 % |
| gzip | json/4MiB | System.IO.Compression | fastest | 6.414 | 624 | 3.04 | 26.0 % |
| gzip | json/4MiB | System.IO.Compression | best | 40.315 | 99 | 2.65 | 16.1 % |
| gzip | json/4MiB | SharpCompress | default | 58.529 | 68 | 2.94 | 16.8 % |
| gzip | json/4MiB | SharpCompress | fastest | 32.202 | 124 | 3.13 | 21.4 % |
| gzip | json/4MiB | SharpCompress | best | 145.512 | 27 | 2.91 | 15.9 % |
| gzip | json/4MiB | SharpZipLib | default | 62.365 | 64 | 3.10 | 16.7 % |
| gzip | json/4MiB | SharpZipLib | fastest | 25.324 | 158 | 3.32 | 21.4 % |
| gzip | json/4MiB | SharpZipLib | best | 143.741 | 28 | 3.07 | 15.9 % |
| gzip | json/4MiB | OneCompress | default | 23.261 | 172 | 6.02 | 17.0 % |
| gzip | json/4MiB | OneCompress | fastest | 10.349 | 387 | 6.34 | 18.9 % |
| gzip | json/4MiB | OneCompress | best | 38.884 | 103 | 5.98 | 16.1 % |
| gzip | csv/4MiB | OfficeIMO | fastest | 17.757 | 225 | 4.61 | 35.8 % |
| gzip | csv/4MiB | OfficeIMO | fast | 22.946 | 174 | 4.46 | 32.9 % |
| gzip | csv/4MiB | OfficeIMO | default | 37.497 | 107 | 4.36 | 30.8 % |
| gzip | csv/4MiB | OfficeIMO | best | 74.332 | 54 | 5.51 | 30.1 % |
| gzip | csv/4MiB | OfficeIMO | smallest | 153.605 | 26 | 8.55 | 29.7 % |
| gzip | csv/4MiB | System.IO.Compression | default | 35.886 | 111 | 3.24 | 31.1 % |
| gzip | csv/4MiB | System.IO.Compression | fastest | 11.576 | 346 | 3.91 | 47.7 % |
| gzip | csv/4MiB | System.IO.Compression | best | 78.250 | 51 | 3.22 | 30.6 % |
| gzip | csv/4MiB | SharpCompress | default | 107.958 | 37 | 3.51 | 30.9 % |
| gzip | csv/4MiB | SharpCompress | fastest | 43.817 | 91 | 3.78 | 37.6 % |
| gzip | csv/4MiB | SharpCompress | best | 219.864 | 18 | 3.49 | 30.4 % |
| gzip | csv/4MiB | SharpZipLib | default | 116.404 | 34 | 3.77 | 30.8 % |
| gzip | csv/4MiB | SharpZipLib | fastest | 40.220 | 99 | 4.08 | 37.6 % |
| gzip | csv/4MiB | SharpZipLib | best | 223.358 | 18 | 3.76 | 30.4 % |
| gzip | csv/4MiB | OneCompress | default | 42.775 | 94 | 6.58 | 31.1 % |
| gzip | csv/4MiB | OneCompress | fastest | 16.742 | 239 | 6.93 | 33.6 % |
| gzip | csv/4MiB | OneCompress | best | 82.508 | 48 | 6.53 | 29.9 % |
| gzip | sheet-xml/4MiB | OfficeIMO | fastest | 11.906 | 336 | 4.09 | 24.8 % |
| gzip | sheet-xml/4MiB | OfficeIMO | fast | 14.538 | 275 | 3.99 | 22.8 % |
| gzip | sheet-xml/4MiB | OfficeIMO | default | 21.032 | 190 | 3.88 | 20.2 % |
| gzip | sheet-xml/4MiB | OfficeIMO | best | 45.045 | 89 | 4.54 | 19.0 % |
| gzip | sheet-xml/4MiB | OfficeIMO | smallest | 215.384 | 19 | 6.22 | 18.9 % |
| gzip | sheet-xml/4MiB | System.IO.Compression | default | 27.058 | 148 | 2.79 | 19.8 % |
| gzip | sheet-xml/4MiB | System.IO.Compression | fastest | 7.826 | 511 | 3.31 | 32.7 % |
| gzip | sheet-xml/4MiB | System.IO.Compression | best | 91.669 | 44 | 2.79 | 19.7 % |
| gzip | sheet-xml/4MiB | SharpCompress | default | 75.008 | 53 | 3.07 | 20.0 % |
| gzip | sheet-xml/4MiB | SharpCompress | fastest | 33.125 | 121 | 3.28 | 25.3 % |
| gzip | sheet-xml/4MiB | SharpCompress | best | 238.190 | 17 | 3.04 | 19.2 % |
| gzip | sheet-xml/4MiB | SharpZipLib | default | 73.859 | 54 | 3.23 | 19.3 % |
| gzip | sheet-xml/4MiB | SharpZipLib | fastest | 26.516 | 151 | 3.48 | 25.3 % |
| gzip | sheet-xml/4MiB | SharpZipLib | best | 238.703 | 17 | 3.22 | 19.2 % |
| gzip | sheet-xml/4MiB | OneCompress | default | 24.359 | 164 | 6.14 | 20.0 % |
| gzip | sheet-xml/4MiB | OneCompress | fastest | 11.890 | 336 | 6.53 | 23.5 % |
| gzip | sheet-xml/4MiB | OneCompress | best | 57.608 | 69 | 6.08 | 18.6 % |
| gzip | media/4MiB | OfficeIMO | fastest | 5.972 | 670 | 19.83 | 100.0 % |
| gzip | media/4MiB | OfficeIMO | fast | 5.916 | 676 | 19.83 | 100.0 % |
| gzip | media/4MiB | OfficeIMO | default | 6.174 | 648 | 19.83 | 100.0 % |
| gzip | media/4MiB | OfficeIMO | best | 6.147 | 651 | 19.83 | 100.0 % |
| gzip | media/4MiB | OfficeIMO | smallest | 6.139 | 652 | 19.83 | 100.0 % |
| gzip | media/4MiB | System.IO.Compression | default | 47.284 | 85 | 18.00 | 100.0 % |
| gzip | media/4MiB | System.IO.Compression | fastest | 27.481 | 146 | 18.22 | 105.5 % |
| gzip | media/4MiB | System.IO.Compression | best | 52.399 | 76 | 18.00 | 100.0 % |
| gzip | media/4MiB | SharpCompress | default | 97.041 | 41 | 18.27 | 100.0 % |
| gzip | media/4MiB | SharpCompress | fastest | 94.701 | 42 | 18.27 | 100.0 % |
| gzip | media/4MiB | SharpCompress | best | 96.859 | 41 | 18.27 | 100.0 % |
| gzip | media/4MiB | SharpZipLib | default | 80.934 | 49 | 20.90 | 100.0 % |
| gzip | media/4MiB | SharpZipLib | fastest | 73.451 | 54 | 20.96 | 100.0 % |
| gzip | media/4MiB | SharpZipLib | best | 80.861 | 49 | 20.90 | 100.0 % |
| gzip | media/4MiB | OneCompress | default | 7.292 | 549 | 9.34 | 100.0 % |
| gzip | media/4MiB | OneCompress | fastest | 7.559 | 529 | 9.59 | 100.0 % |
| gzip | media/4MiB | OneCompress | best | 69.128 | 58 | 9.34 | 100.0 % |
| gzip | mixed/100MiB | OfficeIMO | fastest | 314.069 | 318 | 101.49 | 43.3 % |
| gzip | mixed/100MiB | OfficeIMO | fast | 397.667 | 251 | 99.21 | 41.4 % |
| gzip | mixed/100MiB | OfficeIMO | default | 627.016 | 159 | 97.77 | 40.1 % |
| gzip | mixed/100MiB | OfficeIMO | best | 1375.076 | 73 | 117.79 | 39.4 % |
| gzip | mixed/100MiB | OfficeIMO | smallest | 2948.155 | 34 | 169.21 | 39.2 % |
| gzip | mixed/100MiB | System.IO.Compression | default | 905.974 | 110 | 89.86 | 39.9 % |
| gzip | mixed/100MiB | System.IO.Compression | fastest | 328.320 | 305 | 201.36 | 51.4 % |
| gzip | mixed/100MiB | System.IO.Compression | best | 1820.463 | 55 | 89.72 | 39.7 % |
| gzip | mixed/100MiB | SharpCompress | default | 2406.838 | 42 | 90.21 | 39.9 % |
| gzip | mixed/100MiB | SharpCompress | fastest | 1263.869 | 79 | 94.32 | 44.0 % |
| gzip | mixed/100MiB | SharpCompress | best | 4300.432 | 23 | 89.77 | 39.5 % |
| gzip | mixed/100MiB | SharpZipLib | default | 2392.586 | 42 | 107.22 | 39.8 % |
| gzip | mixed/100MiB | SharpZipLib | fastest | 1051.557 | 95 | 112.19 | 44.0 % |
| gzip | mixed/100MiB | SharpZipLib | best | 4247.996 | 24 | 107.00 | 39.5 % |
| gzip | mixed/100MiB | OneCompress | default | 695.817 | 144 | 141.68 | 40.2 % |
| gzip | mixed/100MiB | OneCompress | fastest | 325.736 | 307 | 143.57 | 41.8 % |
| gzip | mixed/100MiB | OneCompress | best | 1824.963 | 55 | 140.79 | 39.3 % |

Streams one comparison library could not read from another (OfficeIMO must read every one; anything else is listed here)

None.
