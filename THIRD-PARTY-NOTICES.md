# Third-party notices

This repository contains no third-party source code. The two libraries below
are **optional peer dependencies**: they are installed by the application that
uses the `./xlsx` or `./xwbk` entry point, not bundled into this package. The
core entry point (`spreadsheet-core`) and `./csv` use neither.

Their licence terms are reproduced here so that anyone redistributing an
application built with those entry points has them in one place.

| Library | Used by | Version range | Licence | Licence relied on |
|---|---|---|---|---|
| [exceljs](https://github.com/exceljs/exceljs) | `spreadsheet-core/xlsx` | `^4.4.0` | MIT | MIT |
| [jszip](https://github.com/Stuk/jszip) | `spreadsheet-core/xwbk` | `^3.10.1` | MIT or GPL-3.0-or-later (dual) | **MIT** — this package elects the MIT option of the dual licence and imposes no GPL terms |

Their own dependencies come with them and carry their own terms: jszip uses
`pako` (MIT and Zlib); exceljs 4.4.0 pulls in packages under MIT, ISC,
BSD-3-Clause, Apache-2.0 and Unlicense, and one, `buffers` 0.1.1 (via
`unzipper` → `binary`), declares no licence in its package metadata. That is
recorded here as a known gap in exceljs's tree, not something this package
ships. Development-only tools (`typescript`, `vitest`, `@types/node`) are not
distributed.

## exceljs — MIT License

```text
The MIT License (MIT)

Copyright (c) 2014-2019 Guyon Roche

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.

```

## jszip — MIT License (elected option of the MIT / GPLv3 dual licence)

JSZip is dual licensed. At your choice you may use it under the MIT license *or* the GPLv3 license. This package uses it under the MIT license:

```text
The MIT License
===============

Copyright (c) 2009-2016 Stuart Knightley, David Duponchel, Franz Buchinger, António Afonso

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in
all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
THE SOFTWARE.
```
