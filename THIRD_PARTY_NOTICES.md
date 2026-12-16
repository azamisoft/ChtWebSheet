# Third-Party Notices

This project depends on third-party packages. Their own license terms
continue to apply when they are used, bundled, or redistributed.

## Runtime Dependencies

| Package | Version | License |
| --- | ---: | --- |
| `exceljs` | 4.4.0 | MIT |
| `hyperformula` | 3.2.0 | GPL-3.0-only |
| `jquery` | 3.7.1 | MIT |
| `jszip` | 3.10.1 | MIT OR GPL-3.0-or-later |
| `lucide` | 0.468.0 | ISC |
| `pako` | 1.0.11 | MIT AND Zlib |
| `pcre2-wasm` | 10.50.0 | MIT with PCRE2 BSD-3-Clause notice below |

## Development Dependencies

| Package | Version | License |
| --- | ---: | --- |
| `@playwright/test` | 1.60.0 | Apache-2.0 |
| `ajv` | 8.20.0 | MIT |
| `vite` | 8.0.13 | MIT |

## Notes

The application currently bundles HyperFormula under its GPL-3.0-only
option. If the project is distributed with HyperFormula included, GPLv3
obligations apply to that distribution. A proprietary distribution would
need an appropriate commercial HyperFormula license or a replacement
calculation engine.

## PCRE2 WebAssembly

```text
MIT License

Copyright (c) 2026 gudoshnikovn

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
This package includes PCRE2 compiled to WebAssembly.

-------------------------------------------------------------------------------
PCRE2 — Perl-Compatible Regular Expressions
https://github.com/PCRE2Project/pcre2
SPDX-License-Identifier: BSD-3-Clause WITH PCRE2-exception

The basic library functions
Written by Philip Hazel

Copyright (c) 1997-2007 University of Cambridge
Copyright (c) 2007-2024 Philip Hazel
All rights reserved.

Redistribution and use in source and binary forms, with or without
modification, are permitted provided that the following conditions are met:

  * Redistributions of source code must retain the above copyright notices,
    this list of conditions and the following disclaimer.

  * Redistributions in binary form must reproduce the above copyright notices,
    this list of conditions and the following disclaimer in the documentation
    and/or other materials provided with the distribution.

  * Neither the name of the University of Cambridge nor the names of any
    contributors may be used to endorse or promote products derived from this
    software without specific prior written permission.

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS"
AND ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE
IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE
ARE DISCLAIMED. IN NO EVENT SHALL THE COPYRIGHT OWNER OR CONTRIBUTORS BE
LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR
CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF
SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA, OR PROFITS; OR BUSINESS
INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY, WHETHER IN
CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE)
ARISING IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF ADVISED OF THE
POSSIBILITY OF SUCH DAMAGE.

EXEMPTION FOR BINARY LIBRARY-LIKE PACKAGES
The second condition in the BSD licence (covering binary redistributions) does
not apply all the way down a chain of software. If binary package A includes
PCRE2, it must respect the condition, but if package B is software that
includes package A, the condition is not imposed on package B unless it uses
PCRE2 independently.
-------------------------------------------------------------------------------
```
