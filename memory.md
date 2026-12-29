# Memory: pyexcel-ods

Read alongside [AGENT.md](AGENT.md). This package provides an ODS reader and writer for pyexcel-io using `odfpy`. It can also be used through pyexcel or directly through `pyexcel_ods.get_data()` and `save_data()`.

## Registration and data flow
- `pyexcel_ods/__init__.py` registers binary `ods` plugins using `IOPluginInfoChainV2`: `odsr.ODSBook` reads file and memory locations, `odsr.ODSBookInContent` reads raw content, and `odsw.ODSWriter` writes file and memory locations. An older `IOPluginInfoChain` is also instantiated, but no legacy handlers are added here.
- The standalone helpers delegate to `pyexcel_io.io.get_data` and `store_data`; when given a stream without an explicit file type, they default to `ods`. When multiple ODS plugins are installed, integration tests can select this one with `library="pyexcel-ods"` for reading or the corresponding destination library option for writing.
- `odsr.py`: `ODSBook` loads the document with `odf.opendocument.load` and exposes named tables through `NamedContent`; `ODSBookInContent` wraps bytes in `BytesIO`. `ODSSheet` iterates rows and expands repeated columns, converts typed values with `pyexcel_io.service`, optionally converts integral floats to integers, joins text paragraphs with newlines, and excludes annotation paragraphs. Preserve the third-party Apache license notice when editing this module.
- `odsw.py`: `ODSWriter` builds an `OpenDocumentSpreadsheet`; `ODSSheetWriter` creates tables and rows, maps Python types via `pyexcel_io.service`, and writes each line as a separate paragraph. CRLF, CR, and LF each count as one line break. Empty lines are retained. Tabs and significant spaces are encoded as ODF whitespace elements. Closing a sheet adds its table to the book; closing the writer writes the document. Check type-conversion behavior and round trips when changing either path.
- The reader loads the document before pyexcel-io applies pagination; do not assume pagination or lazy iteration makes parsing constant-memory. The README says formatting, charts, and password-protected files are unsupported.

## Dependencies and tests
- Runtime dependencies are `pyexcel-io>=0.6.2` and `odfpy>=1.3.5`. Packaging metadata declares Python >=3.6; the README's Python 2 claim is stale and should not be treated as the current support declaration.
- `tests/` covers native and pyexcel integration, typed values, filters, formatters, multiple sheets, multiline text, binary content, repeated cells, and regressions. Fixtures live in `tests/fixtures/`. `tests/requirements.txt` lists test dependencies including pyexcel, psutil, pyexcel-xls, pytest, and pytest-cov.
- From the repository root, `test.sh` runs pytest with coverage and RST doctests. Some tests create files in the working directory; the network-dependent issue-23 test is skipped unless `TRAVIS` is set. Tests involving competing plugins may need compatible versions and explicit library selection.

## Generation and maintenance
- `.moban.yml` imports shared pyexcel-mobans configuration and uses `pyexcel-ods.yml`. Explicit generated targets include `README.rst`, `setup.py`, `docs/source/conf.py`, `.gitignore`, and `MANIFEST.in`. Check the configuration, local `.moban.d/` templates, and inherited targets before editing generated outputs.
- `changelog.yml` contains release history; `Makefile`, `lint.sh`, and `format.sh` provide development tooling. Consult the current files before making release or tooling changes.