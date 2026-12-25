# Memory: pyexcel-xlsx

Read with [AGENT.md](AGENT.md). This package implements pyexcel-io's binary xlsx/xlsm reader and writer using openpyxl; `pyexcel` is a higher-level consumer.

## Architecture and behavior
- `pyexcel_xlsx/__init__.py` registers readers for file/memory and raw content, and a writer for file/memory, via `IOPluginInfoChainV2`. The `get_data` and `save_data` helpers delegate to pyexcel-io and infer xlsx for streams without a type. With multiple format plugins installed, selection can matter; tests sometimes specify `library="pyexcel-xlsx"`.
- `xlsxr.py`: `XLSXBook` loads an openpyxl workbook and exposes named sheets; `XLSXBookInContent` wraps bytes in `BytesIO`. By default it skips sheets whose state is `hidden`, and skips hidden rows/columns using `SlowSheet`; setting `skip_hidden_row_and_column=False` selects the read-only fast path unless merged-cell detection is requested. `detect_merged_cells` selects `SlowSheet` and changes `data_only` to false; note that the load's `read_only` flag is controlled separately by `skip_hidden_row_and_column`. `MergedCell` tracks ranges and fills values while iterating. Check combinations of these options rather than assuming they are independent.
- `xlsxw.py` appends rows to an openpyxl write-only workbook and saves it on close. `book.py` separately provides a mutable openpyxl `Book`/`Sheet` wrapper; indexing a missing sheet creates it. It is not the registered streaming writer.
- `requirements.txt` declares `openpyxl>=2.6.1` and `pyexcel-io>=0.6.2`. The reader normally uses cached formula values (`data_only=True`); merged-cell detection changes that setting.

## Tests and maintenance
- `tests/` covers native and pyexcel paths, streams, formatters, filtering, hidden and merged cells, multi-sheet books and regressions; workbook fixtures are in `tests/fixtures/`. Some regression tests use the network or other format plugins. `tests/requirements.txt` includes `pytest`, `pyexcel`, `pyexcel-xls` and `xlrd==1.2.0`.
- From the repository root, `test.sh` runs coverage with pytest and doctest modules; tests may create files in the working directory. `lint.sh` and `format.sh` provide other checks.
- `.moban.yml` imports shared pyexcel-mobans configuration and explicitly maps targets including `README.rst`, `setup.py`, `docs/source/conf.py`, `MANIFEST.in`, `Pipfile`, `.gitignore` and `tests/requirements.txt`. Check the mapping, `.moban.d/` templates and `pyexcel-xlsx.yml` before changing generated outputs; shared configuration may define additional targets.