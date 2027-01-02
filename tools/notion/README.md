# The Notion scripts and where each one reads

The data these scripts use is moving from the hosted database to a local data service, read through `local_tables.py`. A script is **repointed** when it reads that service, and **to retire** when nothing is known to use it and the hosted database it needs will go.

| Script | State | Why |
|---|---|---|
| `journal_automation.py` | repointed | reads either store; `input.store` or `--store` says which |
| `sample_illustrations.py` | repointed | reads the local tables only |
| `local_tables.py`, `journal_table.py` | in use | the readers of the local service |
| `utils.py` | in use | shared helpers; its requests to the hosted database go with the last script that makes one |
| `todoist_migration.py` | not affected | works on CSV files and asks no database |
| `build_newsletter.py` | to retire | the newsletter pipeline of the content-management repo does this |
| `normalize_names.py`, `normalize_url.py` | to retire | the same pipeline does both |
| `articles_sync/` | to retire | its last sync was in May 2026; it copies between two hosted databases |
| `notion_databases_query.py`, `notion_databases_dump.py`, `notion_databases_clean.py` | to retire | list, export and tidy hosted databases, which the local service already holds |
| `notion_databases_add_editorial.py`, `notion_databases_editorial.py` | to retire | add and refresh calendar rows by hand; no Job runs them |
| `notion_excel_sync.py` | to retire | writes rows from a workbook into a hosted database; no Job runs it |

A script marked to retire still works as long as the hosted database does.
