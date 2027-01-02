# The Notion scripts and where each one reads

The data these scripts use is moving from the hosted database to a local data service, read through `local_tables.py`. A script is **repointed** when it reads that service.

| Script | State | Why |
|---|---|---|
| `journal_automation.py` | repointed | reads either store; `input.store` or `--store` says which |
| `sample_illustrations.py` | repointed | reads the local tables only |
| `local_tables.py`, `journal_table.py` | in use | the readers of the local service |
| `utils.py` | in use | shared helpers; its requests to the hosted database go with the last script that makes one |
| `todoist_migration.py` | not affected | works on CSV files and asks no database |
