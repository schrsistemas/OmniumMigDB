# Contributing

Thank you for considering a contribution to OmniumMigDB.

## Project scope

OmniumMigDB is a Delphi VCL desktop application that currently uses FireDAC Batch Move and Firebird-specific metadata and DDL. Contributions that add support for another database engine must include the corresponding metadata queries, DDL behavior, compatibility notes and tests; changing only connection parameters is insufficient.

## Development environment

- Windows.
- A Delphi IDE compatible with the supplied VCL project.
- FireDAC and the Firebird driver.
- Test databases isolated from production.

Open `OmniumMigDB.dproj` in the Delphi IDE and build the configured Win32 target. No automated Delphi build or test pipeline was identified in this repository, so report the exact IDE/compiler version and configuration used for validation.

## Safety requirements

The current migration implementation deletes rows from destination tables before copying source data. It also changes trigger and foreign-key state during the operation.

- Never test against production databases.
- Take and verify backups of both source and destination before migration tests.
- Use disposable databases with synthetic data.
- Include checks for row counts, constraints, triggers, generators and indexes.
- Do not commit `DBConfig_Origem.ini`, `DBConfig_Destino.ini`, real database files, logs or customer data.
- Keep local configuration beside the executable; these files are ignored by Git.

## Changes

For external contributions, discuss significant changes before implementation and provide a focused patch with:
- the problem and expected behavior;
- affected Delphi units and Firebird versions;
- reproducible steps;
- test database setup and results;
- compatibility and recovery implications.

Maintainer-owned maintenance may follow the repository owner's direct-to-default-branch workflow. This does not waive testing or backup requirements.

See [SECURITY.md](SECURITY.md) before reporting vulnerabilities.
