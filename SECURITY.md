# Security Policy

## Scope

Reports are accepted for database connection handling, credential storage, migration behavior, data integrity, file handling and the desktop application.

## Reporting

Do not publish database credentials, connection strings, customer records, database backups or exploitable details in public issues.

Use GitHub private vulnerability reporting / Security Advisories for this repository when enabled. If unavailable, contact the maintainer privately through the GitHub profile. Include the affected commit, impact, prerequisites and a minimal reproduction using synthetic databases.

## Credential handling

- Keep `DBConfig_Origem.ini` and `DBConfig_Destino.ini` local to the executable.
- Do not commit real usernames, passwords, server names or database paths.
- If a credential that may still be valid was committed previously, rotate it. Removing a file from the current branch does not erase it from Git history.
- Use isolated test databases and verified backups.

## Data integrity

The current migration code deletes destination table rows before copying data. Treat the destination as destructive input to the migration process. Always verify backups and test recovery procedures before production use.
