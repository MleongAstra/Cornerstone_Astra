# Migration Notes

## Runtime Secrets

Scheduled tasks should run through `scripts\Invoke-WithKeyVaultEnv.ps1`.

Required bootstrap variables on the target VM:

- `AZURE_KEY_VAULT_NAME`
- `AZURE_TENANT_ID`
- `AZURE_CLIENT_ID`
- `AZURE_CLIENT_SECRET`

The wrapper reads `.migration\keyvault-secrets.json`, loads each listed Key Vault secret into the process environment, then executes the original task command.

## Secret Mapping

- `Azure_SQL_id` -> `azure-sql-id`
- `Azure_SQL_password` -> `azure-sql-password`
- `SFTP_PASS` -> `cornerstone-astra-sftp-password`

## Target Task Import

Import task XML disabled first. During import, rewrite source paths to the target repo root and wrap actions with `scripts\Invoke-WithKeyVaultEnv.ps1`.
