# Atalho: o deploy agora e UM script central para todos os repositorios GAS.
# C:\DEV\Sheets\_deploy\gas-deploy.ps1 (login sem expirar, backup e conferencia antes/depois do push).
# Configuracao deste repositorio: gas-projects.json e, se houver, gas-deploy.config.json.
& 'C:\DEV\Sheets\_deploy\gas-deploy.ps1' -Repo $PSScriptRoot
