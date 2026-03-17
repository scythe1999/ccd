===============SALES OFFICER==================


$env:DB_DRIVER = "ODBC Driver 17 for SQL Server"
$env:DB_SERVER = "172.16.0.15,43851"
$env:DB_NAME = "BDIAnalyticsVault"
$env:DB_TRUSTED_CONNECTION = "no"
$env:DB_UID = "BDI@DWvault0825"
$env:DB_PWD = "BDIVault@080425"

PYTHON "C:/Users/JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC/_PYTHON SCRIPTS/CCD/CCD_SO_XLSX_TO_DB.py"


===============PREMIUM ACCOUNTS==================


$env:DB_DRIVER = "ODBC Driver 17 for SQL Server"
$env:DB_SERVER = "172.16.0.15,43851"
$env:DB_NAME = "BDIAnalyticsVault"
$env:DB_TRUSTED_CONNECTION = "no"
$env:DB_UID = "BDI@DWvault0825"
$env:DB_PWD = "BDIVault@080425"

python "C:/Users/JUNWILL CANTILA/OneDrive - BRIGADA DISTRIBUTIONS INC/_PYTHON SCRIPTS/CCD/CCD_PREMIUM_XLSX_TO_DB.PY"

===============DISTRIBUTOR==================

$env:DB_DRIVER = "ODBC Driver 17 for SQL Server"
$env:DB_SERVER = "172.16.0.15,43851"
$env:DB_NAME = "BDIAnalyticsVault"
$env:DB_TRUSTED_CONNECTION = "no"
$env:DB_UID = "BDI@DWvault0825"
$env:DB_PWD = "BDIVault@080425"

python "C:/Users/JUNWILL CANTILA/OneDrive - BRIGADA DISTRIBUTIONS INC/_PYTHON SCRIPTS/CCD/CCD_DISTRIBUTOR_XLSX_TO_DB.PY.PY"