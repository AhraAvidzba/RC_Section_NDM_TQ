Для повторения в чистом каталоге запустите приложенные три Test*.py/ps1 из tmp/material-consistency в корне проекта. Используйте Windows Python с NumPy и openpyxl для независимого чтения XML и Windows PowerShell 5.1 с Excel и AutoCAD 2023. Необходимы проектные tools/diagnostics/Test-CoupledSettingsParity.py, Check-UserNMTDemoFields.py и Test-UserNMTDemo.ps1. Начальные книги — Gate1946ASDValidatedPeak_20261201/docs/regression/Diagnostic.xlsm и UserDemo1881_NMT_20261130/Ready; контрольные таблицы и холодный пакет берутся из каталогов Gate1941 и Gate1946 на D:/CodexScratch/RC_Section_NDM_TQ. Побитовое сравнение полей с первой выдачей требует UserDemo1941_NMTQ_20261201/Ready.

python -B TestUserNMTQ1941.py --run Trial01 --gate 1946
python -B TestDeliverNMTQ1941.py verify --gate 1946
python -B TestDeliverNMTQ1941.py release --gate 1946
python -B TestDeliverNMTQ1941.py cad_retry --gate 1946
python -B TestDeliverNMTQ1941.py audit_cad --gate 1946
python -B TestDeliverNMTQ1941.py project --gate 1946

Для нового опыта нужен отдельный свободный каталог выдачи: процедуры защищают ранее полученные файлы от перезаписи. Executed-Gate1946CAD.ps1 — точный сценарий, созданный и вызванный процедурой cad_retry.
