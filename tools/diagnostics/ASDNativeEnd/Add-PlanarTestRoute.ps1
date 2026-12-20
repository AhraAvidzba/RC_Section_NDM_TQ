# ДЛЯ ТЕСТОВ. Передаёт плоские нагрузки связанному решателю только в тестовой копии.
param([Parameter(Mandatory)][string]$Source)

$route = 'HasSpatialLoads = (mInputs(index).torque <> 0# Or mInputs(index).qx <> 0# Or mInputs(index).qy <> 0#)'
if ($Source.Split([string[]]@($route), [StringSplitOptions]::None).Length -ne 2) {
    throw 'Не найдена единственная точка выбора решателя.'
}
$Source.Replace($route, "HasSpatialLoads = True ' ДЛЯ ТЕСТОВ. Все сочетания проходят через связанный расчёт.")
