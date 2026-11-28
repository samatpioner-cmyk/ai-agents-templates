# Сохраняет API-ключ Yandex AI Studio и ID каталога в переменные пользователя Windows.
# Ключ вводится скрытно и не попадает ни в историю команд, ни в файлы.
# Запуск: правой кнопкой по файлу -> «Выполнить с помощью PowerShell».
$secure = Read-Host "Вставь секретную часть API-ключа Yandex AI Studio (ввод скрыт)" -AsSecureString
$key = [Runtime.InteropServices.Marshal]::PtrToStringBSTR(
    [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure))
if ([string]::IsNullOrWhiteSpace($key)) { Write-Host "Ключ пустой — ничего не сохранено."; exit 1 }
$folder = Read-Host "Вставь ID каталога Yandex Cloud (начинается с b1g…)"
if ([string]::IsNullOrWhiteSpace($folder)) { Write-Host "ID каталога пустой — ничего не сохранено."; exit 1 }
[Environment]::SetEnvironmentVariable("YANDEX_API_KEY", $key.Trim(), "User")
[Environment]::SetEnvironmentVariable("YANDEX_FOLDER_ID", $folder.Trim(), "User")
Write-Host "Готово. Закрой и заново открой терминал, затем запусти: opencode"
