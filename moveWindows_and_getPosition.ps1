# Скрипт: moveWindows_and_getPosition.ps1
# Назначение: Перемещает окна и изменяет их размер (Width, Height) на основе файла RequiredWindowPositions.set

# 1. Импорт библиотеки User32 для SetWindowPos
Add-Type @"
using System;
using System.Runtime.InteropServices;

public class User32 {
    [DllImport("user32.dll")]
    public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

    public const int SWP_NOZORDER = 0x0004;
    public const int SWP_NOACTIVATE = 0x0010;
}
"@

# 2. Определение путей
$currentScriptPath = $MyInvocation.MyCommand.Path
$scriptDir = Split-Path -Path $currentScriptPath -Parent
$outputFileName = "RequiredWindowPositions.set"
$outputFilePath = Join-Path -Path $scriptDir -ChildPath $outputFileName

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Запуск: Перемещение и изменение размеров окон" -ForegroundColor Cyan
Write-Host "Файл конфигурации: $outputFileName" -ForegroundColor Yellow
Write-Host "----------------------------------------" -ForegroundColor Gray

# 3. Проверка наличия файла
if (-not (Test-Path $outputFilePath)) {
    Write-Host "ОШИБКА: Файл $outputFileName не найден в папке $scriptDir" -ForegroundColor Red
    Write-Host "Сначала запустите скрипт ListOpenWindows.ps1 для генерации файла." -ForegroundColor Yellow
    Read-Host "Нажмите Enter для выхода"
    exit
}

# 4. Чтение файла и обработка
$lines = Get-Content -Path $outputFilePath -Encoding UTF8
$count = 0

foreach ($line in $lines) {
    # Пропускаем пустые строки и комментарии (начинаются с #)
    if ([string]::IsNullOrWhiteSpace($line) -or $line.StartsWith('#')) {
        continue
    }

    $parts = $line -split ';'

    # Ожидаем 6 полей: Имя;Монитор;Left;Top;Width;Height
    if ($parts.Count -lt 6) {
        Write-Host "Пропущена некорректная строка: $line" -ForegroundColor Yellow
        continue
    }

    $appName = $parts[0].Trim()
    $targetLeft = [int]$parts[2]
    $targetTop = [int]$parts[3]
    $targetWidth = [int]$parts[4]
    $targetHeight = [int]$parts[5]

    Write-Host "Настройка окна: $appName (Цель: X=$targetLeft, Y=$targetTop, W=$targetWidth, H=$targetHeight)" -ForegroundColor Gray

    try {
        # Поиск процесса по имени
        $process = Get-Process -Name $appName -ErrorAction Stop

        # Проверяем наличие главного окна
        if ($process.MainWindowHandle -ne [IntPtr]::Zero) {
            $hWnd = $process.MainWindowHandle

            # Применение позиции и размера через SetWindowPos
            $success = [User32]::SetWindowPos(
                $hWnd, 
                [IntPtr]::Zero, 
                $targetLeft, 
                $targetTop, 
                $targetWidth, 
                $targetHeight, 
                [User32]::SWP_NOZORDER -bor [User32]::SWP_NOACTIVATE
            )

            if ($success) {
                Write-Host "  -> ОК: Окно перемещено и изменено." -ForegroundColor Green
            } else {
                Write-Host "  -> Ошибка API Windows при изменении параметров." -ForegroundColor Red
            }
            $count++
        } else {
            Write-Host "  -> ВНИМАНИЕ: Процесс запущен, но окно скрыто или свернуто." -ForegroundColor Yellow
        }

    } catch {
        Write-Host "  -> ОШИБКА: Процесс '$appName' не найден или ошибка доступа." -ForegroundColor Red
    }
}

Write-Host "----------------------------------------" -ForegroundColor Gray
Write-Host "Готово. Обработано окон: $count" -ForegroundColor Green

# 5. Добавление комментариев в файл (без функции, просто код в конце)
$hasHeader = $false
if ($lines.Count -gt 0 -and $lines[0].StartsWith("# Файл конфигурации")) {
    $hasHeader = $true
}

if (-not $hasHeader) {
    $header = "# Файл конфигурации для скрипта moveWindows_and_getPosition.ps1"
    $header += "`n# Формат строки: ИмяПроцесса;НомерМонитора;Left;Top;Width;Height"
    $header += "`n# Пример: chrome.exe;2;1920;0;1024;768"
    $header += "`n# Примечание: Ширина (Width) и Высота (Height) — это размеры окна в пикселях."
    $header += "`n# Примечание: Номер монитора используется в ListOpenWindows.ps1, здесь важен только процесс."
    
    # Перезаписываем файл с заголовком
    Set-Content -Path $outputFilePath -Value ($header + "`n" + ($lines -join "`n")) -Encoding UTF8
    Write-Host "Добавлены пояснения в начало файла $outputFileName" -ForegroundColor Green
}

Read-Host "Нажмите Enter для выхода"
