# ==============================================================================
# Скрипт: ListOpenWindows.ps1
# Назначение: Сбор координат открытых окон и сохранение в RequiredWindowPositions.set
# Логика обновления файла: 
#   - Сохраняются строки: начинающиеся с '#', строки только из пробелов, пустые строки.
#   - Удаляются все остальные строки (данные старых окон).
#   - Затем записываются новые данные.
# ==============================================================================

# --- 1. ИМПОРТ БИБЛИОТЕКИ WINDOWS API ---
Add-Type @"
using System;
using System.Runtime.InteropServices;

public class NativeMethods {
    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }
}
"@

# --- 2. ОПРЕДЕЛЕНИЕ ПУТЕЙ ---
$currentScriptPath = $MyInvocation.MyCommand.Path
$scriptDir = Split-Path -Path $currentScriptPath -Parent
$outputFileName = "RequiredWindowPositions.set"
$outputFilePath = Join-Path -Path $scriptDir -ChildPath $outputFileName

Write-Host "Сбор данных о окнах..." -ForegroundColor Green
Write-Host "Файл сохранения: $outputFilePath" -ForegroundColor Cyan

# --- 3. ЛОГИКА ОЧИСТКИ ФАЙЛА (НОВАЯ ФУНКЦИОНАЛЬНОСТЬ) ---
if (Test-Path $outputFilePath) {
    try {
        # Читаем все строки из файла
        $rawLines = Get-Content -Path $outputFilePath -Encoding UTF8 -ErrorAction SilentlyContinue

        if ($rawLines -ne $null -and $rawLines.Count -gt 0) {
            # Фильтруем строки по вашим правилам:
            # 1. Начинаются с '#'
            # 2. Состоят ТОЛЬКО из пробелов (Trim() будет пустой строкой)
            # 3. Являются пустыми (IsNullOrEmpty)
            $preservedLines = $rawLines | Where-Object {
                $_ -match '^\s*#' -or [string]::IsNullOrWhiteSpace($_)
            }

            # Записываем обратно только сохраненные строки
            # Используем Set-Content, чтобы перезаписать файл очищенным контентом
            if ($preservedLines.Count -gt 0) {
                $preservedLines | Set-Content -Path $outputFilePath -Encoding UTF8
                Write-Host "Файл очищен. Оставлены только комментарии и пустые строки." -ForegroundColor Gray
            } else {
                # Если сохраненных строк нет (файл был чистым мусором), делаем файл пустым
                "" | Set-Content -Path $outputFilePath -Encoding UTF8
            }
        }
    }
    catch {
        Write-Host "Внимание: Не удалось прочитать файл для очистки. $_" -ForegroundColor Yellow
        # Если ошибка чтения (например, файл занят), создаем пустой файл для дальнейшей работы
        "" | Set-Content -Path $outputFilePath -Encoding UTF8 -Force
    }
} else {
    # Если файла не существует, создаем пустой
    "" | Set-Content -Path $outputFilePath -Encoding UTF8
    Write-Host "Файл создан заново." -ForegroundColor Gray
}

# --- 4. ПОЛУЧЕНИЕ СПИСКА ПРОЦЕССОВ И ОКОН ---
$processes = Get-Process | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero }
$results = @()
$count = 0

foreach ($proc in $processes) {
    $count++
    Write-Host "[$count] Обработка: $($proc.Name) (PID: $($proc.Id))" -ForegroundColor Gray
    try {
        $rect = New-Object NativeMethods+RECT
        $success = [NativeMethods]::GetWindowRect($proc.MainWindowHandle, [ref]$rect)

        if ($success) {
            $width = $rect.Right - $rect.Left
            $height = $rect.Bottom - $rect.Top

            # --- 5. ОПРЕДЕЛЕНИЕ НОМЕРА МОНИТОРА ---
            $monitorNumber = 1
            try {
                $screenWidth = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds.Width
                if ($rect.Left -lt 0) {
                    $monitorNumber = 2
                } elseif ($rect.Left -gt $screenWidth) {
                    $monitorNumber = 2
                }
            }
            catch {
                $monitorNumber = 1
            }

            $results += [PSCustomObject]@{
                AppName = $proc.Name
                PID = $proc.Id
                MonitorNumber = $monitorNumber
                Left = $rect.Left
                Top = $rect.Top
                Width = $width
                Height = $height
            }

            # Форматирование строки для файла
            $lineToWrite = "$($proc.Name);$monitorNumber;$($rect.Left);$($rect.Top);$width;$height"
            
            # Записываем новые данные в конец файла (после сохранения комментариев)
            Add-Content -Path $outputFilePath -Value $lineToWrite -Encoding UTF8
        }
    }
    catch {
        Write-Host "Ошибка при чтении данных для $($proc.Name): $_" -ForegroundColor Red
    }
}

# --- 6. ВЫВОД РЕЗУЛЬТАТОВ ---
Write-Host "`nНайдено активных окон: $($results.Count)" -ForegroundColor Green
if ($results.Count -gt 0) {
    $results | Format-Table -AutoSize -Wrap
}

# --- 7. ЗАВЕРШЕНИЕ ---
Write-Host "----------------"
Write-Host "Файл '$outputFileName' обновлен (старые данные удалены, новые записаны)." -ForegroundColor Cyan
Write-Host "Нажмите любую клавишу для закрытия программы..." -ForegroundColor Cyan
$null = Read-Host
