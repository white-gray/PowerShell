<#
.SYNOPSIS
    Скрипт позводяет получить от host список запусков, перезагрузок и их причину. 

.DESCRIPTION
    Строится таблица в которой прописаны интервалы работы host, причины выключения; и устатновленые обновления системы.
		(вход/выход пользователя не отображается!)

	Получаем данные:
			- порядковый номер периода включения-выключения (number)
			- время включения (timeStart)
            - время выключения (timeEnd)
            - Длительность сеанса (timeWork)
            - Тип выключения (выключение, перезагрузка) (TypeOff)
            - Причина выключения (ShutdownWhy)
            - Процесс, инициировавший выключение (OffProcess)
            - Пользователь, инициировавший выключение (userMakeIt)
			- Комментарии (события цикла работы системы) (Comment)
			- В какое время и какие обновления установлены (upgradeInstall)
	
		
	Результаты HTML пропысываются в указанную папку (c:\Temp\AboutReboots по умолчанию).
	Есть возможность сохранить данныее в WMI
		При старте скрипта, предлагается удалить все файлы, или выброчно, в указанной директории. 
		Если этого не сделать, тогда создаются новые файлы с именем "имя_nextЧисло".
			
.OUTPUTS
	Exit codes
			0 : Success 
			20: Error: Can`t create namespace $NameSpace
			30: Error: Can`t access to delete $ClassName
			40: Error: Can`t create $ClassName
			50: Error: Can`t add property
			60: Error: The desired parameter(s) is not included in the reporting interval
			70: Error: The array $endArray is small!
			80: Error: It's name for directory wrong (or here is file testfile.txt			
			100: Error: Unknown
			
.NOTES
	Ориентировано на Win7-64, PowerShell 2 )  

	Запуск скрипта производить под правами Администратора
	Если собирается инфо с remote host, то необходимо обладать правами локального администратора на remote host
	
	Пояснения по содержимому:
		1) в строке  "$Events = Get-WinEvent -LogName system, security "  изначально рассматривалось security; но убрано, т.к. не использеутся в данном случае. 
				При восстановлении иметь в виду: у System и Security "свои", разные, RecordId
		2) деактивировано рассмотрение event 6xxx (в часности 6008), т.к. её рассмотрение не требуется, а замечена бага в том, что время при ID 6xxx верно, а RecordId почему-то прописывается не верный! И из-за этого при сортировке по RecordId перед ID 12 прописывается ID 6xxx с неверным (более поздним) временем. Но в проге данная ситуация решена-прописана; только необходимо включить все требуемые проверки.	
	
	v.1.0 
		- выводит данные в HTML	

	v.1.1
		- сохранени перед пропиской вывода данных WMI
		- выводит данные в HTML
		
	v.2.0 
		- выводит данные в HTML
		- выводит данные в WMI	

	v.2.1 
		- выводит данные в HTML исправлен вид таблицы
		- выводит данные в WMI внесены изменения	

	v.2.2 
		- выводит данные в HTML исправлен вид таблицы
		- выводит данные в WMI внесены изменения	
		- ускорен расчёт данных (не считает вся база $Eventы = get-winevent , а при необходимости делаются рассчёты периодов)

	v.2.3
		- "Диспетчер питания ядра инициировал завершение работы." перенесено и колонки 4 ("Тип выключения")  в колонку 5 (Причина выключения)
		- в колонку "Процесс, инициировавший выключение" добавлены время и дата инициализации
		- добавлен умуте 1075 "Отмена запроса на перезапуск/завершение работы компьютера". Прописывается в колонку "Процесс, инициировавший выключение"

	v.2.4
		- В колонке "Тип выключения" отображается только данная инфо (Выключение питания, Перезапустить,  Завершить работу , Система переходит в спящий режим. Причина перехода в спящий режим: Кнопка или крышка, Неожиданное отключение, ... ), и никакой иной
		- Вся иная инфо, пояснения, перенесена в поле "Комментарии (события цикла работы системы)"

	v.2.4.1
		- В колонке "Тип выключения" отображается только инфо: "Выключение питания", "Перезапустить",  "Завершить работу" , "Спящий режим", "Неожиданное отключение")		- 
		- Вся иная инфо и пояснения перенесены на другие поля.
		- В колонке "Тип выключения" прописывается "Не определено", если не найдено чёткого описания

#>





#=======================================================
#начальные переменные
#=============================================================================================================================================

$Global:WorkDir = 'c:\Temp\AboutReboots'		# Директория записи результатов
$Global:useDir = $Global:WorkDir				# Директория записи результатов дополнительно
$Global:addFileName = $null						# метка, которая добавляется к имени файла, если файл с таким именем уже есть
$Global:RemoteComp = $null						# имя машины (host) на котором проводится поиск инфо о времени работы
$Global:EventsErrors = $null					# имя файла, в который прописаны ошибки, которые наблюдалтсь в процессе
$Global:Events = $null							# имя полной базы событий
$Global:NameSpace = "CM_HW_Inv"					# имя провайдера для записи инфо в формате WMI
$Global:ClassName = "Ext_Reboots"				# имя класса для записи инфо в формате WMI
$Global:errorCodes=@{
	0="Success" ; 
	20="Error 20: Can``t create namespace $NameSpace" ; 
	30="Error 30: Can``t access to delete $ClassName" ; 
	40="Error 40: Can``t create $ClassName" ; 
	50="Error 50: Can``t add property" ; 
	60="Error 60: The desired parameter(s) is not included in the reporting interval" ; 
	70="Error 70: The array `$endArray is small!" ; 
	80="Error 80: It's name wrong for directory";
	100="Error 100: Unknown error"}			    # описчание ожидаемых ощибок
$OkWMI = $null






#=======================================================
#функции
#=============================================================================================================================================





#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- удаляем старьё

function removeOld
	{
		if (test-path $Global:WorkDir) {Remove-Item $Global:WorkDir"\*" -Confirm -ErrorAction SilentlyContinue -ErrorVariable +Global:EventsErrors | out-null}
	}



	
	
	


	
	
	#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- создание папки записи результатов

function setPathFile
    {
		$temp = read-host "`n`nДля записи результатов лучше использовать ОТДЕЛЬНУЮ ДИРЕКТОРИЮ,`n  т.к. ВСЕ файлы в ней могут быть стёрты!`nВведите пожалуйста директорию записи результатов`n   (при пустом вводе будет использоваться $Global:WorkDir\) "
        if ($temp.length -ne 0) 
            {
                $Global:WorkDir = $temp
            }
		$temp = $null
	#<--(begin) создание директории и проверка верно ли указали папку (пишется ли в неё)
        $err = $null
		if (-not (test-path $Global:WorkDir)) {new-item -type directory -path $Global:WorkDir -ErrorVariable err | out-null}
		if ((test-path $Global:WorkDir"\testfile$Global:addFileName.txt") -or (test-path $Global:WorkDir"\Events$Global:addFileName.txt") -or (test-path $Global:WorkDir"\EventId$Global:addFileName.txt") -or (test-path $Global:WorkDir"\end$Global:addFileName.txt") -or (test-path $Global:WorkDir"\EventsErrors$Global:addFileName.txt") -or (test-path $Global:WorkDir"\$Global:RemoteComp$Global:addFileName.html")) {$Global:addFileName = "_next1"; filesName}
		$temp = new-item -path $Global:WorkDir\testfile$Global:addFileName.txt -type "file" -ErrorVariable err
		if ($err -ne -$null)
			{
				ErrorQuit 80 		# не получается записать файл в указанную директорию, - возможно она не верна; или в ней есть данный файл
				setPathFile
				break
			}
		Remove-Item $Global:WorkDir"\testfile$Global:addFileName.txt" | out-null
		$Global:useDir = $temp.DirectoryName
		$temp = $null
	#-->(end) создание директории и проверка верно ли указали папку (пишется ли в неё)
	Write-Host "`nДиректория для записи результатов :  $Global:useDir"
	}
	

	
	
	
	
	
	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- определение добавки в имена файлов, если не хотят удалить имеющиеся (добавляется "_nextN", где N-номер; притом все файлы одной операции имеют одинаковую N )
	
function filesName
	{
		[int32]$simbolDigit = 0; [int32]$dicker = 0
		$Global:addFileName.GetEnumerator() | foreach { if ($_ -match "[0-9]") { $simbolDigit = ($simbolDigit*[math]::Pow(10,$dicker++)) + ($_ - 48) } }
		do
			{
				$temp = 0
				if (test-path $Global:WorkDir"\testfile$Global:addFileName.txt") 
					{
						$temp ++ 
						$Global:addFileName = ($Global:addFileName).Remove(5) 
						$Global:addFileName = ($Global:addFileName).Insert(($Global:addFileName.Length),$simbolDigit++)
					}
				if (test-path $Global:WorkDir"\Events$Global:addFileName.txt") 
					{
						$temp ++ 
						$Global:addFileName = ($Global:addFileName).Remove(5) 
						$Global:addFileName = ($Global:addFileName).Insert(($Global:addFileName.Length),$simbolDigit++)
					}	
				if (test-path $Global:WorkDir"\EventId$Global:addFileName.txt") 
					{
						$temp ++ 
						$Global:addFileName = ($Global:addFileName).Remove(5) 
						$Global:addFileName = ($Global:addFileName).Insert(($Global:addFileName.Length),$simbolDigit++)
					}	
				if (test-path $Global:WorkDir"\end$Global:addFileName.txt") 
					{
						$temp ++ 
						$Global:addFileName = ($Global:addFileName).Remove(5) 
						$Global:addFileName = ($Global:addFileName).Insert(($Global:addFileName.Length),$simbolDigit++)
					}	
				if (test-path $Global:WorkDir"\EventsErrors$Global:addFileName.txt") 
					{
						$temp ++ 
						$Global:addFileName = ($Global:addFileName).Remove(5) 
						$Global:addFileName = ($Global:addFileName).Insert(($Global:addFileName.Length),$simbolDigit++)
					}
				if (test-path $Global:WorkDir"\$Global:RemoteComp$Global:addFileName.html") 
					{
						$temp ++ 
						$Global:addFileName = ($Global:addFileName).Remove(5) 
						$Global:addFileName = ($Global:addFileName).Insert(($Global:addFileName.Length),$simbolDigit++)
					}					
			}
			while ($temp -ne 0)
			$temp = $null
	}
	


	
	
	

	



#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- составление таблицы рассматриваемых Events

Function calculateEventId 
    {
		$EventId = @()
		$EventId = get-winevent -FilterHashTable @{LogName='System'; id=1,12,13,19,41,42,109,1074,1075,7002} -ComputerName $Global:RemoteComp -ErrorAction SilentlyContinue -ErrorVariable +Global:EventsErrors | Sort-Object -Property RecordId -Descending
#		$EventId | Select-Object TimeCreated,Id,RecordId,Message > "$Global:WorkDir\EventId$Global:addFileName.txt"  				# запись контрольной инфо
		return $EventId
    }

	
	

	
	
	


#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- новая строки массива результатов endArray()
	
Function EventPropBegin
	{
	 $EventProp = @('---данныхНет---','---данныхНет---','---данныхНет---','---данныхНет---','---данныхНет---','---данныхНет---','---данныхНет---','---данныхНет---','---данныхНет---')	
	 return $EventProp
	}
	
	





	
	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- описание ошибок
	
Function ErrorQuit($ExitCode)
	{
		$Global:EventsErrors += "`n" + $Global:errorCodes.$ExitCode + "`n"
	}

	
	
	


	
	
	
	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- ступень определения $timeEnd предыдущего сеанса из-за бага при ID 6xxx (на ID 6xxx прописывается неверный номер события RecordID, при этом время указывается верно)


Function OffTime ($tempTimeEnd, $tempTimeStart)
    {
#Write-host "`nРасчёт OffTime.`nTo find the end of previous work. Now " '$tempTimeEnd = ' $tempTimeEnd ' , $tempTimeStart = ' $tempTimeStart
		$EventsMayBe = get-winevent -FilterHashTable @{LogName='System'; StartTime=$tempTimeStart ; EndTime=$tempTimeEnd} -ErrorAction SilentlyContinue | Sort-Object -Property RecordId -Descending
#$EventsMayBe | format-table -property RecordId, TimeCreated
		foreach ($EventMayBe in $EventsMayBe)
			{
				if ($EventMayBe.TimeCreated -le $tempTimeEnd) 
					{
						$TimeEventEnd = $EventMayBe.TimeCreated
						break
					}
				$TimeEventEnd = 'Время окончания работы системы не попало в рассматриваемый интервал'; ErrorQuit 60
				ErrorQuit 60 
#Write-Host 'Время окончания работы системы не попало в рассматриваемый интервал' 
			}
		return $TimeEventEnd
	}




	
	
	
	
	



	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- ступень определения $timeStart если оно не определено 


Function SeekTimeID12 ($SearchEndTime)
    {
#Write-Host "`n"'Расчёт SeekTimeID12 . Поступившие $SearchEndTime = ' $TimeCreateEvent
		$SearchStartTime = ($Global:EventId[($EventId.Length - 1)].TimeCreated).addDays(-7)
#Write-Host 'Дата и время начала поиска (указано с запасом 7 дней) $SearchStartTime = ' $SearchStartTime
		$EventsMayBe = get-winevent -FilterHashTable @{LogName='System'; StartTime=$SearchStartTime ; EndTime=$SearchEndTime} -ErrorAction SilentlyContinue | Sort-Object -Property RecordId -Descending
#$EventsMayBe | format-table -property RecordId, TimeCreated
		foreach ($EventMayBe in $EventsMayBe)
			{
				if ($EventMayBe.ID -eq 12) 
					{
						$timeEvent = $EventMayBe.TimeCreated
#Write-Host 'нашли событие запуска ' $timeEvent  ' , последнее событие ' $EventMayBe.RecordId
						break
					}
				$timeEvent = 'Время начала работы системы не попало в рассматриваемый интервал'
				ErrorQuit 60 
#Write-Host 'Время начала работы системы не попало в рассматриваемый интервал' 
			}
		return $timeEvent
    }

	
	
	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- вывод результатов (создание HTML file)
	
Function	resultPrintHTML ($endArray)
	{
		$pathFile = "$Global:WorkDir\$Global:RemoteComp$Global:addFileName.html"    # $Global:useDir\results $Global:WorkDir\$Global:RemoteComp$Global:addFileName.html
        Out-File -encoding "UTF8" -filepath $pathFile -inputobject '<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN"  "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<title>Results of viewing host</title>
</head><body>
<H2>The result of viewing host</H2> 
<caption>Host: <i><b><span style="color:#9acd32;">   ',  $Global:RemoteComp, '</span></b></i></caption>
<table  border="3" CELLSPACING="0" VALIGN="middle" CELLPADDING="9"><tr><th NOWRAP>Время включения</th><th NOWRAP>Время выключения</th><th NOWRAP>Длительность сеанса</th><th NOWRAP>Тип выключения</th><th NOWRAP>Причина выключения</th><th NOWRAP>Процесс, инициировавший выключение</th><th>Пользователь, инициировавший выключение</th><th NOWRAP>Комментарии (события цикла работы системы)</th><th NOWRAP>Установлены обновления</th></tr>'
         $q = 1; $ResArray=@()
		 While ($endArray[$q] -ne $null)
			{
				Add-Content -Encoding UTF8 -Path $pathFile -Value '<tr ALIGN="center">'
                $ResArray = $endArray[$q]
              #<--(begin) вывод времени старта, или сообщения.
				if ($ResArray[0].DateTime)
					{
						Add-Content -Encoding UTF8 -Path $pathFile -Value '<td>', $ResArray[0].DateTime, '</td>'				
					}
				Else
					{					
						Add-Content -Encoding UTF8 -Path $pathFile -Value '<td>', $ResArray[0], '</td>'				
					}
              #-->(end) вывод времени старта, или сообщения.
              #<--(begin) вывод времени окончания работы, или сообщения.
				if ($ResArray[1].DateTime)
					{
						Add-Content -Encoding UTF8 -Path $pathFile -Value '<td>', $ResArray[1].DateTime, '</td>'				
					}
				Else
					{					
						Add-Content -Encoding UTF8 -Path $pathFile -Value '<td>', $ResArray[1], '</td>'				
					}
              #-->(end) вывод времени окончания работы, или сообщения.
              #<--(begin) определение длительности работы.
					if (-not ($ResArray[2])) {$SeansLong =  'не определено: по нулям'}
					elseif ($ResArray[2].GetType().Name -eq  'TimeSpan') {$SeansLong = $ResArray[2].Days.ToString() + ' дней, ' + $ResArray[2].Hours + ' часов, '+ $ResArray[2].Minutes + ' минут, '+ $ResArray[2].Seconds + ' секунд '}
					elseif ($ResArray[2].GetType().Name -eq  'String') {$SeansLong =  'не определено: ' + $ResArray[2]}
              #-->(end) определение длительности работы
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td>', $SeansLong, '</td>'
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td ALIGN="left">', $ResArray[3], '</td>'
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td ALIGN="left">', $ResArray[4], '</td>'
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td ALIGN="left">', $ResArray[5], '</td>'
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td ALIGN="left">', $ResArray[6], '</td>'
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td ALIGN="left">', $ResArray[7], '</td>'
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '<td ALIGN="left">', $ResArray[8], '</td>'
				 $q++
				 $SeansLong = $null
                 Add-Content -Encoding UTF8 -Path $pathFile -Value '</tr>'
			}
        Add-Content -Encoding UTF8 -Path $pathFile -Value '</table></body></html>'
	}






	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- ввод результатов в WMI
	
Function	resultInWMI ($endArray)
	{
	#<--begin проверка нет ли уже такого имени WMI провайдеа, и если нет, то создайтся
		If (!(Get-WmiObject -Class "__NAMESPACE" -Namespace ("Root\" + $Global:NameSpace) -ErrorAction SilentlyContinue -ErrorVariable +Global:EventsErrors ))
#		If (!(Get-WmiObject -Class "__NAMESPACE" -Namespace ("Root\" + $Global:NameSpace)))
			{
				Try 
					{
						$Path = [WmiClass]"Root:__NAMESPACE"
						$newNameSpace = $Path.CreateInstance()
						$newNameSpace.Name = $Global:NameSpace
						$newNameSpace.Put() | Out-Null
					}
				Catch 
					{
						ErrorQuit 20
						if ($error -match 'Отказано в доступе') 
							{
								Write-Host "!!!`n`!!!!!`n!!!!!!!`n!!!!!!!!! для этого необходимо запустить Power Shell от имени пользователя с правами Администратор!!!!!!!!!`n!!!!!!!`n!!!!!`n!!!"
								return
							}
					}
			}
	#-->end проверка нет ли уже такого имени WMI провайдеа, и если нет, то создайтся
	#<--begin проверка нет ли уже такого WMI класса, и если есть, то удаляется
		If ((Get-WmiObject -Class $Global:ClassName -Namespace ("Root\" + $Global:NameSpace) -ErrorAction SilentlyContinue -ErrorVariable +Global:EventsErrors ))
			{
		#имеющийся класс удаляется
				Try {Remove-WmiObject -Class $Global:ClassName -Namespace ("Root\" + $Global:NameSpace) -ErrorAction SilentlyContinue -ErrorVariable +Global:EventsErrors }
				Catch {ErrorQuit 30}
			}
	#-->end проверка нет ли уже такого WMI класса, и если есть, то удаляется

	#<--begin прописка заголовков колонок в таблица WMI
		Try
			{
				$newClass = New-Object System.Management.ManagementClass (("Root\" + $Global:NameSpace), [String]::Empty, $null);
				$newClass["__CLASS"] = $Global:ClassName;
				$newClass.Qualifiers.Add("Static", $true);
				
				$newClass.Properties.Add("number", [System.Management.CimType]::String, $false)
				$newClass.Properties["number"].Qualifiers.Add("Key", $true)

				$newClass.Properties.Add("timeStart", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("timeEnd", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("timeWork", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("TypeOff", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("ShutdownWhy", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("OffProcess", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("userMakeIt", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("Comment", [System.Management.CimType]::String, $false)
				$newClass.Properties.Add("upgradeInstall", [System.Management.CimType]::String, $false)

				$newClass.Put() | Out-Null
			}
		Catch
			{ErrorQuit 40}	
	#-->end прописка заголовков колонок в таблица WMI
	#<--begin прописка заченией ячеек колонок в таблица WMI
		[int]$q = 1; $ResArray=@()
		While ($endArray[$q] -ne $null)			
			{
				$ResArray = $endArray[$q]
				Try
					{
			#<--begin изменение HTML символов типа переноса строк 
						for ($numb = 0; $numb -le 8; $numb++)
							{
								if ($ResArray[$numb] -eq $null -or $ResArray[$numb] -is [System.DateTime] -or $ResArray[$numb] -is [System.TimeSpan]) 
									{
										continue
									}
								if ($ResArray[$numb].Contains('<br>'))
									{
#Write-Host '---- <br> есть!'
										$ResArray[$numb] = $ResArray[$numb].replace("<br>","`n")
									}
								if ($ResArray[$numb].Contains('pre'))
									{
#Write-Host '---- <pre> есть!'
										$ResArray[$numb] = $ResArray[$numb].replace("<pre>"," ")
										$ResArray[$numb] = $ResArray[$numb].replace("</pre>"," ")
									}
							}
			#-->end изменение HTML символов типа переноса строк 

						Set-WmiInstance -Class $Global:ClassName -Namespace ("Root\" + $Global:NameSpace) -Arguments @{
																					number = [int]$q; 
																					timeStart = $ResArray[0]; 
																					timeEnd = $ResArray[1]; 
																					timeWork = $ResArray[2]; 
																					TypeOff = $ResArray[3]; 
																					ShutdownWhy = $ResArray[4]; 
																					OffProcess = $ResArray[5]; 
																					userMakeIt = $ResArray[6]; 
																					Comment = $ResArray[7];
																					upgradeInstall = $ResArray[8]}  -ErrorAction SilentlyContinue -ErrorVariable +Global:EventsErrors | Out-Null

					}
						Catch
							{ErrorQuit 50}
				$q++
			}
	#-->end прописка заченией ячеек колонок в таблица WMI
		return "OK!"
	}
	
	
	
	
	
	
	
#------------------------------------------------------------------------------------------------------------------------------------------------------	
#--------------------- основная функция, - рассмотр собранных events
	
Function	taskCount ($EventId) #($Events, $EventId)
	{	
		$endArray = @{0 = 'время включения','время выключения','Длительность сеанса','Тип выключения (выключение, перезагрузка)','Причина выключения','Процесс, инициировавший выключение','Пользователь, инициировавший выключение','Комментарии (описание цикла работы системы)', 'Обновления и время их установки'}
		$EventProp = EventPropBegin
		$string = 1			
		$timeStart = $null; $timeEnd =  $null; $timeWork = $null
		foreach ($Event in $EventId | Sort-Object -Property RecordId )
			{
				switch ($Event.Id)
					{
						1 							# Система вышла из спящего режима. Источник выхода: Кнопка питания
							{
#Write-Host "`nEvent 1 начало"
								if ($timeStart -eq $null) {$timeStart = $Event.TimeCreated}
								if ($Event.ProviderName -eq "Microsoft-Windows-Power-Troubleshooter")
									{
										$temp = $Event.Message.split()
											if ($Comment -eq $null)
												{
													$Comment = "" + $temp[0..4] + '<br>' + $temp[21..30] + "<br>"
												}
											Else
												{	
													$Comment += $temp[0..4] + '<br>' + $temp[21..30] + "<br>"
												}
									#	$Comment += $temp[7..20] + "<br>"   # убрано, так как там время указано UTC без правки на регион
										$temp = $null
									}
#Write-Host 'теперь $timeStart = ' $timeStart ' , $Comment = ' $Comment
#Write-Host "`nEvent 1 конец`n"
								break
							}
						12							# Запуск операционной системы 
							{
#Write-Host "`nEvent 12 начало"
								if ($timeStart -eq $null)
									{
										$timeStart= $Event.TimeCreated
#Write-Host 'теперь $timeStart = ' $timeStart
									}
								else
									{
										$timeStartID41= $Event.TimeCreated
										$RecordIdTimeCreatedPrevious = $tempRecordIdTimeCreatedPrevious
#Write-Host '$RecordIdTimeCreatedPrevious = ' $RecordIdTimeCreatedPrevious										
										$ShutdownWhyBack = $ShutdownWhy; $TypeOffBack = $TypeOff; $userMakeItBack = $userMakeIt; $OffProcessBack = $OffProcess; $CommentBack = $Comment; $upgradeInstallBack = $upgradeInstall
										$ShutdownWhy = $null; $TypeOff = $null; $userMakeIt = $null; $OffProcess = $null; $Comment = $null; $upgradeInstall = $null
#Write-Host 'теперь $timeStartID41 = ' $timeStartID41 ' ; $ShutdownWhyBack = ' $ShutdownWhyBack ' ; $TypeOffBack = ' $TypeOffBack ' ; $userMakeItBack = ' $userMakeItBack '; $OffProcessBack = ' $OffProcessBack ' ; $CommentBack = ' $CommentBack "`n"'а $ShutdownWhy ; $TypeOff ; $userMakeIt ; $OffProcess ; $Comment обнулились'
									}
							if ($Comment -eq $null)
								{
									$Comment = "Запуск опеnрационной системы<br>"
								}
							Else
								{	
									$Comment += "Запуск опеnрационной системы<br>"
								}
#								$Comment =  "Запуск опеnрационной системы<br>"

#Write-Host "`nEvent 12 конец`n"
								break
							}
							
						13							# Системное время завершения работы операционной системы
							{
#Write-Host "`nEvent 13 начало"
						#если система уже 2 раза стартовала, и код 12 уже рассмотрен 2 раза; но Event 41 не появился.... Там второй timeStart прописан в $timeStartID41, а в качестве $timeStart у нас пока первый старт
								if ($timeStartID41 -ne $null)
									{
								#<--(begin) определение $timeStart если оно не определено
										$tempShutdownWhy = $ShutdownWhy; $tempTypeOff = $TypeOff; $tempuserMakeIt = $userMakeIt; $tempOffProcess = $OffProcess; $tempComment = $Comment; $tempUpgradeInstall = $upgradeInstall
										$ShutdownWhy = $ShutdownWhyBack; $TypeOff= $TypeOffBack; $userMakeIt = $userMakeItBack; $OffProcess = $OffProcessBack; $Comment = $CommentBack + '<br> Завершение работы системы было неожиданным<br>' ; $upgradeInstall = $upgradeInstallBack
										if ($timeStart -eq $null)
											{
							#Write-Host "`n`n"'$timeStart = 0, расчёт $timeStart'
#$timeresulthDeemTimeStart = get-Date
												$timeStart =  SeekTimeID12 $TimeCreated41
												$timeStart = $timeStart[$timeStart.lenght-1]
												$timeStart = [DateTime] $timeStart
#$nowTime = get-Date
#Write-Host "`n"'         расчёт, TimeStart в одной из операций занял ' ($nowTime - $timeresulthDeemTimeStart)
#Write-Host 'получилось $timeStart = ' $timeStart
											}
								#-->(end) определение $timeStart если оно не определено		
								#<--(begin) $timeEnd предыдущего сеанса находится так из-за бага в том, что время при ID 6xxx верно, а RecordId почему-то прописывается неверный! И из-за этого при сортировке по RecordId перед ID 12 прописывается ID 6xxx с неверным (более поздним) временем
										if ($timeEnd -eq $null)
											{
							#Write-Host "`n`n"'$timeEnd = 0  - рассчитываем $timeEnd' 			

									#Write-Host '$timeStartID41 <> $null значит принимаеи $timeEnd = $timeStartID41' 
#$timeresulthDeemTimeEnd = get-Date
												$timeEnd =  OffTime $timeStartID41 $RecordIdTimeCreatedPrevious
												$timeEnd = $timeEnd[$timeEnd.lenght-1]
												$timeEnd = [DateTime] $timeEnd
#$nowTime = get-Date
#Write-Host "`n"'         расчёт, TimeEnd в одной из операций занял ' ($nowTime - $timeresulthDeemTimeEnd)
												}
								#-->(end)  $timeEnd предыдущего сеанса находится так из-за бага в том, что время при ID 6xxx верно, а RecordId почему-то прописывается неверный! И из-за этого при сортировке по RecordId перед ID 12 прописывается ID 6xxx с неверным (более поздним) временем
										if ($timeEnd -match 'Время окончания работы системы не попало в рассматриваемый интервал') 
											{
												if ($Comment -eq $null)
													{
														$Comment = 'Похоже при этом сеансе отключилось питание<br>'
													}
												Else
													{	
														$Comment += 'Похоже при этом сеансе отключилось питание<br>'
													}
											}
										else
											{
#Write-Host ' строка 414. $TypeOff =  ' $TypeOff ' , и $timeEnd.ToString() = ' $timeEnd.ToString()
												if ($Comment -eq $null)
													{
														$Comment = 'Похоже ' + $timeEnd.ToString() + ' отключилось питание<br>'
													}
												Else
													{	
														$Comment += 'Похоже ' + $timeEnd.ToString() + ' отключилось питание<br>'
													}
											}
										$timeWork = $timeEnd  - $timeStart
										if ($Comment -eq $null)
											{
												$Comment = '<br>В событиях указаны "Запуск ОС" без "Завершение работы" между ними. Видимо завершениеРаботыСистемы / перезапуск было неожиданным; и кроме этого, потом не был указан обязательный в таких случаях Event 41<br>'
											}
										Else
											{	
												$Comment += '<br>В событиях указаны "Запуск ОС" без "Завершение работы" между ними. Видимо завершениеРаботыСистемы / перезапуск было неожиданным; и кроме этого, потом не был указан обязательный в таких случаях Event 41<br>'
											}
										$ShutdownWhy += "<pre>Причина выключения непонятна</pre>"
										$TypeOff = "Неожиданное отключение"
											
						# обработка результатов
										$EventProp[0] = $timeStart
										$EventProp[1] = $timeEnd
										$EventProp[2] = $timeWork
										$EventProp[3] = $TypeOff
										$EventProp[4] = $ShutdownWhy
										$EventProp[5] = $OffProcess
										$EventProp[6] = $userMakeIt
										$EventProp[7] = $Comment
										$EventProp[8] = $upgradeInstall
						# занесение результатов в массив
										$endArray[$string]=$EventProp 
						#начало следующей строки таблицы
											$string ++
						#обнуляются НЕ все параметры, т.к. следующий процесс уже стартовал
											$timeStart = $timeStartID41
											$timeStartID41 = $null
											$EventProp = EventPropBegin	
												$timeEnd =  $null; $timeWork = $null
												$TimeCreated41 = 0; $ShutdownWhy = $null; $TypeOff = $null; $userMakeIt = $null; $OffProcess = $null
											$ShutdownWhy = $tempShutdownWhy; $TypeOff= $tempTypeOff; $userMakeIt = $tempuserMakeIt; $OffProcess = $tempOffProcess; $Comment = $tempComment; $upgradeInstall = $tempUpgradeInstall
									}

								$timeEnd = $Event.TimeCreated
								if ( $timeStart -eq $null)
									{
										ErrorQuit 60
										$timeStart = 'время запуска системы не попало в рассматриваемый интервал'
										if ($timeWork -eq $null)
                                            {
                                            $timeWork+= 'время запуска системы не попало в рассматриваемый интервал '
                                            }
                                        else
                                            {
                                            $timeWork = $timeWork.ToString()
                                            $timeWork += 'время запуска системы не попало в рассматриваемый интервал '
                                            }
									}
								else
									{
										$timeWork = $timeEnd  - $timeStart
									}
												if ($Comment -eq $null)
													{
														$Comment = 'Нормальное  завершения работы операционной системы<br>'
													}
												Else
													{	
														$Comment += 'Нормальное  завершения работы операционной системы<br>'
													}
								if ($TypeOff -eq $null)		
									{
										$TypeOff = 'Не определено<br>'
									}
#								$Comment += ' Нормальное  завершения работы операционной системы<br>'
				# обработка результатов
								$EventProp[0] = $timeStart
								$EventProp[1] = $timeEnd
								$EventProp[2] = $timeWork
								$EventProp[3] = $TypeOff
								$EventProp[4] = $ShutdownWhy
								$EventProp[5] = $OffProcess
								$EventProp[6] = $userMakeIt
								$EventProp[7] = $Comment
								$EventProp[8] = $upgradeInstall
				# занесение результатов в массив
								$endArray[$string]=$EventProp 
				#начало следующей строки таблицы
								$string ++

				#Write-host 'получили результаты: $timeEnd = ' $timeEnd ' , $timeStart = ' $timeStart ' , $timeWork = ' $timeWork ' , $ShutdownWhy = ' $ShutdownWhy ' , $TypeOff = ' $TypeOff "`n     отправили их в файл, и обнулили значениея, перешли на следующую строчку " 					
								#обнуляются все значения
									$EventProp = EventPropBegin
										$timeStart = $null; $timeStartID41 = $null; $timeEnd =  $null; $timeWork = $null
										$TimeCreated41 = 0; $ShutdownWhy = $null; $TypeOff = $null; $userMakeIt = $null; $OffProcess = $null; $Comment = $null; $upgradeInstall = $null
#Write-Host "`nEvent 13 конец`n"
								break
							}
						19							# завершено обносление
							{
#Write-Host "`nEvent 19 начало"
								$upgradeInstall += '<pre>' + $Event.TimeCreated + '   ' + $Event.Properties[0].Value + '</pre>'
#Write-Host "`nEvent 19 конец`n"
								break
							}
						41							# Система перезагрузилась, не завершив полностью работу. Эта ошибка может быть результатом того, что система перестала отвечать, произошел критический сбой, или неожиданно отключилось питание
							{
#Write-Host "`nEvent 41 начало"
				#система уже стартовала, и код 12 уже рассмотрен; но там timeStart прописан в $timeStartID41, а в качестве $timeStart у нас пока предыдущий старт
						#<--(begin) определение $timeStart если оно не определено
								$tempShutdownWhy = $ShutdownWhy; $tempTypeOff = $TypeOff; $tempuserMakeIt = $userMakeIt; $tempOffProcess = $OffProcess; $tempComment = $Comment; $tempUpgradeInstall = $upgradeInstall
								$ShutdownWhy = $ShutdownWhyBack; $TypeOff= $TypeOffBack; $userMakeIt = $userMakeItBack; $OffProcess = $OffProcessBack; $Comment = $CommentBack + '<br> Завершение работы системы было неожиданным<br>'; $upgradeInstall = $upgradeInstallBack
								$TimeCreated41 = $Event.TimeCreated
								if ($timeStart -eq $null)
									{
#Write-Host "`n`n"'$timeStart = 0, расчёт $timeStart'
#$timeresulthDeemTimeStart = get-Date
										$timeStart =  SeekTimeID12 $TimeCreated41
										$timeStart = $timeStart[$timeStart.lenght-1]
										$timeStart = [DateTime] $timeStart
#$nowTime = get-Date
#Write-Host "`n"'         расчёт, TimeStart в одной из операций занял ' ($nowTime - $timeresulthDeemTimeStart)
#Write-Host 'получилось $timeStart = ' $timeStart
									}
						#-->(end) определение $timeStart если оно не определено		
						#<--(begin) $timeEnd предыдущего сеанса находится так из-за бага в том, что время при ID 6xxx верно, а RecordId почему-то прописывается неверный! И из-за этого при сортировке по RecordId перед ID 12 прописывается ID 6xxx с неверным (более поздним) временем
								if ($timeEnd -eq $null)
									{
#Write-Host "`n"'$timeEnd = 0  - рассчитываем $timeEnd' 			
										if ($timeStartID41 -eq $null)
											{
#Write-Host '$timeStartID41 -eq $null значит принимаеи $timeEnd = $timeStart' 
												$temp = $timeStart
											}
										else
											{
#Write-Host '$timeStartID41 <> $null значит принимаеи $timeEnd = $timeStartID41' 
												$temp = $timeStartID41
											}
#Write-Host 'изначально $timeEnd = ' $timeEnd
#$timeresulthDeemTimeEnd = get-Date
										$timeEnd =  OffTime $temp $RecordIdTimeCreatedPrevious
										$timeEnd = $timeEnd[$timeEnd.lenght-1]
										$timeEnd = [DateTime] $timeEnd
										$temp = $null
#$nowTime = get-Date
#Write-Host "`n"'         расчёт, TimeEnd в одной из операций занял ' ($nowTime - $timeresulthDeemTimeEnd)										
									}
						#-->(end)  $timeEnd предыдущего сеанса находится так из-за бага в том, что время при ID 6xxx верно, а RecordId почему-то прописывается неверный! И из-за этого при сортировке по RecordId перед ID 12 прописывается ID 6xxx с неверным (более поздним) временем
								if ($timeEnd -match 'Время окончания работы системы не попало в рассматриваемый интервал') 
									{
										if ($Comment -eq $null)
											{
												$Comment = 'Похоже при этом сеансе отключилось питание<br>'
											}
										Else
											{	
												$Comment += 'Похоже при этом сеансе отключилось питание<br>'
											}
									}
								else
									{
											$Comment += ' Похоже ' + $timeEnd.ToString() + ' отключилось питание<br>'
									}
								if ($timeStartID41 -eq $null)			#если нет данных о предыдущем сеансе
									{
										$timeStartID41 = $timeStart
										$timeStart = $timeStart.toString
											ErrorQuit 60
										$timeStart = 'Время запуска системы не попало в рассматриваемый интервал ' + "<br>"
										if ($timeWork -eq $null)
                                            {
												if ($Comment -eq $null)
													{
														$Comment = 'Время запуска системы не попало в рассматриваемый интервал ' + "<br>"
													}
												Else
													{	
														$Comment += 'Время запуска системы не попало в рассматриваемый интервал ' + "<br>"
													}
                                            }
                                        else
                                            {
                                            $timeWork = $timeWork.ToString()
												if ($Comment -eq $null)
													{
														$Comment = 'Время запуска системы не попало в рассматриваемый интервал ' + "<br>"
													}
												Else
													{	
														$Comment += 'Время запуска системы не попало в рассматриваемый интервал ' + "<br>"
													}
                                            }
									}
								else 
									{
										$timeWork = $timeEnd  - $timeStart
                     #<--begin 	Данная строка очень жлинная, и из-за ней получается большая ширина столбца в таблице. Ставим в строке переносы.
								$temp = $Event.Message.split()
								$ShutdownWhy += $temp				 
                     #-->end	Данная строка очень жлинная, и из-за ней получается большая ширина столбца в таблице. Ставим в строке переносы.
#Write-host 'Event 41, 	$ShutdownWhy = ' 	$Event.Message.split()						
									}
					#Write-host 'получили результаты: $timeEnd = ' $timeEnd ' , $timeStart = ' $timeStart ' , $timeWork = ' $timeWork ' , $ShutdownWhy = ' $ShutdownWhy ' , $TypeOff = ' $TypeOff "`n     отправили их в файл, и обнулили МНОГИЕ, но НЕ ВСЕ! значениея, перешли на следующую строчку " 	
								$TypeOff = "Неожиданное отключение"
				# обработка результатов
								$EventProp[0] = $timeStart
								$EventProp[1] = $timeEnd
								$EventProp[2] = $timeWork
								$EventProp[3] = $TypeOff
								$EventProp[4] = $ShutdownWhy
								$EventProp[5] = $OffProcess
								$EventProp[6] = $userMakeIt
								$EventProp[7] = $Comment
								$EventProp[8] = $upgradeInstall
				# занесение результатов в массив
								$endArray[$string]=$EventProp 
				#начало следующей строки таблицы
									$string ++
				#обнуляются НЕ все параметры, т.к. следующий процесс уже стартовал
									$timeStart = $timeStartID41
									$timeStartID41 = $null
									$EventProp = EventPropBegin	
										$timeEnd =  $null; $timeWork = $null
										$TimeCreated41 = 0; $ShutdownWhy = $null; $TypeOff = $null; $userMakeIt = $null; $OffProcess = $null
										$ShutdownWhy = $tempShutdownWhy; $TypeOff= $tempTypeOff; $userMakeIt = $tempuserMakeIt; $OffProcess = $tempOffProcess; $Comment = $tempComment; $upgradeInstall = $tempUpgradeInstall
#Write-Host "`nEvent 41 конец`n"
								break
							}
						42 							# Система переходит в спящий режим.
							{
#Write-Host "`nEvent 42 начало"
								$timeEnd = $Event.TimeCreated
								if ( $timeStart -eq $null)
									{
										ErrorQuit 60
										$timeStart = 'Время запуска системы не попало в рассматриваемый интервал'
									}
								else
									{
										$timeWork = $timeEnd  - $timeStart
									}
								$ShutdownWhy += $Event.Message + "<br>"
								if (($Event.Message).EndsWith("Причина перехода в спящий режим: Кнопка или крышка"))
									{
										$TypeOff += "Спящий режим." + '<br>'
									}
								else
									{
										$TypeOff += $Event.Message + '<br>'
									}

				# обработка результатов
								$EventProp[0] = $timeStart
								$EventProp[1] = $timeEnd
								$EventProp[2] = $timeWork
								$EventProp[3] = $TypeOff
								$EventProp[4] = $ShutdownWhy
								$EventProp[5] = $OffProcess
								$EventProp[6] = $userMakeIt
								$EventProp[7] = $Comment
								$EventProp[8] = $upgradeInstall
				# занесение результатов в массив
								$endArray[$string]=$EventProp 
				#начало следующей строки таблицы
								$string ++
					#Write-host 'получили результаты: $timeEnd = ' $timeEnd ' , $timeStart = ' $timeStart ' , $timeWork = ' $timeWork ' , $ShutdownWhy = ' $ShutdownWhy ' , $TypeOff = ' $TypeOff "`n     отправили их в файл, и обнулили значениея, перешли на следующую строчку " 					
								#обнуляются все значения
									$EventProp = EventPropBegin	
										$timeStart = $null; $timeStartID41 = $null; $timeEnd =  $null; $timeWork = $null
										$TimeCreated41 = 0; $ShutdownWhy = $null; $TypeOff = $null; $userMakeIt = $null; $OffProcess = $null; $Comment = $null; $upgradeInstall = $null
#Write-Host "`nEvent 42 конец`n"
								break
							}
						109 						# Диспетчер питания ядра инициировал завершение работы.
							{
#Write-Host "`nEvent 109 начало"

								if ($ShutdownWhy)
									{
										if (!($ShutdownWhy.Contains('Диспетчер питания ядра инициировал завершение работы')))
											{
												$ShutdownWhy+= '<br>' + $Event.Message + '<pre> Execution ProcessID ' + $Event.ProcessID + ' ThreadID ' + $Event.ThreadID + '</pre>'
											}
										Else
											{
												$ShutdownWhy+= '<pre> Execution ProcessID ' + $Event.ProcessID + ' ThreadID ' + $Event.ThreadID + '</pre>'
											}
									}
								Else
									{
										$ShutdownWhy+= $Event.Message + '<pre> Execution ProcessID ' + $Event.ProcessID + ' ThreadID ' + $Event.ThreadID + '</pre>'
									}
#Write-Host "`nEvent 109 конец`n"
								break
							}
						1074 						# Описание как выключается питания
							{
#Write-Host "`nEvent 1074 начало"
								$temp = $Event.Properties[6].Value
                               if ($userMakeIt -ne $null)
									{
										if (($userMakeIt).contains($temp))
											{
												$temp =$null
											}
									}
								$userMakeIt += $temp + '<br>'
							#определение комментария
								$temp = $Event.Properties[4].Value 				
					#             if ($TypeOff -notmatch $temp)					прописка в  $TypeOff одного (конечного) значения
								  if ($temp -ne $null)					#прописка в  $TypeOff одного (конечного) значения
									{											
										$TypeOff = $temp	#$TypeOff += $temp + '<br>'		прописка в  $TypeOff одного (конечного) значения
									}											
								$temp = $Event.Properties[5].Value
                                if ($temp.length -ne 0)
									{
										$ShutdownWhy += 'Комментарий: ' + $temp + '<br>'
									}
#								if ($Comment -notmatch 'По выключению:'){$Comment += '<br>По выключению:<br>'}
								$ShutdownWhy += $Event.Properties[2].Value + ', код причины: ' + $Event.Properties[3].Value + "<br>"
								$OffProcess +=  '<br>' + $Event.Properties[0].Value + '<br>   активирован ' + $Event.TimeCreated + '<br>'
#Write-Host "`nEvent 1074 конец`n"
								break
							}
						1075 						# Отмена запроса на перезапуск/завершение работы компьютера 
							{
#Write-Host "`nEvent 1075 начало"
								$OffProcess +=  '<br>' + $Event.Message + '<br>   активировано ' + $Event.TimeCreated + '<br>'
#Write-Host "`nEvent 1075 конец`n"
								break
							}							
			#			4608 						# Выполняется запуск Windows
			#				{
			#					break
			#				}
			#			4624						# Вход с учётной записью выполнен успешно
			#				{
			#					break
			#				}
			#			4634 						# Выполнен выход учётной записи из системы
			#				{
			#					break
			#				}
			#			4648 						# Выполнена попытка входа в систему с указанием учётных данных
			#				{
			#					break
			#				}
			#			4672 						# Новому сеансу входа назначены специальные привилегии
			#				{
			#					break
			#				}
			#			6008 						# Предыдущее завершение работы системы в (время, дата) было неожиданным
			#				{
			#					# здесь баг в том, что время в этом ID верно, а RecordId почему-то прописывается неверный! Т.е. при сортировке по RecordId у нас получеатся неверное время, и расположение ID в неверном месте 
			#					# $Comment += ' Предыдущее завершение работы системы было неожиданным<br>'
			#					break
			#				} 
						7002						# Уведомление о выходе пользователя для программы улучшения качества ПО (видимо потому что были установлены обновления)
							{
#Write-Host "`nEvent 7002 начало"
								if ($Comment -eq $null)
									{
										$Comment = "" +  $Event.Message.split() + '<br>'
									}
								Else
									{	
										$Comment += $Event.Message.split() + '<br>'
									}
#								$Comment += $Event.Message.split() + '<br>'
#Write-Host "`nEvent 7002 конец`n"
								break
							}
					}
				$tempRecordIdTimeCreatedPrevious = $Event.TimeCreated
			}
	if (!$timeEnd)
		{
	# обработка результатов
			$timeNow = Get-Date
			$EventProp[0] = $timeStart
			$EventProp[1] = "Машина сейчас работает"
			$EventProp[2] = ($timeNow - $timeStart)
			$EventProp[3] = $TypeOff + '<br><br><br>Сейчас работает'
			$EventProp[4] = $ShutdownWhy + '<br><br><br>Сейчас работает'
			$EventProp[5] = $OffProcess + '<br><br><br>Сейчас работает'
			$EventProp[6] = $userMakeIt + '<br><br><br>Сейчас работает'
			$EventProp[7] = $Comment
			$EventProp[8] = $upgradeInstall
	# занесение результатов в массив
			$endArray[$string]=$EventProp 
		}
			return $endArray
	}


	
	
	
	
	
	
#=======================================================
#основная прогрумма
#=============================================================================================================================================
Clear-Host

#<--(begin) запрос с какоко компа берём инфо (по умолчанию - с данной машины)
$Global:RemoteComp = read-host "`nВведите имя (IPaaddress) host с которого собрать информацию`n  (при пустом имени, будет взята информация с текущей машины)"
if ($Global:RemoteComp -eq '')
	{
		$Global:RemoteComp = $env:COMPUTERNAME
	}
#<--(end) запрос с какоко сомпа берём инфо 

Write-Host "`nЖдите! Выполняется расчёт"

#$timeStartEventID = Get-Date
	$EventId = calculateEventId #$Events		# составление таблицы рассматриваемых Events
#$nowTime = get-Date
#Write-Host "`n`n"'расчёт EventID и запись файла результатов заняло ' ($nowTime - $timeStartEventID)




#$timeStartendArray = Get-Date
	$endArray=taskCount $EventId #$Events $EventId	# основная функция, - рассмотр собранных events
#$nowTime = get-Date
#Write-Host "`n"'расчёт endArray (конечных значений) занял ' ($nowTime - $timeStartendArray)

	
removeOld								# удаляем старьё в директории по умолчани.
setPathFile								# определение и создание папки записи результатов
removeOld								# удаляем старьё в указанной директории
	
	
#<--(begin) запрос и вывод результатов в формате HTML
$ask = read-host "`n`nСохранить и вывести результаты в формате HTML ?"
if ($ask -eq 'y' -or $ask -eq 'Y' -or $ask -eq 'н' -or $ask -eq 'Н' -or $ask -eq 'Yes' -or $ask -eq 'yes' -or $ask -eq 'YES' -or $ask -eq '')
	{
#$timeresultPrintHTML = Get-Date
		resultPrintHTML $endArray 					# вывод результатов (создание HTML file)
Write-host "`n       записан и открывается файл с именем:   $Global:WorkDir\$Global:RemoteComp$Global:addFileName.html"
& "$env:ProgramFiles\Internet Explorer\iexplore.exe" "$Global:WorkDir\$Global:RemoteComp$Global:addFileName.html"
#$nowTime = get-Date
#Write-Host "`n"'         расчёт, сохранение на диске и вывод результатов в HTML заняли ' ($nowTime - $timeresultPrintHTML)
	}
#<--(end) запрос и вывод результатов в формате HTML



#<--(begin) запрос про передать результаты в WMI
$ask = read-host "`n`nпередать результаты в WMI ?"
if ($ask -eq 'y' -or $ask -eq 'Y' -or $ask -eq 'н' -or $ask -eq 'Н' -or $ask -eq 'Yes' -or $ask -eq 'yes' -or $ask -eq 'YES' -or $ask -eq '')
	{
#$timeresultInWMI = Get-Date
		$OkWMI = resultInWMI $endArray 					# отправка результатов  в WMI)
	}
if ($OkWMI -eq "OK!")
	{
		Write-Host "`n       Данные WMI прописаны в класс $Global:ClassName провайдера $Global:NameSpace"
#$nowTime = get-Date
#Write-Host "`n         расчёт и сохранение в памяти результатов в WMI заняло " ($nowTime - $timeresultInWMI) "`n`n"
	}
#<--(end) запрос про передать результаты в WMI




if ($Global:addFileName -ne $null)
	{
		Write-Host "Все результаты расчёта записаны в папку :  $Global:useDir в файлах с именем, где добавлено $Global:addFileName"
	}
	else
		{
			Write-Host "Все результаты расчёта запианы в папку : " $Global:useDir
		}

If ($Global:EventsErrors)
	{
		$Global:EventsErrors > "$Global:WorkDir\EventsErrors$Global:addFileName.txt"
		Write-Host "`n`n`n"'Есть ошибки. Они прописаны в файле '"$Global:WorkDir\EventsErrors$Global:addFileName.txt"
	}

 
 
