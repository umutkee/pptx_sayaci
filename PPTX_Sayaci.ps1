#requires -Version 5.1
param([switch]$Background)
$script:ProgramPath = $PSCommandPath
$userSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$mutex = New-Object Threading.Mutex($false, "Local\PPTXSayaci.$userSid")
try { $ownsMutex = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $ownsMutex = $true }
if (-not $ownsMutex) { $mutex.Dispose(); return }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:ConfigPath = Join-Path $env:APPDATA 'PPTXSayaci\config.json'
$script:ConfigDir = Split-Path $script:ConfigPath -Parent
$script:LogPath = Join-Path $script:ConfigDir 'scan.log'
$script:Config = [ordered]@{ endpoint = 'https://script.google.com/macros/s/AKfycbxvB3XX49hoNbqNmujNsfjYNJIFfcKQT3zKIgPZMDcniWv41R-08hnp20z0znbNPL6p8Q/exec'; protectedToken = ''; intervalMinutes = 60; mappings = @(); hourlyEnabled = $true; startWithWindows = $true }
if (Test-Path -LiteralPath $script:ConfigPath) {
    try {
        $loaded = Get-Content -LiteralPath $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($null -ne $loaded.endpoint) { $script:Config.endpoint = [string]$loaded.endpoint }
        if ([int]$loaded.intervalMinutes -in 1..1440) { $script:Config.intervalMinutes = [int]$loaded.intervalMinutes }
        if ($loaded.protectedToken) {
            $script:Config.protectedToken = [string]$loaded.protectedToken
        } elseif ($loaded.token) {
            $script:Config.protectedToken = ConvertTo-SecureString ([string]$loaded.token) -AsPlainText -Force | ConvertFrom-SecureString
        }
        if ($loaded.mappings) { $script:Config.mappings = @($loaded.mappings) }
        if ($null -ne $loaded.hourlyEnabled) { $script:Config.hourlyEnabled = [bool]$loaded.hourlyEnabled }
        if ($null -ne $loaded.startWithWindows) { $script:Config.startWithWindows = [bool]$loaded.startWithWindows }
    } catch { [void][System.Windows.Forms.MessageBox]::Show("Ayar dosyası okunamadı. Dosyayı kontrol edin.", 'PPTX Sayacı') }
}
function Set-AutoStart {
    $runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    $valueName = 'PPTXSayaci'
    if ($script:Config.startWithWindows) {
        $scriptPath = $script:ProgramPath.Replace('"', '\"')
        $command = 'powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -STA -File "' + $scriptPath + '" -Background'
        Set-ItemProperty -Path $runKey -Name $valueName -Value $command -Force -ErrorAction Stop
    } else {
        Remove-ItemProperty -Path $runKey -Name $valueName -ErrorAction SilentlyContinue
    }
}
function Save-Config([switch]$ConnectionSettings) {
    $next = [ordered]@{}
    foreach ($key in $script:Config.Keys) { $next[$key] = $script:Config[$key] }
    if ($ConnectionSettings) {
        $next.endpoint = $txtEndpoint.Text.Trim()
        $next.protectedToken = ''
        if ($txtToken.Text) {
            $next.protectedToken = ConvertTo-SecureString $txtToken.Text.Trim() -AsPlainText -Force | ConvertFrom-SecureString -ErrorAction Stop
        }
        $next.intervalMinutes = [int]$scanInterval.Value
        $next.hourlyEnabled = $chkHourly.Checked
        $next.startWithWindows = $chkStartup.Checked
    }
    $next.mappings = @($script:Mappings | ForEach-Object { [ordered]@{ label=$_.label; folder=$_.folder; sheet=$_.sheet; cell=$_.cell } })
    [void][IO.Directory]::CreateDirectory($script:ConfigDir)
    $tempPath = $script:ConfigPath + '.tmp'
    try {
        [IO.File]::WriteAllText($tempPath, ($next | ConvertTo-Json -Depth 8), [Text.UTF8Encoding]::new($false))
        if ([IO.File]::Exists($script:ConfigPath)) { [IO.File]::Replace($tempPath, $script:ConfigPath, [NullString]::Value) }
        else { [IO.File]::Move($tempPath, $script:ConfigPath) }
    } finally {
        if ([IO.File]::Exists($tempPath)) { [IO.File]::Delete($tempPath) }
    }
    $script:Config = $next
    if ($ConnectionSettings) {
        $script:Timer.Stop()
        $script:Timer.Interval = $next.intervalMinutes * 60000
        $script:Timer.Enabled = $next.hourlyEnabled
        Set-AutoStart
    }
}
function Get-SavedToken {
    if ($script:Config.protectedToken) {
        $secret = ConvertTo-SecureString $script:Config.protectedToken -ErrorAction Stop
        return [PSCredential]::new('PPTXSayaci', $secret).GetNetworkCredential().Password
    }
    return ''
}
function Normalize-FolderName([string]$Name) {
    $decomposed = $Name.Normalize([Text.NormalizationForm]::FormD)
    $builder = New-Object Text.StringBuilder
    foreach ($character in $decomposed.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($character) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$builder.Append($character) }
    }
    return $builder.ToString().ToLowerInvariant()
}
function Get-PptxCount([string]$Root) {
    if (-not (Test-Path -LiteralPath $Root -PathType Container)) { throw "Klasör bulunamadı veya erişilemiyor: $Root" }
    $files = New-Object 'System.Collections.Generic.List[string]'
    $skipped = New-Object 'System.Collections.Generic.List[string]'
    $pending = New-Object 'System.Collections.Generic.Stack[string]'
    $pending.Push($Root)
    while ($pending.Count -gt 0) {
        $current = $pending.Pop()
        try {
            foreach ($file in [IO.Directory]::GetFiles($current)) {
                if ([IO.Path]::GetExtension($file).Equals('.pptx', [StringComparison]::OrdinalIgnoreCase) -and -not [IO.Path]::GetFileName($file).StartsWith('~$', [StringComparison]::Ordinal)) { [void]$files.Add($file) }
            }
            foreach ($directory in [IO.Directory]::GetDirectories($current)) {
                $name = [IO.Path]::GetFileName($directory)
                if ((Normalize-FolderName $name) -eq 'cekildi' -or (Normalize-FolderName $name).Contains('soru')) { [void]$skipped.Add($directory); continue }
                $attributes = [IO.File]::GetAttributes($directory)
                if (($attributes -band [IO.FileAttributes]::ReparsePoint) -eq 0) { $pending.Push($directory) }
            }
        } catch { throw "'$current' klasörü taranamadı. Sayım yapılmadı; hedef hücre değiştirilmedi.`r`n$($_.Exception.Message)" }
    }
    return [pscustomobject]@{ Count=$files.Count; Files=$files.ToArray(); Skipped=$skipped.ToArray() }
}
function Update-OneMapping($Mapping, [string]$Endpoint, [string]$Token) {
    $scan = Get-PptxCount $Mapping.folder
    $body = @{ token=$Token; sheetName=$Mapping.sheet; cell=$Mapping.cell; count=$scan.Count } | ConvertTo-Json -Compress
    try {
        $response = Invoke-RestMethod -Uri $Endpoint -Method Post -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 120 -UseBasicParsing -ErrorAction Stop
    } catch { throw 'Apps Script isteği başarısız. Bağlantıyı ve /exec adresini kontrol edin.' }
    if ($response.ok -isnot [bool] -or -not $response.ok) {
        $reason = ([string]$response.error).Replace($Token, '[gizli]')
        throw "Google E-Tablolar güncellemesi başarısız. $reason"
    }
    return $scan
}
function Write-ScanLog([string]$Path, [string[]]$Lines) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
    $stream = [IO.File]::Open($Path, 'Append', 'Write', 'Read')
    try {
        $writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($false))
        try { foreach ($line in $Lines) { $writer.WriteLine($line) } } finally { $writer.Dispose() }
    } finally { $stream.Dispose() }
}
function Read-ScanLog {
    try {
        $share = [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete
        $stream = [IO.File]::Open($script:LogPath, 'Open', 'Read', $share)
        try {
            $reader = [IO.StreamReader]::new($stream, [Text.Encoding]::UTF8, $true)
            try { $content = $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $stream.Dispose() }
        if ($content) { return $content }
    } catch [IO.FileNotFoundException] {
    } catch [IO.DirectoryNotFoundException] {
    } catch { return "Tarama günlüğü okunamadı. $($_.Exception.Message)" }
    return 'Henüz tarama kaydı yok.'
}
function Convert-ImportedFolderPath([string]$Path) {
    $value = $Path.Trim().Replace('/', '\').Normalize([Text.NormalizationForm]::FormC)
    if ($value -match '(?i)^\\Volumes\\sunularr(?:\\|$)') {
        $suffix = $value -replace '(?i)^\\Volumes\\sunularr', ''
        $suffix = $suffix.TrimStart('\')
        if ([string]::IsNullOrWhiteSpace($suffix)) { return 'C:\Users\Public\Yedek\Sunular' }
        return (Join-Path 'C:\Users\Public\Yedek\Sunular' $suffix).Normalize([Text.NormalizationForm]::FormC)
    }
    return $value
}
function Export-Mappings {
    $dialog=New-Object Windows.Forms.SaveFileDialog; $dialog.Filter='JSON listesi (*.json)|*.json'; $dialog.FileName='PPTX_Sayaci_Eslestirmeleri.json'
    if ($dialog.ShowDialog($form) -ne 'OK') { return }
    $bundle=[ordered]@{ format='PPTXSayaciMappings'; version=1; mappings=@($script:Mappings | ForEach-Object { [ordered]@{ label=$_.label; folder=$_.folder; sheet=$_.sheet; cell=$_.cell } }) }
    $bundle | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $dialog.FileName -Encoding UTF8
    $status.Text="$($script:Mappings.Count) eşleştirme dışa aktarıldı. API anahtarı ve adres eklenmedi."
}
# Eski tabloda B konu, C test sütunuydu. Yeni tabloda B geliş durumudur.
function Convert-LegacyTarget($Mapping) {
    if (([string]$Mapping.sheet).Trim() -ne 'Kalan Slayt') { return }
    $Mapping.sheet = 'Slayt Takip'
    $cell = ([string]$Mapping.cell).Trim().Replace('$', '').ToUpperInvariant()
    if ($cell -match '^([BC])([2-9]|1[0-5])$') {
        $column = if ($Matches[1] -eq 'B') { 'C' } else { 'D' }
        $Mapping.cell = $column + $Matches[2]
    }
}
function Import-Mappings {
    $dialog=New-Object Windows.Forms.OpenFileDialog; $dialog.Filter='JSON listesi (*.json)|*.json'
    if ($dialog.ShowDialog($form) -ne 'OK') { return }
    try {
        $bundle=Get-Content -LiteralPath $dialog.FileName -Raw -Encoding UTF8 | ConvertFrom-Json
        if (-not $bundle.mappings) { throw 'Dosyada eşleştirme listesi bulunamadı.' }
        $imported=@()
        foreach ($mapping in $bundle.mappings) {
            if ([string]::IsNullOrWhiteSpace([string]$mapping.label) -or [string]::IsNullOrWhiteSpace([string]$mapping.folder) -or [string]::IsNullOrWhiteSpace([string]$mapping.sheet) -or [string]::IsNullOrWhiteSpace([string]$mapping.cell)) { throw 'Bir eşleştirmede zorunlu alan eksik.' }
            Convert-LegacyTarget $mapping
            $folder=Convert-ImportedFolderPath ([string]$mapping.folder)
            $imported += [ordered]@{ label=[string]$mapping.label; folder=$folder; sheet=[string]$mapping.sheet; cell=([string]$mapping.cell).ToUpperInvariant() }
        }
        $answer=[Windows.Forms.MessageBox]::Show("$($imported.Count) eşleştirme içe aktarılacak ve mevcut liste değiştirilecek. Devam edilsin mi?",'Listeyi içe aktar',[Windows.Forms.MessageBoxButtons]::YesNo,[Windows.Forms.MessageBoxIcon]::Question)
        if ($answer -ne [Windows.Forms.DialogResult]::Yes) { return }
        $script:Mappings=@($imported); Refresh-List; Save-Config; $status.Text="$($imported.Count) eşleştirme içe aktarıldı."
    } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'İçe aktarma başarısız') }
}
function Show-ScanLog {
    $logForm=New-Object Windows.Forms.Form; $logForm.Text='Tarama günlüğü'; $logForm.Size=New-Object Drawing.Size(850,560); $logForm.StartPosition='CenterParent'; $logForm.BackColor=[Drawing.Color]::FromArgb(245,247,251)
    $box=New-Object Windows.Forms.RichTextBox; $box.Multiline=$true; $box.ReadOnly=$true; $box.ScrollBars='Both'; $box.WordWrap=$false; $box.Dock='Fill'; $box.Font=New-Object Drawing.Font('Consolas',9); $box.BackColor=[Drawing.Color]::White
    $box.Text = Read-ScanLog
    $footer=New-Object Windows.Forms.FlowLayoutPanel; $footer.Dock='Bottom'; $footer.Height=48; $footer.FlowDirection='RightToLeft'; $footer.Padding=New-Object Windows.Forms.Padding(8); $footer.BackColor=[Drawing.Color]::White
    $clear=New-Object Windows.Forms.Button; $clear.Text='Günlüğü temizle'; $clear.Width=130; $clear.Height=29; $clear.FlatStyle='Flat'; $clear.BackColor=[Drawing.Color]::FromArgb(255,244,244); $clear.ForeColor=[Drawing.Color]::FromArgb(185,55,65)
    $close=New-Object Windows.Forms.Button; $close.Text='Kapat'; $close.Width=90; $close.Height=29; $close.DialogResult=[Windows.Forms.DialogResult]::Cancel; $close.FlatStyle='Flat'
    $clear.Add_Click({
        if ($null -ne $script:ScanPipeline) { return }
        $answer = [Windows.Forms.MessageBox]::Show($script:OpenLogForm, 'Tarama günlüğündeki tüm kayıtlar silinecek. Devam edilsin mi?', 'Günlüğü temizle', 'YesNo', 'Warning')
        if ($answer -ne 'Yes' -or $null -ne $script:ScanPipeline) { return }
        try {
            [IO.File]::Delete($script:LogPath)
            $script:OpenLogBox.Text = 'Günlük temizlendi.'
            $status.Text = 'Tarama günlüğü temizlendi.'
        } catch { $script:OpenLogBox.Text = "Günlük temizlenemedi. $($_.Exception.Message)" }
    })
    [void]$footer.Controls.Add($clear); [void]$footer.Controls.Add($close); [void]$logForm.Controls.Add($box); [void]$logForm.Controls.Add($footer)
    $logForm.CancelButton=$close
    $script:OpenLogBox = $box
    $script:OpenLogForm = $logForm
    try { [void]$logForm.ShowDialog($form) } finally {
        $script:OpenLogBox = $null
        $script:OpenLogForm = $null
        $logForm.Dispose()
    }
}
function Refresh-List {
    $list.Items.Clear()
    foreach ($mapping in $script:Mappings) {
        $item = New-Object System.Windows.Forms.ListViewItem([string]$mapping.label)
        [void]$item.SubItems.Add([string]$mapping.folder)
        [void]$item.SubItems.Add(([string]$mapping.sheet + '!' + [string]$mapping.cell))
        $item.Tag = $mapping
        [void]$list.Items.Add($item)
    }
}
function Show-MappingDialog($Existing = $null) {
    $dialog = New-Object System.Windows.Forms.Form
    $dialog.Text = if ($Existing) { 'Eşleştirmeyi düzenle' } else { 'Yeni eşleştirme' }
    $dialog.Size = New-Object Drawing.Size(570,270); $dialog.StartPosition='CenterParent'; $dialog.FormBorderStyle='FixedDialog'; $dialog.MaximizeBox=$false; $dialog.MinimizeBox=$false
    $labels = @(@('Ad (ör. hoca adı)',15),@('Taranacak klasör',58),@('E-Tablo sayfa adı',101),@('Hedef hücre (ör. B2)',144))
    foreach ($entry in $labels) { $lab=New-Object Windows.Forms.Label; $lab.Text=$entry[0]; $lab.Location=New-Object Drawing.Point(15,$entry[1]); $lab.Size=New-Object Drawing.Size(145,25); [void]$dialog.Controls.Add($lab) }
    $nameBox=New-Object Windows.Forms.TextBox; $nameBox.Location=New-Object Drawing.Point(165,14); $nameBox.Size=New-Object Drawing.Size(375,25)
    $folderBox=New-Object Windows.Forms.TextBox; $folderBox.Location=New-Object Drawing.Point(165,57); $folderBox.Size=New-Object Drawing.Size(290,25)
    $browse=New-Object Windows.Forms.Button; $browse.Text='Gözat…'; $browse.Location=New-Object Drawing.Point(465,55); $browse.Size=New-Object Drawing.Size(75,28)
    $sheetBox=New-Object Windows.Forms.TextBox; $sheetBox.Location=New-Object Drawing.Point(165,100); $sheetBox.Size=New-Object Drawing.Size(375,25); $sheetBox.Text='Slayt Takip'
    $cellBox=New-Object Windows.Forms.TextBox; $cellBox.Location=New-Object Drawing.Point(165,143); $cellBox.Size=New-Object Drawing.Size(120,25)
    if ($Existing) { $nameBox.Text=$Existing.label; $folderBox.Text=$Existing.folder; $sheetBox.Text=$Existing.sheet; $cellBox.Text=$Existing.cell }
    $browse.Add_Click({ $picker=New-Object Windows.Forms.FolderBrowserDialog; $picker.Description='Hocanın klasörünü seç'; $picker.ShowNewFolderButton=$false; if ($folderBox.Text) { $picker.SelectedPath=$folderBox.Text }; if ($picker.ShowDialog($dialog) -eq 'OK') { $folderBox.Text=$picker.SelectedPath } })
    $ok=New-Object Windows.Forms.Button; $ok.Text='Kaydet'; $ok.Location=New-Object Drawing.Point(365,190); $ok.Size=New-Object Drawing.Size(80,30); $ok.DialogResult=[Windows.Forms.DialogResult]::OK
    $cancel=New-Object Windows.Forms.Button; $cancel.Text='İptal'; $cancel.Location=New-Object Drawing.Point(460,190); $cancel.Size=New-Object Drawing.Size(80,30); $cancel.DialogResult=[Windows.Forms.DialogResult]::Cancel
    foreach ($control in @($nameBox,$folderBox,$browse,$sheetBox,$cellBox,$ok,$cancel)) { [void]$dialog.Controls.Add($control) }
    $dialog.AcceptButton=$ok; $dialog.CancelButton=$cancel
    while ($true) {
        if ($dialog.ShowDialog($form) -ne 'OK') { $dialog.Dispose(); return $null }
        if ([string]::IsNullOrWhiteSpace($nameBox.Text) -or [string]::IsNullOrWhiteSpace($folderBox.Text) -or [string]::IsNullOrWhiteSpace($sheetBox.Text) -or [string]::IsNullOrWhiteSpace($cellBox.Text)) {
            [void][Windows.Forms.MessageBox]::Show('Tüm alanları doldur.', 'Eksik bilgi')
        } elseif ($cellBox.Text.Trim() -notmatch '^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$') {
            [void][Windows.Forms.MessageBox]::Show('Hücreyi tek hücre biçiminde yaz. Örnek: B2', 'Hatalı hücre')
        } else { break }
    }
    $result=[ordered]@{label=$nameBox.Text.Trim(); folder=$folderBox.Text.Trim(); sheet=$sheetBox.Text.Trim(); cell=$cellBox.Text.Trim().ToUpperInvariant()}
    $dialog.Dispose(); return $result
}

$form=New-Object Windows.Forms.Form
$form.Text='PPTX Sayacı'; $form.BackColor=[Drawing.Color]::FromArgb(245,247,251); $form.Font=New-Object Drawing.Font('Segoe UI',9); $form.Size=New-Object Drawing.Size(940,640); $form.MinimumSize=New-Object Drawing.Size(940,560); $form.StartPosition='CenterScreen'
$lblEndpoint=New-Object Windows.Forms.Label; $lblEndpoint.Text='Apps Script adresi'; $lblEndpoint.Location=New-Object Drawing.Point(15,18); $lblEndpoint.Size=New-Object Drawing.Size(130,24)
$txtEndpoint=New-Object Windows.Forms.TextBox; $txtEndpoint.Location=New-Object Drawing.Point(150,15); $txtEndpoint.Size=New-Object Drawing.Size(650,25); $txtEndpoint.Anchor='Top,Left,Right'; $txtEndpoint.Text=$script:Config.endpoint
$lblToken=New-Object Windows.Forms.Label; $lblToken.Text='API anahtarı'; $lblToken.Location=New-Object Drawing.Point(15,53); $lblToken.Size=New-Object Drawing.Size(130,24)
$txtToken=New-Object Windows.Forms.TextBox; $txtToken.Location=New-Object Drawing.Point(150,50); $txtToken.Size=New-Object Drawing.Size(540,25); $txtToken.Anchor='Top,Left,Right'; $txtToken.UseSystemPasswordChar=$true; try { $txtToken.Text = Get-SavedToken } catch { [void][Windows.Forms.MessageBox]::Show('Kayıtlı anahtar okunamadı. Anahtarı yeniden girip kaydedin.', 'PPTX Sayacı') }
$btnCopy=New-Object Windows.Forms.Button; $btnCopy.Text='Kopyala'; $btnCopy.Location=New-Object Drawing.Point(700,48); $btnCopy.Size=New-Object Drawing.Size(100,29); $btnCopy.Anchor='Top,Right'
$btnGenerate=New-Object Windows.Forms.Button; $btnGenerate.Text='Anahtar üret'; $btnGenerate.Location=New-Object Drawing.Point(810,48); $btnGenerate.Size=New-Object Drawing.Size(105,29); $btnGenerate.Anchor='Top,Right'
$btnSave=New-Object Windows.Forms.Button; $btnSave.Text='Ayarları kaydet'; $btnSave.Location=New-Object Drawing.Point(810,12); $btnSave.Size=New-Object Drawing.Size(105,29); $btnSave.Anchor='Top,Right'
$chkHourly=New-Object Windows.Forms.CheckBox; $chkHourly.Text='Otomatik güncelle'; $chkHourly.Location=New-Object Drawing.Point(15,86); $chkHourly.Size=New-Object Drawing.Size(155,24); $chkHourly.Checked=[bool]$script:Config.hourlyEnabled
$scanInterval = New-Object Windows.Forms.NumericUpDown
$scanInterval.Location = [Drawing.Point]::new(175,85)
$scanInterval.Width = 70
$scanInterval.Minimum = 1
$scanInterval.Maximum = 1440
$scanInterval.Value = $script:Config.intervalMinutes
$scanInterval.AccessibleName = 'Tarama aralığı (dakika)'
$intervalLabel = New-Object Windows.Forms.Label
$intervalLabel.Text = 'dakika'
$intervalLabel.Location = [Drawing.Point]::new(250,88)
$intervalLabel.Size = [Drawing.Size]::new(55,24)
$chkStartup=New-Object Windows.Forms.CheckBox; $chkStartup.Text='Windows açılınca arka planda başlat'; $chkStartup.Location=New-Object Drawing.Point(315,86); $chkStartup.Size=New-Object Drawing.Size(245,24); $chkStartup.Checked=[bool]$script:Config.startWithWindows
$btnImport=New-Object Windows.Forms.Button; $btnImport.Text='İçeri aktar'; $btnImport.Location=New-Object Drawing.Point(575,84); $btnImport.Size=New-Object Drawing.Size(95,27); $btnImport.Anchor='Top,Right'
$btnExport=New-Object Windows.Forms.Button; $btnExport.Text='Dışa aktar'; $btnExport.Location=New-Object Drawing.Point(680,84); $btnExport.Size=New-Object Drawing.Size(95,27); $btnExport.Anchor='Top,Right'
$btnLog=New-Object Windows.Forms.Button; $btnLog.Text='Tarama günlüğü'; $btnLog.Location=New-Object Drawing.Point(790,84); $btnLog.Size=New-Object Drawing.Size(125,27); $btnLog.Anchor='Top,Right'
$lblHelp=New-Object Windows.Forms.Label; $lblHelp.Text='Eşleştirmeler bu bilgisayarda kaydedilir. Adında “çekildi” veya “soru” geçen alt klasörler sayılmaz.'; $lblHelp.Location=New-Object Drawing.Point(15,111); $lblHelp.Size=New-Object Drawing.Size(900,25); $lblHelp.Anchor='Top,Left,Right'; $lblHelp.ForeColor=[Drawing.Color]::FromArgb(70,70,70)
$list=New-Object Windows.Forms.ListView; $list.Location=New-Object Drawing.Point(15,141); $list.Size=New-Object Drawing.Size(900,337); $list.Anchor='Top,Bottom,Left,Right'; $list.View='Details'; $list.BackColor=[Drawing.Color]::White; $list.FullRowSelect=$true; $list.GridLines=$true; $list.HideSelection=$false; $list.AllowDrop=$true
[void]$list.Columns.Add('Eşleştirme',150); [void]$list.Columns.Add('Taranacak klasör',520); [void]$list.Columns.Add('Hedef hücre',180)
$btnAdd=New-Object Windows.Forms.Button; $btnAdd.Text='Eşleştirme ekle'; $btnAdd.Location=New-Object Drawing.Point(15,490); $btnAdd.Size=New-Object Drawing.Size(130,32); $btnAdd.Anchor='Bottom,Left'
$btnEdit=New-Object Windows.Forms.Button; $btnEdit.Text='Düzenle'; $btnEdit.Location=New-Object Drawing.Point(155,490); $btnEdit.Size=New-Object Drawing.Size(95,32); $btnEdit.Anchor='Bottom,Left'
$btnRemove=New-Object Windows.Forms.Button; $btnRemove.Text='Sil'; $btnRemove.Location=New-Object Drawing.Point(260,490); $btnRemove.Size=New-Object Drawing.Size(80,32); $btnRemove.Anchor='Bottom,Left'
$btnOne=New-Object Windows.Forms.Button; $btnOne.Text='Seçileni güncelle'; $btnOne.Location=New-Object Drawing.Point(490,490); $btnOne.Size=New-Object Drawing.Size(145,32); $btnOne.Anchor='Bottom,Right'
$btnAll=New-Object Windows.Forms.Button; $btnAll.Text='Tümünü tara ve güncelle'; $btnAll.Location=New-Object Drawing.Point(645,490); $btnAll.Size=New-Object Drawing.Size(200,32); $btnAll.Anchor='Bottom,Right'
$status=New-Object Windows.Forms.Label; $status.Text='Hazır'; $status.Location=New-Object Drawing.Point(15,540); $status.Size=New-Object Drawing.Size(900,38); $status.Anchor='Bottom,Left,Right'; $status.AutoEllipsis=$true
foreach ($control in @($btnAll,$btnOne)) { $control.FlatStyle='Flat'; $control.BackColor=[Drawing.Color]::FromArgb(67,97,238); $control.ForeColor=[Drawing.Color]::White }
foreach ($control in @($btnAdd,$btnEdit,$btnRemove,$btnImport,$btnExport,$btnLog,$btnSave)) { $control.FlatStyle='Flat'; $control.BackColor=[Drawing.Color]::White; $control.ForeColor=[Drawing.Color]::FromArgb(45,58,83) }
foreach ($control in @($lblEndpoint,$txtEndpoint,$lblToken,$txtToken,$btnCopy,$btnGenerate,$btnSave,$chkHourly,$scanInterval,$intervalLabel,$chkStartup,$btnImport,$btnExport,$btnLog,$lblHelp,$list,$btnAdd,$btnEdit,$btnRemove,$btnOne,$btnAll,$status)) { [void]$form.Controls.Add($control) }
$script:Mappings=@($script:Config.mappings)
foreach ($mapping in $script:Mappings) { Convert-LegacyTarget $mapping }
$list.Add_ItemDrag({ if ($list.SelectedIndices.Count -gt 0) { $list.DoDragDrop([int]$list.SelectedIndices[0], [Windows.Forms.DragDropEffects]::Move) | Out-Null } })
$list.Add_DragEnter({ if ($_.Data.GetDataPresent([int])) { $_.Effect=[Windows.Forms.DragDropEffects]::Move } else { $_.Effect=[Windows.Forms.DragDropEffects]::None } })
$list.Add_DragOver({ if ($_.Data.GetDataPresent([int])) { $_.Effect=[Windows.Forms.DragDropEffects]::Move } else { $_.Effect=[Windows.Forms.DragDropEffects]::None } })
$list.Add_DragDrop({
    if (-not $_.Data.GetDataPresent([int])) { return }
    $sourceIndex=[int]$_.Data.GetData([int]); $point=$list.PointToClient((New-Object Drawing.Point($_.X,$_.Y))); $targetItem=$list.GetItemAt($point.X,$point.Y)
    if ($targetItem) { $targetIndex=$targetItem.Index } else { $targetIndex=$script:Mappings.Count }
    if ($sourceIndex -lt 0 -or $sourceIndex -ge $script:Mappings.Count -or $targetIndex -lt 0) { return }
    $moving=$script:Mappings[$sourceIndex]; $ordered=New-Object System.Collections.ArrayList
    for ($i=0; $i -lt $script:Mappings.Count; $i++) { if ($i -ne $sourceIndex) { [void]$ordered.Add($script:Mappings[$i]) } }
    [void]$ordered.Insert([Math]::Max(0,[Math]::Min($targetIndex,$ordered.Count)),$moving)
    $script:Mappings=@($ordered.ToArray()); Refresh-List; if ($targetIndex -lt $list.Items.Count) { $list.Items[$targetIndex].Selected=$true }; Save-Config
})
Refresh-List
$btnLog.Add_Click({ Show-ScanLog })
$btnImport.Add_Click({ Import-Mappings })
$btnExport.Add_Click({ Export-Mappings })
$btnCopy.Add_Click({
    if ([string]::IsNullOrWhiteSpace($txtToken.Text)) { [void][Windows.Forms.MessageBox]::Show('Önce anahtar üret.','API anahtarı'); return }
    [Windows.Forms.Clipboard]::SetText($txtToken.Text)
    $status.Text='API anahtarı panoya kopyalandı.'
})
$btnGenerate.Add_Click({
    $bytes=New-Object byte[] 32; $rng=[Security.Cryptography.RandomNumberGenerator]::Create(); $rng.GetBytes($bytes); $rng.Dispose(); $txtToken.Text=[Convert]::ToBase64String($bytes).TrimEnd('=').Replace('+','-').Replace('/','_')
    Save-Config -ConnectionSettings; [Windows.Forms.Clipboard]::SetText($txtToken.Text); [void][Windows.Forms.MessageBox]::Show('Anahtar kaydedildi ve panoya kopyalandı. E-Tabloda PPTX Sayacı → API anahtarını ayarla menüsüne yapıştır.','API anahtarı')
})
$btnSave.Add_Click({ try { Save-Config -ConnectionSettings; $status.Text='Ayarlar kaydedildi.' } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'Kaydetme hatası') } })
$btnAdd.Add_Click({
    $new=Show-MappingDialog
    if ($new) { $existing=@($script:Mappings | Where-Object { $_.folder -eq $new.folder -and $_.cell -eq $new.cell -and $_.sheet -eq $new.sheet }); if ($existing.Count -gt 0) { [void][Windows.Forms.MessageBox]::Show('Bu klasör ve hedef hücre zaten eşleştirilmiş.','Eşleştirme mevcut') } else { $script:Mappings += $new; Refresh-List; Save-Config } }
})
$btnEdit.Add_Click({
    if ($list.SelectedItems.Count -eq 0) { return }; $index=$list.SelectedIndices[0]; $edited=Show-MappingDialog $script:Mappings[$index]
    if ($edited) { $script:Mappings[$index]=$edited; Refresh-List; Save-Config }
})
$btnRemove.Add_Click({ if ($list.SelectedItems.Count -eq 0) { return }; $index=$list.SelectedIndices[0]; $script:Mappings=@($script:Mappings | Where-Object { $_ -ne $script:Mappings[$index] }); Refresh-List; Save-Config })
$btnOne.Add_Click({
    if ($list.SelectedItems.Count -eq 0) { [void][Windows.Forms.MessageBox]::Show('Önce bir eşleştirme seç.','Seçim gerekli'); return }
    Start-Scan @($list.SelectedItems[0].Tag)
})
$btnAll.Add_Click({ Invoke-AllUpdates })
$script:ClosingForReal = $false
$trayMenu = New-Object Windows.Forms.ContextMenuStrip
$trayOpen = $trayMenu.Items.Add('PPTX Sayacını aç')
$trayUpdate = $trayMenu.Items.Add('Şimdi güncelle')
$trayLog = $trayMenu.Items.Add('Tarama günlüğü')
$separator = New-Object Windows.Forms.ToolStripSeparator; [void]$trayMenu.Items.Add($separator)
$trayExit = $trayMenu.Items.Add('Çıkış')
$script:TrayIcon = New-Object Windows.Forms.NotifyIcon
$script:TrayIcon.Icon = [System.Drawing.SystemIcons]::Application
$script:TrayIcon.Text = 'PPTX Sayacı — arka planda çalışıyor'
$script:TrayIcon.ContextMenuStrip = $trayMenu
$script:TrayIcon.Visible = $true
$trayOpen.Add_Click({ $form.ShowInTaskbar=$true; $form.Show(); $form.WindowState='Normal'; $form.Activate() })
$script:TrayIcon.Add_DoubleClick({ $form.ShowInTaskbar=$true; $form.Show(); $form.WindowState='Normal'; $form.Activate() })
$trayUpdate.Add_Click({ Invoke-AllUpdates })
$trayLog.Add_Click({ Show-ScanLog })
$trayExit.Add_Click({ $script:ClosingForReal=$true; $form.Close() })
$form.Add_Resize({ if ($form.WindowState -eq 'Minimized') { $form.Hide(); $form.ShowInTaskbar=$false; $status.Text='Arka planda çalışıyor. Sistem tepsisindeki simgeden açabilirsin.' } })
$form.Add_FormClosing({ if ($_.CloseReason -eq [Windows.Forms.CloseReason]::WindowsShutDown) { $script:ClosingForReal=$true; $script:TrayIcon.Visible=$false; return }; if (-not $script:ClosingForReal) { $_.Cancel=$true; $form.Hide(); $form.ShowInTaskbar=$false; $status.Text='Arka planda çalışıyor. Sistem tepsisindeki simgeden açabilirsin.' } })
$script:ScanPipeline = $null
$script:OpenLogBox = $null
$scanWorker = {
    param($Mappings, $Endpoint, $Token, $LogPath)
    $ErrorActionPreference = 'Stop'
    foreach ($mapping in $Mappings) {
        $target = "$($mapping.label) -> $($mapping.sheet)!$($mapping.cell)"
        $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        $ok = $false
        try {
            $scan = Update-OneMapping $mapping $Endpoint $Token
            $message = "$target : $($scan.Count) PPTX"
            $lines = @("[$timestamp] $message") + @($scan.Files | ForEach-Object { "SAYILDI: $_" }) + @($scan.Skipped | ForEach-Object { "ATLANDI: $_" })
            $ok = $true
        } catch {
            $message = "$target : HATA: $($_.Exception.Message)"
            $lines = @("[$timestamp] $message")
        }
        try { Write-ScanLog $LogPath $lines }
        catch { $message += ' (günlük kaydedilemedi)' }
        [pscustomobject]@{ Ok = $ok; Message = $message }
    }
}
function Start-Scan($Mappings, [switch]$Automatic) {
    if ($null -ne $script:ScanPipeline) { return }
    if (-not $Mappings.Count) { $status.Text='Henüz eşleştirme eklenmedi.'; return }
    try { $token = Get-SavedToken } catch { $status.Text='Kayıtlı anahtar okunamadı. Anahtarı yeniden kaydedin.'; return }
    $endpoint = $script:Config.endpoint
    if (-not $token -or $endpoint -notmatch '^https://script\.google\.com/macros/s/[^/?#]+/exec$') {
        $status.Text='Apps Script /exec adresini ve API anahtarını girip ayarları kaydedin.'
        return
    }
    $pipeline = [PowerShell]::Create()
    try {
        $session = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
        foreach ($name in @('Normalize-FolderName','Get-PptxCount','Update-OneMapping','Write-ScanLog')) {
            $session.Commands.Add([System.Management.Automation.Runspaces.SessionStateFunctionEntry]::new($name, (Get-Command $name).Definition))
        }
        $script:ScanRunspace = [RunspaceFactory]::CreateRunspace($session)
        $script:ScanRunspace.Open()
        $pipeline.Runspace = $script:ScanRunspace
        [void]$pipeline.AddScript($scanWorker.ToString()).AddArgument(@($Mappings)).AddArgument($endpoint).AddArgument($token).AddArgument($script:LogPath)
        $script:ScanHandle = $pipeline.BeginInvoke()
        $script:ScanPipeline = $pipeline
        $script:ScanAutomatic = $Automatic.IsPresent
        $btnOne.Enabled = $btnAll.Enabled = $trayUpdate.Enabled = $false
        $status.Text = 'Taranıyor ve Google E-Tablolar güncelleniyor…'
        $scanPoll.Start()
    } catch {
        $pipeline.Dispose()
        if ($script:ScanRunspace) { $script:ScanRunspace.Dispose() }
        $status.Text = 'Tarama başlatılamadı.'
    }
}
function Invoke-AllUpdates([switch]$Automatic) { Start-Scan @($script:Mappings) -Automatic:$Automatic }
$scanPoll = New-Object Windows.Forms.Timer
$scanPoll.Interval = 350
$scanPoll.Add_Tick({
    if (-not $script:ScanHandle.IsCompleted) { return }
    $scanPoll.Stop()
    $workerFailed = $false
    $results = @()
    try { $results = @($script:ScanPipeline.EndInvoke($script:ScanHandle) | ForEach-Object { $_ }) } catch { $workerFailed = $true }
    finally {
        $script:ScanPipeline.Dispose()
        $script:ScanRunspace.Dispose()
        $script:ScanPipeline = $null
        $btnOne.Enabled = $btnAll.Enabled = $trayUpdate.Enabled = $true
    }
    $success = @($results | Where-Object Ok).Count
    $failure = $results.Count - $success
    $status.Text = "Tarama bitti. $success başarılı, $failure başarısız. Ayrıntılar tarama günlüğünde."
    if ($workerFailed) { $status.Text = 'Tarama beklenmedik biçimde kesildi. Ayrıntılar tarama günlüğünde.' }
    if ($script:OpenLogBox) { $script:OpenLogBox.Text = Read-ScanLog }
    if ($form.Visible -and -not $script:ScanAutomatic -and -not $script:OpenLogBox) {
        $summary = New-Object Windows.Forms.Form
        $summary.Text = 'Tarama sonuçları'
        $summary.Size = [Drawing.Size]::new(720,400)
        $summary.StartPosition = 'CenterParent'
        $details = New-Object Windows.Forms.RichTextBox
        $details.Dock = 'Fill'
        $details.ReadOnly = $true
        $details.Text = $status.Text + "`r`n`r`n" + (($results | ForEach-Object Message) -join "`r`n")
        $summary.Controls.Add($details)
        try { [void]$summary.ShowDialog($form) } finally { $summary.Dispose() }
    } elseif (-not $form.Visible) {
        $script:TrayIcon.BalloonTipTitle = 'PPTX Sayacı'
        $script:TrayIcon.BalloonTipText = $status.Text
        $script:TrayIcon.ShowBalloonTip(8000)
    }
})
$script:Timer = New-Object Windows.Forms.Timer
$script:Timer.Interval = $script:Config.intervalMinutes * 60000
$script:Timer.Enabled = $script:Config.hourlyEnabled
$script:Timer.Add_Tick({ Invoke-AllUpdates -Automatic })
try { Save-Config; Set-AutoStart } catch { $status.Text = 'İlk ayarlar kaydedilemedi.' }
$form.Add_Shown({ if ($Background) { $form.Hide(); $form.ShowInTaskbar=$false; Invoke-AllUpdates -Automatic } })
if ($Background) { $form.ShowInTaskbar=$false }
try { [Windows.Forms.Application]::Run($form) } finally {
    $script:Timer.Dispose()
    $scanPoll.Dispose()
    $script:TrayIcon.Visible = $false
    $script:TrayIcon.Dispose()
    if ($script:ScanPipeline) { $script:ScanPipeline.Dispose(); $script:ScanRunspace.Dispose() }
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
