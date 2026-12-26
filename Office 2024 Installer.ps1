#Requires -Version 5.1
<#
.SYNOPSIS
    Gerenciador Completo e Interativo - Microsoft Office LTSC Professional Plus 2024
.DESCRIPTION
    Automatiza download offline, instalação online, instalação offline, seleção de aplicativos,
    uso de arquivos XML existentes, desinstalação, limpeza de cache/sobras e verificação de ativação.
    Monitora em tempo real o progresso do setup.exe (velocidade, tamanho baixado, arquivos e processos).
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

# Garantir UTF-8 no console
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8
} catch {}

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ScriptStartTime = Get-Date
$ScriptVersion = '1.0.0'
$DefaultSetupExe = Join-Path $ScriptDir 'setup.exe'
$DefaultPidKey = 'XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB'
$OutrosDir = Join-Path $ScriptDir '_Outros'
$OsppBackupDir = Join-Path $OutrosDir "Arquivo de backup 'ospp.vbs' para funcionar a verificação com o Script\Office16"

$AllApps = @(
    @{ Id = 'Word';             Label = 'Word';              Default = $true  },
    @{ Id = 'Excel';            Label = 'Excel';             Default = $true  },
    @{ Id = 'PowerPoint';       Label = 'PowerPoint';        Default = $false },
    @{ Id = 'Outlook';          Label = 'Outlook';           Default = $false },
    @{ Id = 'Access';           Label = 'Access';            Default = $false },
    @{ Id = 'OneDrive';         Label = 'OneDrive';          Default = $false },
    @{ Id = 'OneNote';          Label = 'OneNote';           Default = $false },
    @{ Id = 'Publisher';        Label = 'Publisher';         Default = $false },
    @{ Id = 'Teams';            Label = 'Teams';             Default = $false },
    @{ Id = 'SkypeforBusiness'; Label = 'Skype for Business';Default = $false },
    @{ Id = 'Lync';             Label = 'Lync';              Default = $false },
    @{ Id = 'Groove';           Label = 'Groove';            Default = $false },
    @{ Id = 'Bing';             Label = 'Bing';              Default = $false }
)

# ------------------------- Funções Utilitárias -------------------------

function Write-Header {
    param([string]$Subtitle = '')
    Clear-Host
    $nowStr = (Get-Date).ToString('HH:mm:ss  dd/MM/yyyy')
    $startStr = $ScriptStartTime.ToString('HH:mm:ss  dd/MM/yyyy')
    Write-Host '========================================================================' -ForegroundColor DarkCyan
    Write-Host '   Microsoft Office LTSC Professional Plus 2024 (Installer)' -ForegroundColor Cyan
    Write-Host '========================================================================' -ForegroundColor DarkCyan
    Write-Host (" Sessão iniciada : {0}   |   Versão: {1}" -f $startStr, $ScriptVersion) -ForegroundColor DarkGray
    Write-Host (" Horário atual   : {0}" -f $nowStr) -ForegroundColor DarkGray
    if ($Subtitle) {
        Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
        Write-Host " $Subtitle" -ForegroundColor Yellow
    }
    Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
    $isAdmin = Test-IsAdmin
    $adminText = if ($isAdmin) { 'SIM (Administrador)' } else { 'NÃO (Execute como Administrador)' }
    $adminColor = if ($isAdmin) { 'Green' } else { 'Red' }

    $setupOk = Test-Path -LiteralPath $DefaultSetupExe
    $setupText = if ($setupOk) { 'OK' } else { 'NÃO ENCONTRADO (use [7]->[9] para baixar)' }
    $setupColor = if ($setupOk) { 'Green' } else { 'Red' }

    Write-Host " Pasta base : $ScriptDir" -ForegroundColor DarkGray
    Write-Host " Privilégio : " -NoNewline -ForegroundColor DarkGray
    Write-Host $adminText -NoNewline -ForegroundColor $adminColor
    Write-Host '   |   setup.exe: ' -NoNewline -ForegroundColor DarkGray
    Write-Host $setupText -ForegroundColor $setupColor

    if (Get-Command Get-InstalledOfficeInfo -ErrorAction SilentlyContinue) {
        $offInfo = Get-InstalledOfficeInfo
        Write-Host ' Office PC  : ' -NoNewline -ForegroundColor DarkGray
        if ($offInfo -and $offInfo.ProductIds) {
            Write-Host ("{0}  v{1}  ({2}, {3})" -f $offInfo.ProductIds, $offInfo.Version, $offInfo.Platform, $offInfo.Culture) -ForegroundColor Green
            $realApps = @(Get-InstalledOfficeApps)
            Write-Host ' Apps ativos: ' -NoNewline -ForegroundColor DarkGray
            if ($realApps.Count -gt 0) {
                Write-Host ($realApps -join ', ') -ForegroundColor Cyan
            } else {
                Write-Host '(nenhum aplicativo principal detectado)' -ForegroundColor Yellow
            }
            $proofs = @(Get-InstalledProofingPackages)
            Write-Host ' Revisão    : ' -NoNewline -ForegroundColor DarkGray
            if ($proofs.Count -gt 0) {
                Write-Host (($proofs | ForEach-Object { $_.Name }) -join '; ') -ForegroundColor Magenta
            } else {
                Write-Host 'ProofingTools não instalado' -ForegroundColor DarkGray
            }
        } else {
            Write-Host 'Nenhum Office Click-to-Run detectado' -ForegroundColor DarkGray
        }
    }
    Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
}

function Test-IsAdmin {
    try {
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        return $false
    }
}

function Pause-Console {
    param([string]$Message = 'Pressione qualquer tecla para voltar ao menu...')
    Write-Host ''
    Write-Host $Message -ForegroundColor DarkGray
    $null = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
}

function Format-Bytes {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N1} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N0} KB' -f ($Bytes / 1KB)) }
    return ('{0:N0} B' -f $Bytes)
}

function Format-Duration {
    param([TimeSpan]$Span)
    return ('{0:00}:{1:00}:{2:00}' -f [int]$Span.TotalHours, $Span.Minutes, $Span.Seconds)
}

function Get-FolderStats {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) {
        return [pscustomobject]@{
            TotalBytes = [int64]0
            FileCount  = 0
            LatestName = ''
            LatestSize = [int64]0
        }
    }
    $files = Get-ChildItem -LiteralPath $Path -Recurse -File -ErrorAction SilentlyContinue
    if (-not $files) {
        return [pscustomobject]@{
            TotalBytes = [int64]0
            FileCount  = 0
            LatestName = ''
            LatestSize = [int64]0
        }
    }
    $sum = [int64]0
    $latest = $null
    $count = 0
    foreach ($f in $files) {
        $sum += $f.Length
        $count++
        if ($null -eq $latest -or $f.LastWriteTimeUtc -gt $latest.LastWriteTimeUtc) {
            $latest = $f
        }
    }
    return [pscustomobject]@{
        TotalBytes = $sum
        FileCount  = $count
        LatestName = if ($latest) { $latest.Name } else { '' }
        LatestSize = if ($latest) { $latest.Length } else { [int64]0 }
    }
}

function Get-OfflineSources {
    $sources = @()
    $dirs = Get-ChildItem -LiteralPath $ScriptDir -Directory -ErrorAction SilentlyContinue
    foreach ($d in $dirs) {
        $dataPath = Join-Path $d.FullName 'Office\Data'
        if (Test-Path -LiteralPath $dataPath) {
            $verDirs = Get-ChildItem -LiteralPath $dataPath -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' } |
                Sort-Object Name -Descending
            $version = if ($verDirs) { $verDirs[0].Name } else { 'Desconhecida' }
            $stats = Get-FolderStats -Path $dataPath
            $localSetup = Join-Path $d.FullName 'setup.exe'
            $sources += [pscustomobject]@{
                Name      = $d.Name
                Path      = $d.FullName
                DataPath  = $dataPath
                Version   = $version
                SizeBytes = $stats.TotalBytes
                FileCount = $stats.FileCount
                SetupExe  = if (Test-Path -LiteralPath $localSetup) { $localSetup } else { $DefaultSetupExe }
            }
        }
    }
    # Tambem checar se existe Office\Data diretamente na raiz
    $rootData = Join-Path $ScriptDir 'Office\Data'
    if (Test-Path -LiteralPath $rootData) {
        $verDirs = Get-ChildItem -LiteralPath $rootData -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' } |
            Sort-Object Name -Descending
        $version = if ($verDirs) { $verDirs[0].Name } else { 'Desconhecida' }
        $stats = Get-FolderStats -Path $rootData
        $sources += [pscustomobject]@{
            Name      = '(Pasta atual) Office\Data'
            Path      = $ScriptDir
            DataPath  = $rootData
            Version   = $version
            SizeBytes = $stats.TotalBytes
            FileCount = $stats.FileCount
            SetupExe  = $DefaultSetupExe
        }
    }
    return $sources
}

# ------------------------- Seletor de Aplicativos -------------------------

function Get-InstalledOfficeApps {
    $regPath = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
    $installed = @()
    if (-not (Test-Path $regPath)) { return $installed }
    try {
        $p = Get-ItemProperty -Path $regPath -ErrorAction Stop
        $prodId = if ($p.ProductReleaseIds) { ($p.ProductReleaseIds -split ',')[0].Trim() } else { 'ProPlus2024Volume' }
        $exclProp = "$prodId.ExcludedApps"
        $excluded = @()
        if ($null -ne $p.PSObject.Properties[$exclProp] -and $p.$exclProp) {
            $excluded = @($p.$exclProp -split ',' | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ })
        }

        $exeMap = @{
            'Word'             = 'WINWORD.EXE'
            'Excel'            = 'EXCEL.EXE'
            'PowerPoint'       = 'POWERPNT.EXE'
            'Outlook'          = 'OUTLOOK.EXE'
            'Access'           = 'MSACCESS.EXE'
            'OneNote'          = 'ONENOTE.EXE'
            'Publisher'        = 'MSPUB.EXE'
            'Lync'             = 'LYNC.EXE'
            'SkypeforBusiness' = 'LYNC.EXE'
        }
        $o16 = if ($p.InstallationPath) { Join-Path $p.InstallationPath 'root\Office16' } else { '' }

        foreach ($app in $AllApps) {
            $idLow = $app.Id.ToLower()
            $isExcluded = ($excluded -contains $idLow)
            if ($exeMap.ContainsKey($app.Id) -and $o16 -and (Test-Path -LiteralPath $o16)) {
                $exeExists = Test-Path -LiteralPath (Join-Path $o16 $exeMap[$app.Id])
                if ($exeExists -and -not $isExcluded) {
                    $installed += $app.Id
                }
            } elseif (-not $isExcluded) {
                $installed += $app.Id
            }
        }
    } catch {}
    return $installed
}

function Get-InstalledProofingPackages {
    $found = @()
    $paths = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    foreach ($rp in $paths) {
        Get-ItemProperty -Path $rp -ErrorAction SilentlyContinue |
            ForEach-Object {
                $dnProp = $_.PSObject.Properties['DisplayName']
                if ($null -ne $dnProp -and $dnProp.Value) {
                    $dn = [string]$dnProp.Value
                    if ($dn -match 'Office.*\.proof' -or $dn -match 'Proofing Tools') {
                        $dvProp = $_.PSObject.Properties['DisplayVersion']
                        $dv = if ($null -ne $dvProp -and $dvProp.Value) { [string]$dvProp.Value } else { '' }
                        $found += [pscustomobject]@{
                            Name    = $dn
                            Version = $dv
                        }
                    }
                }
            }
    }
    return @($found | Sort-Object Name -Unique)
}

function Select-OfficeApps {
    param(
        [hashtable]$InitialMap = $null,
        [string]$Title = 'SELECIONAR APLICATIVOS DO OFFICE 2024',
        [string]$BannerNote = ''
    )
    $selected = @{}
    foreach ($app in $AllApps) {
        if ($null -ne $InitialMap -and $InitialMap.ContainsKey($app.Id)) {
            $selected[$app.Id] = [bool]$InitialMap[$app.Id]
        } else {
            $selected[$app.Id] = [bool]$app.Default
        }
    }

    while ($true) {
        Write-Header $Title
        if ($BannerNote) {
            Write-Host " $BannerNote" -ForegroundColor Yellow
            Write-Host ''
        }
        Write-Host ' Digite os números para ligar/desligar (ex: 1,2,3 ou 3 4).' -ForegroundColor Gray
        Write-Host ' Atalhos: [W] Word+Excel   [P] Word+Excel+PowerPoint   [T] Todos   [N] Nenhum' -ForegroundColor Cyan
        Write-Host ' [ENTER] Confirmar   [0] Voltar para a tela anterior' -ForegroundColor Green
        Write-Host ''

        for ($i = 0; $i -lt $AllApps.Count; $i++) {
            $app = $AllApps[$i]
            $num = ('{0,2}' -f ($i + 1))
            $on = $selected[$app.Id]
            $mark = if ($on) { '[X]' } else { '[ ]' }
            $color = if ($on) { 'Green' } else { 'DarkGray' }
            Write-Host "  $num) " -NoNewline -ForegroundColor Yellow
            Write-Host "$mark " -NoNewline -ForegroundColor $color
            if ($on) {
                Write-Host $app.Label -ForegroundColor Gray
            } else {
                Write-Host $app.Label -ForegroundColor DarkGray
            }
        }

        $chosenList = @($AllApps | Where-Object { $selected[$_.Id] } | ForEach-Object { $_.Label })
        Write-Host ''
        if ($chosenList.Count -gt 0) {
            Write-Host (" Selecionados ({0}): {1}" -f $chosenList.Count, ($chosenList -join ', ')) -ForegroundColor Green
        } else {
            Write-Host ' ATENÇÃO: Nenhum aplicativo selecionado! (Isso removeria todos)' -ForegroundColor Red
        }

        Write-Host ''
        $resp = Read-Host ' Opção (ENTER confirmar | 0 voltar)'
        if ([string]::IsNullOrWhiteSpace($resp)) {
            if ($chosenList.Count -eq 0) {
                $ok = Read-Host ' Nenhum app marcado. Deseja realmente continuar assim? (S/N)'
                if ($ok -notmatch '^[sS]') { continue }
            }
            return $selected
        }

        $trim = $resp.Trim().ToUpper()
        if ($trim -eq '0') {
            return $null
        }
        if ($trim -eq 'W') {
            foreach ($app in $AllApps) { $selected[$app.Id] = ($app.Id -in @('Word', 'Excel')) }
            continue
        }
        if ($trim -eq 'P') {
            foreach ($app in $AllApps) { $selected[$app.Id] = ($app.Id -in @('Word', 'Excel', 'PowerPoint')) }
            continue
        }
        if ($trim -eq 'T') {
            foreach ($app in $AllApps) { $selected[$app.Id] = $true }
            continue
        }
        if ($trim -eq 'N') {
            foreach ($app in $AllApps) { $selected[$app.Id] = $false }
            continue
        }

        $tokens = $resp -split '[,;\s]+' | Where-Object { $_ -match '^\d+$' }
        foreach ($t in $tokens) {
            $idx = [int]$t - 1
            if ($idx -ge 0 -and $idx -lt $AllApps.Count) {
                $id = $AllApps[$idx].Id
                $selected[$id] = -not $selected[$id]
            }
        }
    }
}

# ------------------------- Construtor de XML -------------------------

function Get-ConfigOptions {
    param(
        [string]$Mode,          # 'Online', 'Download', 'Offline', 'BuildXml'
        [string]$SourcePath = '',
        [string]$DefaultVersion = ''
    )

    while ($true) {
        $selectedApps = Select-OfficeApps
        if ($null -eq $selectedApps) { return $null }

        $arch = '64'
        $lang = 'pt-br'
        $version = $DefaultVersion
        $forceShutdown = 'TRUE'
        $updatesEnabled = 'TRUE'
        $includeProofing = $true
        $removeMSI = $true
        $autoActivate = '1'
        $pidKey = $DefaultPidKey
        $productId = 'ProPlus2024Volume'
        $visioId = ''
        $projectId = ''
        $channel = 'PerpetualVL2024'
        $matchPrevMsi = $false
        $allowCdnFallback = 'TRUE'
        $migrateArch = 'TRUE'
        $displayLevel = 'Full'
        $acceptEula = 'TRUE'
        $pinIcons = 'TRUE'
        $updatePath = ''
        $targetVersion = ''
        $ignoreMsiProduct = ''
        $sharedLicensing = '0'
        $deviceLicensing = '0'
        $sclCacheOverride = '0'
        $enableLogging = $false
        $description = 'Gerado automáticamente pelo Office 2024 Installer.ps1'
        $defaultFileFormat = 'OpenXML'   # 'None', 'OpenXML', 'ODF'

        $step = 1
        while ($step -ge 1 -and $step -le 10) {
            $barFilled = $step * 2
            $barEmpty = 20 - $barFilled
            $stepBar = ('#' * $barFilled) + ('-' * $barEmpty)
            $stepPct = $step * 10
            $stepTitles = @{
                1  = 'Arquitetura (64 bits ou 32 bits)'
                2  = 'Idioma principal'
                3  = 'Versão / Build do Office'
                4  = 'Fechar aplicativos abertos (FORCEAPPSHUTDOWN)'
                5  = 'Atualizações automáticas (Updates)'
                6  = 'Ferramentas de revisão (ProofingTools)'
                7  = 'Remover versões MSI antigas (RemoveMSI)'
                8  = 'Ativação automática (AUTOACTIVATE)'
                9  = 'Chave do produto (PIDKEY)'
                10 = 'Opções avançadas (estilo config.office.com)'
            }

            Write-Header ("ASSISTENTE DE CONFIGURAÇÃO - {0}" -f $Mode)
            Write-Host (" Progresso: [{0}] {1}%  |  Passo {2} de 10" -f $stepBar, $stepPct, $step) -ForegroundColor Cyan
            Write-Host (" Etapa    : {0}" -f $stepTitles[$step]) -ForegroundColor Yellow
            Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
            Write-Host ' [ENTER] Manter padrão   [0] Voltar' -ForegroundColor DarkGray
            Write-Host ''

            switch ($step) {
                1 {
                    Write-Host ' O que e: Define se o Office será instalado em 64 ou 32 bits.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] 64 bits (Recomendado - mais rapido e padrão no Windows moderno)' -ForegroundColor Green
                    Write-Host '  [2] 32 bits (Apenas se usar suplementos antigos de 32 bits)' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: $arch bits]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step = 0; continue }
                    if ($t -eq '2' -or $t -eq '32') { $arch = '32' }
                    elseif ($t -eq '1' -or $t -eq '64' -or $t -eq '') { $arch = '64' }
                    $step++
                }
                2 {
                    Write-Host ' O que e: Idioma dos menus, botoes e ajuda do Office.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] pt-br   (Português do Brasil - Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] MatchOS (Segue automáticamente o idioma do Windows)' -ForegroundColor Gray
                    Write-Host '  [3] en-us   (Inglês)' -ForegroundColor Gray
                    Write-Host '  Ou digite outro código (ex: es-es, fr-fr).' -ForegroundColor DarkGray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: $lang]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    switch ($t) {
                        '1' { $lang = 'pt-br' }
                        '2' { $lang = 'MatchOS' }
                        '3' { $lang = 'en-us' }
                        default { if ($t -ne '') { $lang = $t } }
                    }
                    $step++
                }
                3 {
                    $verLabel = if ($version) { $version } else { 'Mais recente (AUTO)' }
                    Write-Host ' O que e: Escolhe se vai sempre pegar a versão mais nova da Microsoft' -ForegroundColor Gray
                    Write-Host '          ou travar em uma compilação (build) específica.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Sempre a mais recente - AUTO (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Abrir Histórico de Versões para escolher uma build da lista' -ForegroundColor Cyan
                    Write-Host '  [3] Digitar manualmente uma versão específica (ex: 16.0.17932.20884)' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: $verLabel]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '' ) { $step++; continue }
                    if ($t -eq '1' -or $t -match '^[aA][uU][tT][oO]$') {
                        $version = ''
                        $step++
                    } elseif ($t -eq '2' -or $t -match '^[hH]$') {
                        $picked = Show-VersionHistory -AllowSelect
                        if ($picked) {
                            $version = $picked
                            $step++
                        }
                    } elseif ($t -eq '3') {
                        $manual = Read-Host ' Digite a build (ex: 16.0.17932.20884 | 0 voltar)'
                        if ($manual.Trim() -eq '0' -or $manual.Trim() -eq '') { continue }
                        $version = $manual.Trim()
                        $step++
                    } elseif ($t -match '^\d+\.\d+\.\d+\.\d+$') {
                        $version = $t
                        $step++
                    } else {
                        Write-Host ' Opção inválida. Digite 1, 2, 3 ou uma build como 16.0.17932.20884.' -ForegroundColor Yellow
                        Start-Sleep -Seconds 1
                    }
                }
                4 {
                    $def = if ($forceShutdown -eq 'TRUE') { '1' } else { '2' }
                    Write-Host ' O que e: Define o que fazer se Word/Excel estiverem abertos durante o processo.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Sim - Fechar automáticamente para não travar (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Não - Avisar e esperar você fechar manualmente' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: opção $def]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '2' -or $t -match '^[nN]') { $forceShutdown = 'FALSE' }
                    elseif ($t -eq '1' -or $t -match '^[sS]') { $forceShutdown = 'TRUE' }
                    $step++
                }
                5 {
                    $def = if ($updatesEnabled -eq 'TRUE') { '1' } else { '2' }
                    Write-Host ' O que e: Controla se o Office busca correcoes de segurança automáticamente.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Sim - Manter atualizações automáticas ativadas (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Não - Travar na versão instalada (sem atualizar sozinho)' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: opção $def]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '2' -or $t -match '^[nN]') { $updatesEnabled = 'FALSE' }
                    elseif ($t -eq '1' -or $t -match '^[sS]') { $updatesEnabled = 'TRUE' }
                    $step++
                }
                6 {
                    $def = if ($includeProofing) { '1' } else { '2' }
                    Write-Host ' O que e: ProofingTools adiciona corretor ortografico, gramatica, sinonimos' -ForegroundColor Gray
                    Write-Host '          e hifenização no idioma escolhido.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Sim - Incluir ferramentas de revisão (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Não - Pular (instalação um pouco menor)' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: opção $def]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '2' -or $t -match '^[nN]') { $includeProofing = $false }
                    elseif ($t -eq '1' -or $t -match '^[sS]') { $includeProofing = $true }
                    $step++
                }
                7 {
                    $def = if ($removeMSI) { '1' } else { '2' }
                    Write-Host ' O que e: Desinstala versões antigas do Office no formato MSI (2010/2013/2016)' -ForegroundColor Gray
                    Write-Host '          para evitar conflitos com o Office LTSC 2024.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Sim - Remover versões MSI antigas automáticamente (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Não - Manter instalacoes MSI antigas intactas' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: opção $def]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '2' -or $t -match '^[nN]') { $removeMSI = $false }
                    elseif ($t -eq '1' -or $t -match '^[sS]') { $removeMSI = $true }
                    $step++
                }
                8 {
                    $def = if ($autoActivate -eq '1') { '1' } else { '2' }
                    Write-Host ' O que e: Tenta ativar o Office automáticamente ao terminar a instalação,' -ForegroundColor Gray
                    Write-Host '          usando a chave (PIDKEY) configurada no próximo passo.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Sim - Ativar automáticamente (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Não - Deixar para ativar depois' -ForegroundColor Gray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: opção $def]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '2' -or $t -match '^[nN]') { $autoActivate = '0' }
                    elseif ($t -eq '1' -or $t -match '^[sS]') { $autoActivate = '1' }
                    $step++
                }
                9 {
                    $keyShow = if ($pidKey) { $pidKey } else { '(nenhuma)' }
                    Write-Host ' O que e: Chave de licença por volume (GVLK/MAK) gravada no XML.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host "  [1] Usar chave padrão LTSC 2024: $DefaultPidKey" -ForegroundColor Green
                    Write-Host '  [2] Instalar SEM chave no XML' -ForegroundColor Gray
                    Write-Host '  Ou cole uma nova chave diretamente.' -ForegroundColor DarkGray
                    Write-Host ''
                    $ans = Read-Host " Escolha [atual: $keyShow]"
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '1') { $pidKey = $DefaultPidKey }
                    elseif ($t -eq '2' -or $t -match '^[nN][eE][nN][hH][uU][mM][aA]$') { $pidKey = '' }
                    elseif ($t -ne '') { $pidKey = $t }
                    $step++
                }
                10 {
                    Write-Host ' O que e: Painel opcional com as 7 seções do config.office.com:' -ForegroundColor Gray
                    Write-Host '          Produtos (Suite/Visio/Project), Idioma, Instalação (Fallback CDN/' -ForegroundColor Gray
                    Write-Host '          Display/Logs), Atualização, Licenciamento, Geral e Formato Padrão.' -ForegroundColor Gray
                    Write-Host ''
                    Write-Host '  [1] Concluir agora usando os padrões do Office LTSC 2024 (Recomendado)' -ForegroundColor Green
                    Write-Host '  [2] Abrir painel avançado completo (7 seções)' -ForegroundColor Cyan
                    Write-Host ''
                    $ans = Read-Host ' Escolha [padrão: 1]'
                    $t = $ans.Trim()
                    if ($t -eq '0') { $step--; continue }
                    if ($t -eq '2' -or $t -match '^[sS]$') {
                        while ($true) {
                            Write-Header 'PAINEL AVANÇADO (ESTILO CONFIG.OFFICE.COM)'
                            Write-Host '  [1] Produtos e versões  ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("({0} | Canal: {1}{2}{3})" -f $productId, $channel, $(if ($visioId) { " + $visioId" } else { '' }), $(if ($projectId) { " + $projectId" } else { '' })) -ForegroundColor Gray
                            Write-Host '  [2] Idioma              ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("({0}{1} | ProofingTools: {2})" -f $lang, $(if ($matchPrevMsi) { ' + MatchPreviousMSI' } else { '' }), $(if ($includeProofing) { 'Sim' } else { 'Não' })) -ForegroundColor Gray
                            Write-Host '  [3] Instalação          ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("(Display: {0} | AcceptEULA: {1} | PinIcons: {2} | FallbackCDN: {3} | Log: {4})" -f $displayLevel, $acceptEula, $pinIcons, $allowCdnFallback, $(if ($enableLogging) { 'Sim' } else { 'Não' })) -ForegroundColor Gray
                            Write-Host '  [4] Atualização/Upgrade ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("(Updates: {0} | MigrateArch: {1} | RemoveMSI: {2})" -f $updatesEnabled, $migrateArch, $(if ($removeMSI) { 'Sim' } else { 'Não' })) -ForegroundColor Gray
                            Write-Host '  [5] Licenciamento       ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("(AUTOACTIVATE: {0} | SCL: {1} | Device: {2} | Cache: {3})" -f $autoActivate, $sharedLicensing, $deviceLicensing, $sclCacheOverride) -ForegroundColor Gray
                            Write-Host '  [6] Geral               ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("(Descricao: {0})" -f $description) -ForegroundColor Gray
                            Write-Host '  [7] Preferências do app ' -NoNewline -ForegroundColor Cyan
                            Write-Host ("(Formato padrão: {0})" -f $defaultFileFormat) -ForegroundColor Gray
                            Write-Host ''
                            Write-Host '  [ENTER] Concluir e continuar   [0] Voltar ao Passo 9' -ForegroundColor DarkGray
                            $sec = Read-Host ' Escolha a seção para editar'
                            $st = $sec.Trim()
                            if ($st -eq '') { break }
                            if ($st -eq '0') { $step--; break }

                            switch ($st) {
                                '1' {
                                    Write-Host ''
                                    Write-Host ' Suites disponíveis:' -ForegroundColor Yellow
                                    Write-Host '  [1] Office LTSC Professional Plus 2024 VL (ProPlus2024Volume)' -ForegroundColor Gray
                                    Write-Host '  [2] Office LTSC Standard 2024 VL (Standard2024Volume)' -ForegroundColor Gray
                                    Write-Host '  [3] Office LTSC Professional Plus 2021 VL (ProPlus2021Volume)' -ForegroundColor Gray
                                    Write-Host '  [4] Office LTSC Standard 2021 VL (Standard2021Volume)' -ForegroundColor Gray
                                    Write-Host '  [5] Office Professional Plus 2019 VL (ProPlus2019Volume)' -ForegroundColor Gray
                                    Write-Host '  [6] Office Standard 2019 VL (Standard2019Volume)' -ForegroundColor Gray
                                    Write-Host '  [7] Microsoft 365 Apps for enterprise (O365ProPlusRetail)' -ForegroundColor Gray
                                    $sp = Read-Host " Número da suite ou digite Product ID [$productId]"
                                    switch ($sp.Trim()) {
                                        '1' { $productId = 'ProPlus2024Volume';   $channel = 'PerpetualVL2024' }
                                        '2' { $productId = 'Standard2024Volume';  $channel = 'PerpetualVL2024' }
                                        '3' { $productId = 'ProPlus2021Volume';   $channel = 'PerpetualVL2021' }
                                        '4' { $productId = 'Standard2021Volume';  $channel = 'PerpetualVL2021' }
                                        '5' { $productId = 'ProPlus2019Volume';   $channel = 'PerpetualVL2019' }
                                        '6' { $productId = 'Standard2019Volume';  $channel = 'PerpetualVL2019' }
                                        '7' { $productId = 'O365ProPlusRetail';   $channel = 'Current' }
                                        default { if (-not [string]::IsNullOrWhiteSpace($sp)) { $productId = $sp.Trim() } }
                                    }

                                    Write-Host ''
                                    Write-Host ' Visio adicional: [0] Nenhum | [1] VisioPro2024Volume | [2] VisioStd2024Volume | [3] VisioPro2021Volume | [4] VisioStd2021Volume | [5] VisioPro2019Volume | [6] VisioStd2019Volume' -ForegroundColor DarkGray
                                    $vi = Read-Host " Visio (ou digite ID) [$visioId]"
                                    switch ($vi.Trim()) {
                                        '0' { $visioId = '' }
                                        '1' { $visioId = 'VisioPro2024Volume' }
                                        '2' { $visioId = 'VisioStd2024Volume' }
                                        '3' { $visioId = 'VisioPro2021Volume' }
                                        '4' { $visioId = 'VisioStd2021Volume' }
                                        '5' { $visioId = 'VisioPro2019Volume' }
                                        '6' { $visioId = 'VisioStd2019Volume' }
                                        default { if (-not [string]::IsNullOrWhiteSpace($vi)) { $visioId = $vi.Trim() } }
                                    }

                                    Write-Host ' Project adicional: [0] Nenhum | [1] ProjectPro2024Volume | [2] ProjectStd2024Volume | [3] ProjectPro2021Volume | [4] ProjectStd2021Volume | [5] ProjectPro2019Volume | [6] ProjectStd2019Volume' -ForegroundColor DarkGray
                                    $pj = Read-Host " Project (ou digite ID) [$projectId]"
                                    switch ($pj.Trim()) {
                                        '0' { $projectId = '' }
                                        '1' { $projectId = 'ProjectPro2024Volume' }
                                        '2' { $projectId = 'ProjectStd2024Volume' }
                                        '3' { $projectId = 'ProjectPro2021Volume' }
                                        '4' { $projectId = 'ProjectStd2021Volume' }
                                        '5' { $projectId = 'ProjectPro2019Volume' }
                                        '6' { $projectId = 'ProjectStd2019Volume' }
                                        default { if (-not [string]::IsNullOrWhiteSpace($pj)) { $projectId = $pj.Trim() } }
                                    }

                                    Write-Host ' Canais: PerpetualVL2024, PerpetualVL2021, PerpetualVL2019, Current, MonthlyEnterprise, SemiAnnual' -ForegroundColor DarkGray
                                    $ch = Read-Host " Channel [$channel]"
                                    if (-not [string]::IsNullOrWhiteSpace($ch)) { $channel = $ch.Trim() }
                                }
                                '2' {
                                    $mpDef = if ($matchPrevMsi) { 'S' } else { 'N' }
                                    Write-Host ' MatchPreviousMSI: Mantem os idiomas de um Office MSI antigo instalado.' -ForegroundColor DarkGray
                                    $mp = Read-Host " Adicionar MatchPreviousMSI? (S/N) [$mpDef]"
                                    if ($mp -match '^[sS]') { $matchPrevMsi = $true } elseif ($mp -match '^[nN]') { $matchPrevMsi = $false }

                                    $prDef = if ($includeProofing) { 'S' } else { 'N' }
                                    $pr = Read-Host " Incluir ProofingTools? (S/N) [$prDef]"
                                    if ($pr -match '^[sS]') { $includeProofing = $true } elseif ($pr -match '^[nN]') { $includeProofing = $false }
                                }
                                '3' {
                                    Write-Host ' Display Level: Full exibe janela do Office; None instala em silencio.' -ForegroundColor DarkGray
                                    $dl = Read-Host " Display Level (Full/None) [$displayLevel]"
                                    if ($dl.Trim() -match '^[nN][oO][nN][eE]$') { $displayLevel = 'None' } elseif ($dl.Trim() -match '^[fF][uU][lL][lL]$') { $displayLevel = 'Full' }

                                    $ae = Read-Host " AcceptEULA (TRUE/FALSE) [$acceptEula]"
                                    if ($ae.Trim() -match '^[fF]') { $acceptEula = 'FALSE' } elseif ($ae.Trim() -match '^[tT]') { $acceptEula = 'TRUE' }

                                    $pi = Read-Host " PinIconsToTaskbar (fixar icones na barra: TRUE/FALSE) [$pinIcons]"
                                    if ($pi.Trim() -match '^[fF]') { $pinIcons = 'FALSE' } elseif ($pi.Trim() -match '^[tT]') { $pinIcons = 'TRUE' }

                                    Write-Host ' AllowCdnFallback: Se faltar arquivo na pasta offline, baixa da internet automáticamente.' -ForegroundColor DarkGray
                                    $cf = Read-Host " AllowCdnFallback (TRUE/FALSE) [$allowCdnFallback]"
                                    if ($cf.Trim() -match '^[fF]') { $allowCdnFallback = 'FALSE' } elseif ($cf.Trim() -match '^[tT]') { $allowCdnFallback = 'TRUE' }

                                    $lgDef = if ($enableLogging) { 'S' } else { 'N' }
                                    $lg = Read-Host " Ativar Logging detalhado em %TEMP%? (S/N) [$lgDef]"
                                    if ($lg -match '^[sS]') { $enableLogging = $true } elseif ($lg -match '^[nN]') { $enableLogging = $false }
                                }
                                '4' {
                                    $ma = Read-Host " MigrateArch (migrar 32->64 bits automáticamente: TRUE/FALSE) [$migrateArch]"
                                    if ($ma.Trim() -match '^[fF]') { $migrateArch = 'FALSE' } elseif ($ma.Trim() -match '^[tT]') { $migrateArch = 'TRUE' }

                                    $up = Read-Host " UpdatePath opcional (caminho local/rede; ENTER = padrão Microsoft) [$updatePath]"
                                    if ($up.Trim() -ne '') { $updatePath = $up.Trim() }

                                    $tv = Read-Host " TargetVersion opcional (fixar versão de update; ENTER = nenhuma) [$targetVersion]"
                                    if ($tv.Trim() -ne '') { $targetVersion = $tv.Trim() }

                                    $ig = Read-Host " RemoveMSI IgnoreProduct opcional (ex: VisPro,PrjPro; ENTER = nenhum) [$ignoreMsiProduct]"
                                    if ($ig.Trim() -ne '') { $ignoreMsiProduct = $ig.Trim() }
                                }
                                '5' {
                                    $sl = Read-Host " SharedComputerLicensing (0 = PC pessoal | 1 = RDS/multiusuário) [$sharedLicensing]"
                                    if ($sl.Trim() -in @('0', '1')) { $sharedLicensing = $sl.Trim() }
                                    $dv = Read-Host " DeviceBasedLicensing (0 = padrão | 1 = por dispositivo) [$deviceLicensing]"
                                    if ($dv.Trim() -in @('0', '1')) { $deviceLicensing = $dv.Trim() }
                                    $sc = Read-Host " SCLCacheOverride (0 = padrão | 1 = ativado) [$sclCacheOverride]"
                                    if ($sc.Trim() -in @('0', '1')) { $sclCacheOverride = $sc.Trim() }
                                }
                                '6' {
                                    $ds = Read-Host " Info Description (observação dentro do XML) [$description]"
                                    if (-not [string]::IsNullOrWhiteSpace($ds)) { $description = $ds.Trim() }
                                }
                                '7' {
                                    Write-Host ''
                                    Write-Host ' Formato de Arquivo Padrão (Word / Excel / PowerPoint):' -ForegroundColor Yellow
                                    Write-Host '  [1] Office Open XML (.docx, .xlsx, .pptx) - recomendado Microsoft Office' -ForegroundColor Gray
                                    Write-Host '  [2] OpenDocument / ODF (.odt, .ods, .odp) - compatibilidade LibreOffice' -ForegroundColor Gray
                                    Write-Host '  [3] Não configurar (manter padrão atual do Office)' -ForegroundColor DarkGray
                                    $ff = Read-Host " Escolha [$defaultFileFormat]"
                                    switch ($ff.Trim()) {
                                        '1' { $defaultFileFormat = 'OpenXML' }
                                        '2' { $defaultFileFormat = 'ODF' }
                                        '3' { $defaultFileFormat = 'None' }
                                    }
                                }
                            }
                        }
                        if ($step -lt 10) { continue }
                    }
                    $step++
                }
            }
        }

        if ($step -eq 0) {
            continue
        }

        return [pscustomobject]@{
            SelectedApps     = $selectedApps
            Architecture     = $arch
            Language         = $lang
            Version          = $version
            SourcePath       = $SourcePath
            ForceShutdown    = $forceShutdown
            UpdatesEnabled   = $updatesEnabled
            IncludeProofing  = $includeProofing
            RemoveMSI        = $removeMSI
            AutoActivate     = $autoActivate
            PidKey           = $pidKey
            ProductId        = $productId
            VisioId          = $visioId
            ProjectId        = $projectId
            Channel          = $channel
            MatchPreviousMSI = $matchPrevMsi
            AllowCdnFallback = $allowCdnFallback
            MigrateArch      = $migrateArch
            DisplayLevel     = $displayLevel
            AcceptEULA       = $acceptEula
            PinIcons         = $pinIcons
            UpdatePath       = $updatePath
            TargetVersion    = $targetVersion
            IgnoreMsiProduct = $ignoreMsiProduct
            SharedLicensing  = $sharedLicensing
            DeviceLicensing  = $deviceLicensing
            SCLCacheOverride = $sclCacheOverride
            EnableLogging    = $enableLogging
            Description       = $description
            DefaultFileFormat = $defaultFileFormat
        }
    }
}

function Build-OfficeXmlString {
    param([pscustomobject]$Options)

    $guid = [guid]::NewGuid().ToString()
    $addAttrs = "OfficeClientEdition=`"$($Options.Architecture)`" Channel=`"$($Options.Channel)`""
    if (-not [string]::IsNullOrWhiteSpace($Options.SourcePath)) {
        $escapedSrc = [System.Security.SecurityElement]::Escape($Options.SourcePath)
        $addAttrs += " SourcePath=`"$escapedSrc`" AllowCdnFallback=`"$($Options.AllowCdnFallback)`""
    }
    if (-not [string]::IsNullOrWhiteSpace($Options.Version)) {
        $addAttrs += " Version=`"$($Options.Version)`""
    }
    $addAttrs += " MigrateArch=`"$($Options.MigrateArch)`""

    $prodAttrs = "ID=`"$($Options.ProductId)`""
    if (-not [string]::IsNullOrWhiteSpace($Options.PidKey)) {
        $prodAttrs += " PIDKEY=`"$($Options.PidKey)`""
    }

    $escapedDesc = [System.Security.SecurityElement]::Escape($Options.Description)
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("<Configuration ID=`"$guid`">")
    $lines.Add("  <Info Description=`"$escapedDesc`" />")
    $lines.Add("  <Add $addAttrs>")
    $lines.Add("    <Product $prodAttrs>")
    $lines.Add("      <Language ID=`"$($Options.Language)`" />")
    if ($Options.MatchPreviousMSI) {
        $lines.Add('      <Language ID="MatchPreviousMSI" />')
    }

    foreach ($app in $AllApps) {
        if (-not $Options.SelectedApps[$app.Id]) {
            $lines.Add("      <ExcludeApp ID=`"$($app.Id)`" />")
        }
    }

    $lines.Add('    </Product>')

    $OfficialGvlks = @{
        'ProPlus2024Volume'    = 'XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB'
        'Standard2024Volume'   = 'V28N4-JG22K-W66P8-VTMGK-H6HGR'
        'VisioPro2024Volume'   = 'B7TN8-FJ8V3-7QYCP-HQPMV-YY89G'
        'VisioStd2024Volume'   = 'JMMVY-XFNQC-KK4HK-9H7R3-WQQTV'
        'ProjectPro2024Volume' = 'FQQ23-N4YCY-73HQ3-FM9WC-76HF4'
        'ProjectStd2024Volume' = 'PD3TT-NTHQQ-VC7CY-MFXK3-G87F8'
    }

    if (-not [string]::IsNullOrWhiteSpace($Options.VisioId)) {
        $vKeyAttr = if ($OfficialGvlks.ContainsKey($Options.VisioId)) { " PIDKEY=`"$($OfficialGvlks[$Options.VisioId])`"" } else { '' }
        $lines.Add("    <Product ID=`"$($Options.VisioId)`"$vKeyAttr>")
        $lines.Add("      <Language ID=`"$($Options.Language)`" />")
        if (-not $Options.SelectedApps['Lync']) {
            $lines.Add('      <ExcludeApp ID="Lync" />')
        }
        $lines.Add('    </Product>')
    }
    if (-not [string]::IsNullOrWhiteSpace($Options.ProjectId)) {
        $pKeyAttr = if ($OfficialGvlks.ContainsKey($Options.ProjectId)) { " PIDKEY=`"$($OfficialGvlks[$Options.ProjectId])`"" } else { '' }
        $lines.Add("    <Product ID=`"$($Options.ProjectId)`"$pKeyAttr>")
        $lines.Add("      <Language ID=`"$($Options.Language)`" />")
        if (-not $Options.SelectedApps['Lync']) {
            $lines.Add('      <ExcludeApp ID="Lync" />')
        }
        $lines.Add('    </Product>')
    }

    if ($Options.IncludeProofing -and $Options.Language -ne 'MatchOS') {
        $lines.Add('    <Product ID="ProofingTools">')
        $lines.Add("      <Language ID=`"$($Options.Language)`" />")
        $lines.Add('    </Product>')
    }

    $lines.Add('  </Add>')
    $lines.Add("  <Property Name=`"SharedComputerLicensing`" Value=`"$($Options.SharedLicensing)`" />")
    $lines.Add("  <Property Name=`"FORCEAPPSHUTDOWN`" Value=`"$($Options.ForceShutdown)`" />")
    $lines.Add("  <Property Name=`"DeviceBasedLicensing`" Value=`"$($Options.DeviceLicensing)`" />")
    $lines.Add("  <Property Name=`"SCLCacheOverride`" Value=`"$($Options.SCLCacheOverride)`" />")
    $lines.Add("  <Property Name=`"AUTOACTIVATE`" Value=`"$($Options.AutoActivate)`" />")
    $lines.Add("  <Property Name=`"PinIconsToTaskbar`" Value=`"$($Options.PinIcons)`" />")

    $updAttrs = "Enabled=`"$($Options.UpdatesEnabled)`""
    if (-not [string]::IsNullOrWhiteSpace($Options.UpdatePath)) {
        $updAttrs += " UpdatePath=`"$([System.Security.SecurityElement]::Escape($Options.UpdatePath))`""
    }
    if (-not [string]::IsNullOrWhiteSpace($Options.TargetVersion)) {
        $updAttrs += " TargetVersion=`"$($Options.TargetVersion)`""
    }
    $lines.Add("  <Updates $updAttrs />")

    if ($Options.RemoveMSI) {
        if (-not [string]::IsNullOrWhiteSpace($Options.IgnoreMsiProduct)) {
            $lines.Add('  <RemoveMSI>')
            foreach ($ig in ($Options.IgnoreMsiProduct -split '[,;\s]+' | Where-Object { $_ })) {
                $lines.Add("    <IgnoreProduct ID=`"$ig`" />")
            }
            $lines.Add('  </RemoveMSI>')
        } else {
            $lines.Add('  <RemoveMSI />')
        }
    }
    if ($Options.EnableLogging) {
        $lines.Add('  <Logging Level="Standard" Path="%temp%" />')
    }
    if ($Options.DefaultFileFormat -eq 'OpenXML') {
        $lines.Add('  <AppSettings>')
        $lines.Add('    <User Key="software\microsoft\office\16.0\excel\options" Name="defaultformat" Value="51" Type="REG_DWORD" App="excel16" Id="L_SaveExcelfilesas" />')
        $lines.Add('    <User Key="software\microsoft\office\16.0\powerpoint\options" Name="defaultformat" Value="27" Type="REG_DWORD" App="ppt16" Id="L_SavePowerPointfilesas" />')
        $lines.Add('    <User Key="software\microsoft\office\16.0\word\options" Name="defaultformat" Value="" Type="REG_SZ" App="word16" Id="L_SaveWordfilesas" />')
        $lines.Add('  </AppSettings>')
    } elseif ($Options.DefaultFileFormat -eq 'ODF') {
        $lines.Add('  <AppSettings>')
        $lines.Add('    <User Key="software\microsoft\office\16.0\excel\options" Name="defaultformat" Value="60" Type="REG_DWORD" App="excel16" Id="L_SaveExcelfilesas" />')
        $lines.Add('    <User Key="software\microsoft\office\16.0\powerpoint\options" Name="defaultformat" Value="35" Type="REG_DWORD" App="ppt16" Id="L_SavePowerPointfilesas" />')
        $lines.Add('    <User Key="software\microsoft\office\16.0\word\options" Name="defaultformat" Value="OpenDocument Text" Type="REG_SZ" App="word16" Id="L_SaveWordfilesas" />')
        $lines.Add('  </AppSettings>')
    }
    $lines.Add("  <Display Level=`"$($Options.DisplayLevel)`" AcceptEULA=`"$($Options.AcceptEULA)`" />")
    $lines.Add('</Configuration>')

    return ($lines -join "`r`n")
}

function Show-ConfigSummary {
    param([pscustomobject]$Options)
    $inc = @($AllApps | Where-Object { $Options.SelectedApps[$_.Id] } | ForEach-Object { $_.Label })
    $exc = @($AllApps | Where-Object { -not $Options.SelectedApps[$_.Id] } | ForEach-Object { $_.Label })

    Write-Host ''
    Write-Host ' --- RESUMO DA CONFIGURAÇÃO ---' -ForegroundColor Yellow
    Write-Host (" Apps INCLUIDOS  : {0}" -f $(if ($inc) { $inc -join ', ' } else { '(nenhum)' })) -ForegroundColor Green
    Write-Host (" Apps EXCLUIDOS  : {0}" -f $(if ($exc) { $exc -join ', ' } else { '(nenhum)' })) -ForegroundColor DarkGray
    Write-Host (" Produto / Canal : {0} | {1}" -f $Options.ProductId, $Options.Channel)
    Write-Host (" Arquitetura     : {0}-bit" -f $Options.Architecture)
    Write-Host (" Idioma          : {0}{1}" -f $Options.Language, $(if ($Options.MatchPreviousMSI) { ' + MatchPreviousMSI' } else { '' }))
    Write-Host (" Versão          : {0}" -f $(if ($Options.Version) { $Options.Version } else { 'Mais recente (automática)' }))
    if ($Options.SourcePath) {
        Write-Host (" Origem Offline  : {0}" -f $Options.SourcePath) -ForegroundColor Cyan
    }
    Write-Host (" Display Level   : {0} | Log: {1}" -f $Options.DisplayLevel, $(if ($Options.EnableLogging) { 'Standard (%temp%)' } else { 'Padrão' }))
    Write-Host (" FORCEAPPSHUTDOWN: {0} | Updates: {1} | AUTOACTIVATE: {2}" -f $Options.ForceShutdown, $Options.UpdatesEnabled, $Options.AutoActivate)
    Write-Host ' ------------------------------' -ForegroundColor Yellow
}

function Save-TempXml {
    param([string]$XmlContent)
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $path = Join-Path $env:TEMP "Office2024_Auto_$stamp.xml"
    [System.IO.File]::WriteAllText($path, $XmlContent, (New-Object System.Text.UTF8Encoding($false)))
    return $path
}

function Check-XmlPlaceholder {
    param([string]$XmlPath)
    $raw = Get-Content -LiteralPath $XmlPath -Raw -Encoding UTF8
    if ($raw -match 'Version="16\.0\.x+[^"]*"' -or $raw -match 'Version="[^"]*[xXyY]{3,}[^"]*"') {
        Write-Host ''
        Write-Host ' [AVISO IMPORTANTE] Este XML contem um marcador de versão inválido:' -ForegroundColor Yellow
        if ($raw -match 'Version="([^"]+)"') {
            Write-Host "   Version=`"$($Matches[1])`"" -ForegroundColor Red
        }
        Write-Host ' O setup.exe pode falhar com esse texto genérico.' -ForegroundColor Gray
        Write-Host '  [1] Remover o atributo Version em uma copia temporaria (usar mais recente)' -ForegroundColor Green
        Write-Host '  [2] Substituir por uma versão específica (ex: 16.0.17932.20884)' -ForegroundColor Cyan
        Write-Host '  [3] Manter o arquivo exatamente como esta' -ForegroundColor DarkGray
        Write-Host '  [0] Voltar para a tela anterior' -ForegroundColor DarkGray
        $choice = Read-Host ' Escolha [1]'
        if ($choice.Trim() -match '^0$') {
            return $null
        }
        if ([string]::IsNullOrWhiteSpace($choice) -or $choice.Trim() -eq '1') {
            $fixed = $raw -replace '\s+Version="[^"]+"', ''
            $tmp = Save-TempXml -XmlContent $fixed
            Write-Host " Copia temporaria corrigida criada em: $tmp" -ForegroundColor Green
            return $tmp
        }
        if ($choice.Trim() -eq '2') {
            $v = Read-Host ' Digite a versão desejada (ex: 16.0.17932.20884)'
            if (-not [string]::IsNullOrWhiteSpace($v)) {
                $fixed = $raw -replace 'Version="[^"]+"', "Version=`"$($v.Trim())`""
                $tmp = Save-TempXml -XmlContent $fixed
                Write-Host " Copia temporaria corrigida criada em: $tmp" -ForegroundColor Green
                return $tmp
            }
        }
    }
    return $XmlPath
}

function Show-XmlFileSummary {
    param([string]$XmlPath)
    try {
        [xml]$doc = Get-Content -LiteralPath $XmlPath -Raw -Encoding UTF8
        $add = $doc.Configuration.Add
        $prod = $add.Product | Select-Object -First 1
        $ver = if ($add.HasAttribute('Version')) { $add.Version } else { '(mais recente)' }
        $ed = if ($add.HasAttribute('OfficeClientEdition')) { "$($add.OfficeClientEdition)-bit" } else { '?' }
        $ch = if ($add.HasAttribute('Channel')) { $add.Channel } else { '?' }
        $langNodes = @($prod.Language | ForEach-Object { $_.ID })
        $langWord = if ($langNodes.Count -eq 1) { 'Idioma' } else { 'Idiomas' }
        $langs = $langNodes -join ', '
        $excl = @($prod.ExcludeApp | ForEach-Object { $_.ID })
        $incl = @($AllApps | Where-Object { $excl -notcontains $_.Id } | ForEach-Object { $_.Label })
        Write-Host ("   Produto : {0} | {1} | Canal: {2}" -f $prod.ID, $ed, $ch) -ForegroundColor Gray
        Write-Host ("   Versão  : {0} | {1}: {2}" -f $ver, $langWord, $langs) -ForegroundColor Gray
        Write-Host ("   Inclui  : {0}" -f $(if ($incl) { $incl -join ', ' } else { '(nenhum - desinstalação)' })) -ForegroundColor $(if ($incl) { 'Green' } else { 'Red' })
    } catch {
        Write-Host '   (Não foi possível interpretar o resumo deste XML)' -ForegroundColor DarkGray
    }
}

# ------------------------- Execucao Monitorada -------------------------

function Invoke-OdtMonitored {
    param(
        [string]$SetupExe,
        [string]$Action,         # 'download' ou 'configure'
        [string]$XmlPath,
        [string]$WorkingDir
    )

    if (-not (Test-Path -LiteralPath $SetupExe)) {
        Write-Host " ERRO: setup.exe não encontrado em: $SetupExe" -ForegroundColor Red
        return 1
    }
    if (-not (Test-Path -LiteralPath $XmlPath)) {
        Write-Host " ERRO: Arquivo XML não encontrado em: $XmlPath" -ForegroundColor Red
        return 1
    }

    $argsString = "/$Action `"$XmlPath`""
    $watchDataDir = Join-Path $WorkingDir 'Office\Data'
    $initialStats = Get-FolderStats -Path $watchDataDir
    $startTime = Get-Date
    $lastTime = $startTime
    $lastBytes = $initialStats.TotalBytes
    $peakSpeed = [double]0
    $seenLogs = @{}

    Get-ChildItem -LiteralPath $env:TEMP -Filter '*.log' -ErrorAction SilentlyContinue | ForEach-Object {
        $seenLogs[$_.FullName] = $_.LastWriteTimeUtc
    }

    Write-Host ''
    Write-Host '========================================================================' -ForegroundColor Cyan
    Write-Host (" EXECUTANDO: setup.exe {0}" -f $argsString) -ForegroundColor Gray
    Write-Host (" Pasta de trabalho: {0}" -f $WorkingDir) -ForegroundColor DarkGray
    Write-Host (" Inicio: {0}" -f ($startTime.ToString('dd/MM/yyyy HH:mm:ss'))) -ForegroundColor DarkGray
    Write-Host '========================================================================' -ForegroundColor Cyan
    Write-Host ''

    if ($Action -eq 'download') {
        Write-Host ' Monitorando download em tempo real...' -ForegroundColor Yellow
        Write-Host ' Pressione [C] ou [ESC] a qualquer momento para cancelar e voltar ao menu.' -ForegroundColor DarkGray
    } else {
        Write-Host ' Monitorando instalação/desinstalação em tempo real...' -ForegroundColor Yellow
        Write-Host ' (A janela oficial do Office pode exibir "Microsoft 365", mas instala o LTSC 2024.)' -ForegroundColor DarkGray
        Write-Host ' Pressione [C] ou [ESC] a qualquer momento para cancelar e voltar ao menu.' -ForegroundColor DarkGray
    }
    Write-Host ''

    $proc = Start-Process -FilePath $SetupExe -ArgumentList $argsString -WorkingDirectory $WorkingDir -PassThru
    $lastPrintedLine = ''
    $cancelled = $false
    $estimatedTotalBytes = 3430MB
    $spinnerIdx = 0

    while (-not $proc.HasExited) {
        Start-Sleep -Milliseconds 1000
        $spinnerIdx++

        # Verifica cancelamento sem travar o loop
        try {
            if ($Host.UI.RawUI.KeyAvailable) {
                $key = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
                if ($key.Character -eq 'c' -or $key.Character -eq 'C' -or $key.VirtualKeyCode -eq 27) {
                    Write-Host ''
                    Write-Host ''
                    $ansCancel = Read-Host ' Deseja realmente CANCELAR está operação e voltar ao menu? (S/N) [N]'
                    if ($ansCancel -match '^[sS]') {
                        $cancelled = $true
                        Write-Host ' Cancelando processos (setup.exe / OfficeC2RClient)...' -ForegroundColor Yellow
                        try { if (-not $proc.HasExited) { Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue } } catch {}
                        Get-Process -Name 'OfficeC2RClient' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
                        break
                    }
                    Write-Host ' Continuando monitoramento...' -ForegroundColor DarkGray
                }
            }
        } catch {}

        $now = Get-Date
        $elapsed = $now - $startTime
        $dt = [Math]::Max(0.2, ($now - $lastTime).TotalSeconds)

        $proc.Refresh()
        $ramMb = [Math]::Round($proc.WorkingSet64 / 1MB, 1)
        $cpuSec = [Math]::Round($proc.CPU, 1)

        if ($Action -eq 'download') {
            $stats = Get-FolderStats -Path $watchDataDir
            $deltaBytes = [Math]::Max(0, $stats.TotalBytes - $lastBytes)
            $instSpeedMb = ($deltaBytes / 1MB) / $dt
            $avgSpeedMb = (($stats.TotalBytes - $initialStats.TotalBytes) / 1MB) / [Math]::Max(1, $elapsed.TotalSeconds)
            if ($instSpeedMb -gt $peakSpeed) { $peakSpeed = $instSpeedMb }

            $pct = [Math]::Min(99, [Math]::Floor(($stats.TotalBytes / $estimatedTotalBytes) * 100))
            $filled = [Math]::Floor($pct / 5)
            $bar = ('#' * $filled) + ('-' * (20 - $filled))

            $etaText = ''
            if ($avgSpeedMb -gt 0.2 -and $stats.TotalBytes -lt $estimatedTotalBytes) {
                $remSec = (($estimatedTotalBytes - $stats.TotalBytes) / 1MB) / $avgSpeedMb
                $etaText = " | ETA: $(Format-Duration ([TimeSpan]::FromSeconds($remSec)))"
            }

            $statusLine = ("[{0}] {1,2}% | {2} | {3:N1} MB/s{4} | {5}" -f `
                $bar, $pct, (Format-Bytes $stats.TotalBytes), $instSpeedMb, $etaText, (Format-Duration $elapsed))

            Write-Host ("`r{0}   " -f $statusLine.PadRight(98)) -NoNewline -ForegroundColor Green
            $host.UI.RawUI.WindowTitle = "Office 2024 - Download $pct% ($(Format-Bytes $stats.TotalBytes))"

            if ($stats.LatestName -and $stats.LatestName -ne $lastPrintedLine) {
                $clearLen = 100
                try { $clearLen = [Math]::Max(60, $Host.UI.RawUI.WindowSize.Width - 2) } catch {}
                Write-Host ("" + (' ' * $clearLen) + "") -NoNewline
                Write-Host ("  -> Gravando: {0} ({1})" -f $stats.LatestName, (Format-Bytes $stats.LatestSize)) -ForegroundColor Cyan
                $lastPrintedLine = $stats.LatestName
                Write-Host ("{0}" -f $statusLine.PadRight([Math]::Min($clearLen, $statusLine.Length))) -NoNewline -ForegroundColor Green
            }

            $lastBytes = $stats.TotalBytes
        } else {
            $c2r = Get-Process -Name 'OfficeClickToRun', 'OfficeC2RClient' -ErrorAction SilentlyContinue
            $c2rInfo = if ($c2r) {
                $totalC2rMb = [Math]::Round((($c2r | Measure-Object -Property WorkingSet64 -Sum).Sum) / 1MB, 0)
                "C2R($($c2r.Count)x, ${totalC2rMb}MB)"
            } else {
                'Aguardando C2R'
            }

            # Barra animada ou % real se disponível no registro de cenario ClickToRun
            $realPct = $null
            try {
                $scenKeys = Get-ChildItem -Path 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Scenario' -Recurse -ErrorAction SilentlyContinue
                foreach ($sk in $scenKeys) {
                    $props = Get-ItemProperty -Path $sk.PSPath -ErrorAction SilentlyContinue
                    if ($null -ne $props.PSObject.Properties['PercentComplete'] -and $props.PercentComplete -ge 0 -and $props.PercentComplete -le 100) {
                        $realPct = [int]$props.PercentComplete
                        break
                    }
                }
            } catch {}

            if ($null -ne $realPct) {
                $filled = [Math]::Floor($realPct / 5)
                $bar = ('#' * $filled) + ('-' * (20 - $filled))
                $pctText = ('{0,2}%' -f $realPct)
                $host.UI.RawUI.WindowTitle = "Office 2024 - Progresso $realPct% ($(Format-Duration $elapsed))"
            } else {
                $pos = $spinnerIdx % 17
                $bar = ('-' * $pos) + '####' + ('-' * (16 - $pos))
                $pctText = 'ativo'
                $host.UI.RawUI.WindowTitle = "Office 2024 - Em andamento ($(Format-Duration $elapsed))"
            }

            $maxW = 80
            try { $maxW = [Math]::Max(40, $Host.UI.RawUI.WindowSize.Width - 2) } catch {}
            $statusLine = ("[{0}] {1} | {2} | {3}" -f $bar, $pctText, (Format-Duration $elapsed), $c2rInfo)
            if ($statusLine.Length -gt $maxW) { $statusLine = $statusLine.Substring(0, $maxW) }
            Write-Host ("`r{0}" -f $statusLine.PadRight($maxW)) -NoNewline -ForegroundColor Cyan
        }

        $lastTime = $now
    }

    if ($cancelled) {
        $host.UI.RawUI.WindowTitle = 'Microsoft Office LTSC Professional Plus 2024 (Installer)'
        Write-Host ''
        Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
        Write-Host ' Resultado   : CANCELADO PELO USUARIO (retornando ao menu)' -ForegroundColor Yellow
        Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
        return -1
    }

    $proc.WaitForExit()
    $exitCode = $proc.ExitCode
    $totalElapsed = (Get-Date) - $startTime
    $host.UI.RawUI.WindowTitle = 'Microsoft Office LTSC Professional Plus 2024 (Installer)'

    if ($exitCode -eq 0) {
        Write-Host ("`r[####################] 100% | Tempo total: {0}                              " -f (Format-Duration $totalElapsed)) -ForegroundColor Green
    }

    Write-Host ''
    Write-Host ''
    Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
    Write-Host (" Tempo total : {0}" -f (Format-Duration $totalElapsed)) -ForegroundColor Gray

    if ($Action -eq 'download') {
        $finalStats = Get-FolderStats -Path $watchDataDir
        $downloaded = [Math]::Max(0, $finalStats.TotalBytes - $initialStats.TotalBytes)
        Write-Host (" Pasta final : {0}" -f $watchDataDir) -ForegroundColor Gray
        Write-Host (" Tamanho     : {0} ({1} arquivos | +{2} nesta sessao)" -f (Format-Bytes $finalStats.TotalBytes), $finalStats.FileCount, (Format-Bytes $downloaded)) -ForegroundColor Gray
        Write-Host (" Pico vel.   : {0:N1} MB/s" -f $peakSpeed) -ForegroundColor Gray
    }

    if ($exitCode -eq 0) {
        Write-Host (" Resultado   : CONCLUÍDO COM SUCESSO (ExitCode: {0})" -f $exitCode) -ForegroundColor Green
    } else {
        Write-Host (" Resultado   : FINALIZADO COM CÓDIGO {0}" -f $exitCode) -ForegroundColor Red
        Write-Host ' Dica: verifique se ha conexao com a internet, antivirus bloqueando,' -ForegroundColor Yellow
        Write-Host '       ou outro programa Office aberto. Logs recentes em %TEMP%:' -ForegroundColor Yellow
        $newLogs = Get-ChildItem -LiteralPath $env:TEMP -Filter '*.log' -ErrorAction SilentlyContinue |
            Where-Object { (-not $seenLogs.ContainsKey($_.FullName)) -or ($_.LastWriteTimeUtc -gt $seenLogs[$_.FullName]) } |
            Sort-Object LastWriteTimeUtc -Descending |
            Select-Object -First 3
        foreach ($l in $newLogs) {
            Write-Host "   - $($l.FullName)" -ForegroundColor DarkGray
        }
    }
    Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray

    return $exitCode
}

# ------------------------- Acoes do Menu -------------------------

function Invoke-OnlineInstall {
    while ($true) {
        $opts = Get-ConfigOptions -Mode 'Instalação Online'
        if ($null -eq $opts) { return }

        Write-Header 'CONFIRMAR INSTALAÇÃO ONLINE'
        Show-ConfigSummary -Options $opts
        Write-Host '  [S] Iniciar   [0] Voltar para editar' -ForegroundColor DarkGray

        $confirm = Read-Host ' Iniciar download e instalação online agora? (S/0) [S]'
        if ($confirm.Trim() -eq '0') { continue }
        if ($confirm.Trim() -match '^[nN]$') { return }

        $xml = Build-OfficeXmlString -Options $opts
        $tmpXml = Save-TempXml -XmlContent $xml

        $saveOpt = Read-Host ' Deseja salvar tambem uma copia permanente desse XML na pasta? (S/N) [N]'
        if ($saveOpt -match '^[sS]') {
            $name = Read-Host ' Nome do arquivo (sem .xml) [configuration-personalizado]'
            if ([string]::IsNullOrWhiteSpace($name)) { $name = 'configuration-personalizado' }
            $dest = Join-Path $ScriptDir "$name.xml"
            [System.IO.File]::WriteAllText($dest, $xml, (New-Object System.Text.UTF8Encoding($false)))
            Write-Host " XML salvo em: $dest" -ForegroundColor Green
        }

        Invoke-OdtMonitored -SetupExe $DefaultSetupExe -Action 'configure' -XmlPath $tmpXml -WorkingDir $ScriptDir | Out-Null
        Pause-Console
        return
    }
}

function Invoke-OfflineDownload {
    while ($true) {
        $opts = Get-ConfigOptions -Mode 'Download Offline'
        if ($null -eq $opts) { return }

        Write-Header 'DESTINO DO DOWNLOAD OFFLINE'
        Show-ConfigSummary -Options $opts

        $defaultFolder = if ($opts.Version) { "Office - v$($opts.Version)" } else { "Office - Offline $(Get-Date -Format 'dd-MM-yyyy')" }
        Write-Host " Pasta de destino sugerida: $defaultFolder" -ForegroundColor Cyan
        Write-Host '  [1] Criar subpasta organizada (recomendado, copia o setup.exe junto)' -ForegroundColor Green
        Write-Host '  [2] Baixar direto na pasta atual (Office\Data)' -ForegroundColor Gray
        Write-Host '  [0] Voltar ao menu principal' -ForegroundColor DarkGray
        $destChoice = Read-Host ' Escolha [1]'

        if ($destChoice.Trim() -eq '0') { continue }

        $targetDir = $ScriptDir
        if ([string]::IsNullOrWhiteSpace($destChoice) -or $destChoice.Trim() -eq '1') {
            $folderName = Read-Host " Nome da subpasta (0 voltar) [$defaultFolder]"
            if ($folderName.Trim() -eq '0') { continue }
            if ([string]::IsNullOrWhiteSpace($folderName)) { $folderName = $defaultFolder }
            $targetDir = Join-Path $ScriptDir $folderName.Trim()
            if (-not (Test-Path -LiteralPath $targetDir)) {
                New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
            }
            $targetSetup = Join-Path $targetDir 'setup.exe'
            if (-not (Test-Path -LiteralPath $targetSetup) -and (Test-Path -LiteralPath $DefaultSetupExe)) {
                Copy-Item -LiteralPath $DefaultSetupExe -Destination $targetSetup -Force
            }
        } else {
            $targetSetup = $DefaultSetupExe
        }

        $xml = Build-OfficeXmlString -Options $opts
        $savedXml = Join-Path $targetDir 'configuration.xml'
        $tmpXml = Save-TempXml -XmlContent $xml

        $confirm = Read-Host " Iniciar download para '$targetDir'? (S/0) [S]"
        if ($confirm.Trim() -eq '0') { continue }
        if ($confirm.Trim() -match '^[nN]$') { return }

        $code = Invoke-OdtMonitored -SetupExe $targetSetup -Action 'download' -XmlPath $tmpXml -WorkingDir $targetDir
        if ($code -eq 0 -and $targetDir -ne $ScriptDir) {
            [System.IO.File]::WriteAllText($savedXml, $xml, (New-Object System.Text.UTF8Encoding($false)))
            Write-Host " XML de referência salvo em: $savedXml" -ForegroundColor Green
        }
        Pause-Console
        return
    }
}

function Invoke-OfflineInstall {
    while ($true) {
        Write-Header 'INSTALAR A PARTIR DE ARQUIVOS OFFLINE'
        $sources = @(Get-OfflineSources)
        if ($sources.Count -eq 0) {
            Write-Host ' Nenhuma pasta offline com Office\Data encontrada na pasta base.' -ForegroundColor Yellow
            Write-Host ' Use a opção [2] primeiro para baixar os arquivos offline.' -ForegroundColor Gray
            Pause-Console
            return
        }

        Write-Host ' Fontes offline encontradas:' -ForegroundColor Yellow
        Write-Host ''
        for ($i = 0; $i -lt $sources.Count; $i++) {
            $s = $sources[$i]
            Write-Host ("  [{0}] {1}" -f ($i + 1), $s.Name) -ForegroundColor Gray
            Write-Host ("      Versão: {0} | Tamanho: {1} | Arquivos: {2}" -f $s.Version, (Format-Bytes $s.SizeBytes), $s.FileCount) -ForegroundColor Cyan
        }
        Write-Host '  [0] Voltar ao menu principal' -ForegroundColor DarkGray
        Write-Host ''
        $idxInput = Read-Host ' Escolha o número da fonte [1]'
        if ($idxInput.Trim() -match '^0$') { return }

        $idx = 0
        if (-not [string]::IsNullOrWhiteSpace($idxInput) -and $idxInput -match '^\d+$') {
            $idx = [int]$idxInput - 1
        }
        if ($idx -lt 0 -or $idx -ge $sources.Count) {
            Write-Host ' Opção inválida.' -ForegroundColor Red
            Pause-Console
            continue
        }

        $chosen = $sources[$idx]
        $verDefault = if ($chosen.Version -ne 'Desconhecida') { $chosen.Version } else { '' }
        $opts = Get-ConfigOptions -Mode 'Instalação Offline' -SourcePath $chosen.Path -DefaultVersion $verDefault
        if ($null -eq $opts) { continue }

        Write-Header 'CONFIRMAR INSTALAÇÃO OFFLINE'
        Show-ConfigSummary -Options $opts
        Write-Host '  [S] Iniciar   [0] Voltar para fontes offline' -ForegroundColor DarkGray

        $confirm = Read-Host ' Iniciar instalação offline agora? (S/0) [S]'
        if ($confirm.Trim() -eq '0') { continue }
        if ($confirm.Trim() -match '^[nN]$') { return }

        $xml = Build-OfficeXmlString -Options $opts
        $tmpXml = Save-TempXml -XmlContent $xml

        Invoke-OdtMonitored -SetupExe $chosen.SetupExe -Action 'configure' -XmlPath $tmpXml -WorkingDir $chosen.Path | Out-Null
        Pause-Console
        return
    }
}

function Invoke-ExistingXml {
    while ($true) {
        Write-Header 'USAR UM ARQUIVO .XML EXISTENTE'
        $xmlFiles = @(Get-ChildItem -LiteralPath $ScriptDir -Filter '*.xml' -File -ErrorAction SilentlyContinue | Sort-Object Name)
        if ($xmlFiles.Count -eq 0) {
            Write-Host ' Nenhum arquivo .xml encontrado na pasta base.' -ForegroundColor Yellow
            Pause-Console
            return
        }

        for ($i = 0; $i -lt $xmlFiles.Count; $i++) {
            Write-Host ("  [{0}] {1}" -f ($i + 1), $xmlFiles[$i].Name) -ForegroundColor Gray
            Show-XmlFileSummary -XmlPath $xmlFiles[$i].FullName
            Write-Host ''
        }
        Write-Host '  [0] Voltar ao menu principal' -ForegroundColor DarkGray
        Write-Host ''

        $sel = Read-Host ' Escolha o número do XML (0 para voltar)'
        if ([string]::IsNullOrWhiteSpace($sel) -or $sel.Trim() -match '^0$') { return }
        if ($sel -notmatch '^\d+$') { continue }
        $idx = [int]$sel - 1
        if ($idx -lt 0 -or $idx -ge $xmlFiles.Count) {
            Write-Host ' Opção inválida.' -ForegroundColor Red
            Pause-Console
            continue
        }

        $xmlPath = $xmlFiles[$idx].FullName
        Write-Host ''
        Write-Host " Arquivo escolhido: $($xmlFiles[$idx].Name)" -ForegroundColor Cyan
        Write-Host '  [1] Instalar / Configurar agora (/configure)' -ForegroundColor Green
        Write-Host '  [2] Apenas baixar arquivos offline (/download)' -ForegroundColor Yellow
        Write-Host '  [0] Voltar ao menu principal' -ForegroundColor DarkGray
        $mode = Read-Host ' Escolha a ação [1]'
        if ($mode.Trim() -eq '0') { continue }
        $action = if ($mode.Trim() -eq '2') { 'download' } else { 'configure' }

        $finalXml = Check-XmlPlaceholder -XmlPath $xmlPath
        if ($null -eq $finalXml) { continue }
        Invoke-OdtMonitored -SetupExe $DefaultSetupExe -Action $action -XmlPath $finalXml -WorkingDir $ScriptDir | Out-Null
        Pause-Console
        return
    }
}

function Invoke-GenerateXmlOnly {
    while ($true) {
        $opts = Get-ConfigOptions -Mode 'Gerar XML Personalizado'
        if ($null -eq $opts) { return }

        Write-Header 'SALVAR XML PERSONALIZADO'
        Show-ConfigSummary -Options $opts

        $name = Read-Host ' Nome do arquivo (sem .xml | 0 voltar) [configuration-personalizado]'
        if ($name.Trim() -eq '0') { continue }
        if ([string]::IsNullOrWhiteSpace($name)) { $name = 'configuration-personalizado' }
        $dest = Join-Path $ScriptDir "$name.xml"

        if (Test-Path -LiteralPath $dest) {
            $ov = Read-Host " O arquivo '$name.xml' já existe. Sobrescrever? (S/N | 0 voltar) [N]"
            if ($ov.Trim() -eq '0') { continue }
            if ($ov -notmatch '^[sS]') { return }
        }

        $xml = Build-OfficeXmlString -Options $opts
        [System.IO.File]::WriteAllText($dest, $xml, (New-Object System.Text.UTF8Encoding($false)))
        Write-Host ''
        Write-Host " Arquivo salvo com sucesso: $dest" -ForegroundColor Green
        Pause-Console
        return
    }
}

function Invoke-UninstallOffice {
    while ($true) {
        Write-Header 'DESINSTALAR OFFICE 2024'
        $info = Get-InstalledOfficeInfo
        if ($info) {
            Write-Host (" Instalação detectada: {0} | Versão {1} | {2}" -f $info.ProductIds, $info.Version, $info.Platform) -ForegroundColor Cyan
            Write-Host ''
        }

        Write-Host '  [1] Desinstalar TUDO do Office + ProofingTools (Remove All=TRUE)' -ForegroundColor Red
        Write-Host '  [2] Remover apenas aplicativos específicos (escolha o que FICA)' -ForegroundColor Yellow
        Write-Host '  [3] Usar o arquivo configuration-desinstalar.xml desta pasta' -ForegroundColor Gray
        $proofPkgs = @(Get-InstalledProofingPackages)
        if ($proofPkgs.Count -gt 0) {
            Write-Host '  [4] Remover apenas o pacote ProofingTools (.proof)' -ForegroundColor Magenta
        }
        Write-Host '  [0] Voltar ao menu principal' -ForegroundColor DarkGray
        Write-Host ''

        $opt = Read-Host ' Escolha uma opção'
        $t = $opt.Trim()
        if ($t -match '^0$' -or $t -eq '') { return }

        if ($t -eq '1') {
            Write-Host ''
            Write-Host ' ATENÇÃO: Isso ira remover COMPLETAMENTE todos os produtos Click-to-Run do Office' -ForegroundColor Red
            Write-Host '          (incluindo Word, Excel, Visio, Project e ProofingTools).' -ForegroundColor Yellow
            $ok = Read-Host ' Digite SIM para confirmar (ou 0/ENTER para voltar)'
            if ($ok -ne 'SIM') { continue }

            $removeAllXml = @"
<Configuration>
  <Remove All="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
  <Display Level="Full" AcceptEULA="TRUE" />
</Configuration>
"@
            $tmpXml = Save-TempXml -XmlContent $removeAllXml
            Invoke-OdtMonitored -SetupExe $DefaultSetupExe -Action 'configure' -XmlPath $tmpXml -WorkingDir $ScriptDir | Out-Null
            Pause-Console
            return
        }

        if ($t -eq '2') {
            $realInstalled = @(Get-InstalledOfficeApps)
            $initMap = @{}
            foreach ($app in $AllApps) {
                $initMap[$app.Id] = ($realInstalled -contains $app.Id)
            }

            Write-Header 'REMOVER APENAS APLICATIVOS ESPECIFICOS'
            Write-Host (" Detectados agora : {0}" -f $(if ($realInstalled.Count -gt 0) { $realInstalled -join ', ' } else { '(nenhum)' })) -ForegroundColor Green
            Write-Host ''
            Write-Host ' IMPORTANTE:' -ForegroundColor Red
            Write-Host '   [X] MARCADO    = VAI PERMANECER instalado' -ForegroundColor Green
            Write-Host '   [ ] DESMARCADO = VAI SER REMOVIDO' -ForegroundColor Red
            Write-Host ''
            $go = Read-Host ' Aperte ENTER para selecionar (ou 0 para voltar)'
            if ($go.Trim() -match '^0$') { continue }

            $keepMap = Select-OfficeApps -InitialMap $initMap -Title 'REMOÇÃO SELETIVA (MARCADO = FICA | DESMARCADO = REMOVE)' -BannerNote 'ATENÇÃO: Deixe [X] apenas no que deseja MANTER. Tudo que ficar [ ] será REMOVIDO.'
            if ($null -eq $keepMap) { continue }

            $keepList = @($AllApps | Where-Object { $keepMap[$_.Id] } | ForEach-Object { $_.Label })
            $removeList = @($AllApps | Where-Object { -not $keepMap[$_.Id] } | ForEach-Object { $_.Label })

            $arch = if ($info -and $info.Platform -eq 'x86') { '32' } else { '64' }
            $verAttr = if ($info -and $info.Version) { " Version=`"$($info.Version)`"" } else { '' }
            $prodId = if ($info -and $info.ProductIds) { ($info.ProductIds -split ',')[0].Trim() } else { 'ProPlus2024Volume' }
            $culture = if ($info -and $info.Culture) { $info.Culture } else { 'pt-br' }
            $channelReal = if ($info -and $info.Audience -match 'LTSC2024') { 'PerpetualVL2024' }
                elseif ($info -and $info.Audience -match 'LTSC2021') { 'PerpetualVL2021' }
                elseif ($info -and $info.Audience -match '2019') { 'PerpetualVL2019' }
                else { 'PerpetualVL2024' }

            $lines = New-Object System.Collections.Generic.List[string]
            $lines.Add('<Configuration>')
            $lines.Add("  <Add OfficeClientEdition=`"$arch`" Channel=`"$channelReal`"$verAttr>")
            $lines.Add("    <Product ID=`"$prodId`">")
            $lines.Add("      <Language ID=`"$culture`" />")
            foreach ($app in $AllApps) {
                if (-not $keepMap[$app.Id]) {
                    $lines.Add("      <ExcludeApp ID=`"$($app.Id)`" />")
                }
            }
            $lines.Add('    </Product>')
            $lines.Add('  </Add>')
            $lines.Add('  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />')
            $lines.Add('  <Display Level="Full" AcceptEULA="TRUE" />')
            $lines.Add('</Configuration>')

            Write-Header 'CONFIRMAR REMOÇÃO SELETIVA'
            Write-Host (" Serão MANTIDOS  : {0}" -f $(if ($keepList) { $keepList -join ', ' } else { '(nenhum)' })) -ForegroundColor Green
            Write-Host (" Serão REMOVIDOS : {0}" -f $(if ($removeList) { $removeList -join ', ' } else { '(nenhum)' })) -ForegroundColor Red
            Write-Host (" Produto / Canal : {0} | {1} ({2}-bit, {3})" -f $prodId, $channelReal, $arch, $culture) -ForegroundColor Gray
            Write-Host (" Versão atual    : {0}" -f $(if ($info -and $info.Version) { $info.Version } else { 'Auto' })) -ForegroundColor DarkGray
            Write-Host ''
            $ok = Read-Host ' Digite SIM para aplicar (ou 0/ENTER para voltar)'
            if ($ok -ne 'SIM') { continue }

            $tmpXml = Save-TempXml -XmlContent ($lines -join "`r`n")
            Invoke-OdtMonitored -SetupExe $DefaultSetupExe -Action 'configure' -XmlPath $tmpXml -WorkingDir $ScriptDir | Out-Null
            Pause-Console
            return
        }

        if ($t -eq '3') {
            $uninstXml = Join-Path $ScriptDir 'configuration-desinstalar.xml'
            if (-not (Test-Path -LiteralPath $uninstXml)) {
                Write-Host " ERRO: Não encontrado: $uninstXml" -ForegroundColor Red
                Pause-Console
                continue
            }

            Write-Host ''
            Write-Host " ATENÇÃO: Isso irá desinstalar o Office usando: $uninstXml" -ForegroundColor Yellow
            $ok = Read-Host ' Digite SIM para confirmar (ou 0/ENTER para voltar)'
            if ($ok -ne 'SIM') { continue }

            $finalXml = Check-XmlPlaceholder -XmlPath $uninstXml
            if ($null -eq $finalXml) { continue }
            Invoke-OdtMonitored -SetupExe $DefaultSetupExe -Action 'configure' -XmlPath $finalXml -WorkingDir $ScriptDir | Out-Null
            Pause-Console
            return
        }

        if ($t -eq '4' -and $proofPkgs.Count -gt 0) {
            Write-Header 'REMOVER APENAS PROOFINGTOOLS (.PROOF)'
            Write-Host ' Pacotes de revisão encontrados:' -ForegroundColor Magenta
            foreach ($pp in $proofPkgs) {
                Write-Host ("   - {0} ({1})" -f $pp.Name, $pp.Version) -ForegroundColor Gray
            }
            Write-Host ''
            $ok = Read-Host ' Digite SIM para remover o ProofingTools (ou 0/ENTER para voltar)'
            if ($ok -ne 'SIM') { continue }
            $culture = if ($info -and $info.Culture) { $info.Culture } else { 'pt-br' }
            $rmProofXml = @"
<Configuration>
  <Remove>
    <Product ID="ProofingTools">
      <Language ID="$culture" />
    </Product>
  </Remove>
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
  <Display Level="Full" AcceptEULA="TRUE" />
</Configuration>
"@
            $tmpXml = Save-TempXml -XmlContent $rmProofXml
            Invoke-OdtMonitored -SetupExe $DefaultSetupExe -Action 'configure' -XmlPath $tmpXml -WorkingDir $ScriptDir | Out-Null
            Pause-Console
            return
        }
    }
}

function Get-KnownVersionHistory {
    $url = 'https://learn.microsoft.com/pt-br/officeupdates/update-history-office-2024'
    $list = @()
    $seen = @{}

    # Consulta primeiro a CDN oficial (mesma fonte do atualizador do Office)
    $cdnBuild = Get-CdnLatestOfficeVersion
    if ($cdnBuild) {
        $seen[$cdnBuild] = $true
        $list += [pscustomobject]@{
            Date   = 'Mais recente (CDN oficial da Microsoft)'
            Build  = $cdnBuild
            Source = 'CDN oficial + Microsoft Learn (online)'
        }
    }

    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $resp = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 8 -ErrorAction Stop
        $html = $resp.Content
        $pattern = '(\d{1,2}\s+de\s+[a-zç]+\s+de\s+\d{4}).{0,220}?(17932\.\d{5})'
        $matchesFound = [regex]::Matches($html, $pattern, [System.Text.RegularExpressions.RegexOptions]::Singleline -bor [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        foreach ($m in $matchesFound) {
            $build = "16.0.$($m.Groups[2].Value)"
            if (-not $seen.ContainsKey($build)) {
                $seen[$build] = $true
                $dateStr = ($m.Groups[1].Value -replace '\s+', ' ').Trim()
                $list += [pscustomobject]@{
                    Date   = $dateStr
                    Build  = $build
                    Source = 'Microsoft Learn (online)'
                }
            }
            if ($list.Count -ge 16) { break }
        }
    } catch {}

    if ($list.Count -eq 0) {
        $list = @(
            [pscustomobject]@{ Date = 'Referência offline (pasta)';   Build = '16.0.17932.20884'; Source = 'Local' },
            [pscustomobject]@{ Date = 'Configuração.xml (site OCT)';  Build = '16.0.17932.20670'; Source = 'Local' },
            [pscustomobject]@{ Date = 'Exemplo nas suas notas';       Build = '16.0.17932.20408'; Source = 'Local' },
            [pscustomobject]@{ Date = 'Print "Office Ativado"';       Build = '16.0.17932.20360'; Source = 'Local' },
            [pscustomobject]@{ Date = '11 de março de 2025';          Build = '16.0.17932.20286'; Source = 'Local' },
            [pscustomobject]@{ Date = '11 de fevereiro de 2025';      Build = '16.0.17932.20252'; Source = 'Local' },
            [pscustomobject]@{ Date = '14 de janeiro de 2025';        Build = '16.0.17932.20222'; Source = 'Local' },
            [pscustomobject]@{ Date = '10 de dezembro de 2024';       Build = '16.0.17932.20190'; Source = 'Local' },
            [pscustomobject]@{ Date = '12 de novembro de 2024';       Build = '16.0.17932.20162'; Source = 'Local' },
            [pscustomobject]@{ Date = '8 de outubro de 2024';         Build = '16.0.17932.20130'; Source = 'Local' }
        )
    }
    return $list
}

function Show-VersionHistory {
    param([switch]$AllowSelect)
    while ($true) {
        Write-Header 'HISTÓRICO DE VERSÕES - OFFICE LTSC 2024 (PERPETUALVL2024)'
        Write-Host ' Consultando a CDN oficial e a Microsoft Learn...' -ForegroundColor DarkGray
        $versions = @(Get-KnownVersionHistory)
        $srcLabel = if ($versions.Count -gt 0) { $versions[0].Source } else { 'Local' }
        Write-Host " Origem: $srcLabel" -ForegroundColor Cyan
        Write-Host ''

        for ($i = 0; $i -lt $versions.Count; $i++) {
            $v = $versions[$i]
            $num = ('{0,2}' -f ($i + 1))
            $lineColor = if ($v.Date -match 'CDN oficial') { 'Green' } else { 'Gray' }
            Write-Host ("  [{0}] {1,-18} | {2}" -f $num, $v.Build, $v.Date) -ForegroundColor $lineColor
        }
        Write-Host ''
        Write-Host '  [A] Abrir pagina completa no navegador (Microsoft Learn)' -ForegroundColor Cyan
        Write-Host '  [0] Voltar para a tela anterior' -ForegroundColor DarkGray
        Write-Host ''

        if ($AllowSelect) {
            $ans = Read-Host ' Escolha o número da versão para usar (ou A para site | 0 voltar)'
        } else {
            $ans = Read-Host ' Digite A para abrir no navegador ou 0 para voltar'
        }
        $t = $ans.Trim()
        if ($t -match '^0$' -or $t -eq '') { return $null }
        if ($t -match '^[aA]$') {
            Start-Process 'https://learn.microsoft.com/pt-br/officeupdates/update-history-office-2024'
            continue
        }
        if ($AllowSelect -and $t -match '^\d+$') {
            $idx = [int]$t - 1
            if ($idx -ge 0 -and $idx -lt $versions.Count) {
                return $versions[$idx].Build
            }
        }
    }
}

function Get-InstalledOfficeInfo {
    $regPath = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
    if (-not (Test-Path $regPath)) { return $null }
    try {
        $p = Get-ItemProperty -Path $regPath -ErrorAction Stop
        return [pscustomobject]@{
            Version     = $p.VersionToReport
            Platform    = $p.Platform
            Culture     = $p.ClientCulture
            ProductIds  = $p.ProductReleaseIds
            InstallPath = $p.InstallationPath
            Audience    = $p.AudienceData
            CDNBaseUrl  = $p.CDNBaseUrl
        }
    } catch {
        return $null
    }
}

function Get-OfficeInstallDir {
    $info = Get-InstalledOfficeInfo
    if ($info -and $info.InstallPath) {
        $root16 = Join-Path $info.InstallPath 'root\Office16'
        if (Test-Path -LiteralPath $root16) { return $root16 }
        if (Test-Path -LiteralPath $info.InstallPath) { return $info.InstallPath }
    }
    $fallbackCandidates = @(
        (Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16'),
        (Join-Path $env:ProgramFiles 'Microsoft Office\Office16'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\Office16')
    )
    return ($fallbackCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1)
}

function Invoke-CheckActivation {
    while ($true) {
        Write-Header 'VERIFICAR ATIVAÇÃO E INFORMAÇÕES DO OFFICE'

        $info = Get-InstalledOfficeInfo
        Write-Host ' --- INFORMAÇÕES DA INSTALAÇÃO ---' -ForegroundColor Cyan
        if ($info) {
            Write-Host (" Produtos instalados : {0}" -f $info.ProductIds) -ForegroundColor Gray
            Write-Host (" Versão (Build)      : {0}" -f $info.Version) -ForegroundColor Gray
            Write-Host (" Arquitetura         : {0}" -f $info.Platform) -ForegroundColor Gray
            Write-Host (" Pasta de instalação : {0}" -f $info.InstallPath) -ForegroundColor Gray
            if ($info.CDNBaseUrl) {
                Write-Host (" Canal (CDNBaseUrl)  : {0}" -f $info.CDNBaseUrl) -ForegroundColor DarkGray
            }
        } else {
            Write-Host ' Office Click-to-Run não encontrado no Registro.' -ForegroundColor Yellow
        }
        Write-Host ''

        $candidates = @()
        if ($info -and $info.InstallPath) {
            $candidates += (Join-Path $info.InstallPath 'root\Office16\ospp.vbs')
            $candidates += (Join-Path $info.InstallPath 'Office16\ospp.vbs')
        }
        $candidates += @(
            (Join-Path $env:ProgramFiles 'Microsoft Office\Office16\ospp.vbs'),
            (Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\ospp.vbs'),
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\Office16\ospp.vbs'),
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\ospp.vbs'),
            (Join-Path $OsppBackupDir 'OSPP.VBS')
        )

        $ospp = $candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
        if (-not $ospp) {
            Write-Host ' ERRO: ospp.vbs não encontrado em nenhum dos locais padrão nem no backup.' -ForegroundColor Red
            Pause-Console
            return
        }

        $vNextCandidates = @()
        if ($info -and $info.InstallPath) {
            $vNextCandidates += (Join-Path $info.InstallPath 'root\Office16\vNextDiag.ps1')
            $vNextCandidates += (Join-Path $info.InstallPath 'Office16\vNextDiag.ps1')
        }
        $vNextCandidates += @(
            (Join-Path $env:ProgramFiles 'Microsoft Office\Office16\vNextDiag.ps1'),
            (Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\vNextDiag.ps1'),
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\Office16\vNextDiag.ps1'),
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\vNextDiag.ps1'),
            (Join-Path $OsppBackupDir 'vNextDiag.ps1')
        )
        $vNext = $vNextCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1

        Write-Host " --- STATUS DA ATIVAÇÃO (ospp.vbs /dstatus) ---" -ForegroundColor Cyan
        Write-Host " Script usado: $ospp" -ForegroundColor DarkGray
        Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
        & cscript //nologo $ospp /dstatus
        Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
        Write-Host ''
        Write-Host '  [1] Atualizar status agora' -ForegroundColor Gray
        if ($vNext) {
            Write-Host '  [2] Executar diagnóstico adicional (vNextDiag.ps1)' -ForegroundColor Cyan
        }
        Write-Host '  [0] Voltar ao menu anterior' -ForegroundColor DarkGray

        $act = Read-Host ' Escolha uma opção'
        $t = $act.Trim()
        if ($t -match '^0$' -or $t -eq '') { return }
        if ($t -eq '2' -and $vNext) {
            Write-Host ''
            Write-Host " Executando: $vNext" -ForegroundColor Cyan
            Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
            & powershell -NoProfile -ExecutionPolicy Bypass -File $vNext
            Write-Host '------------------------------------------------------------------------' -ForegroundColor DarkGray
            Pause-Console
        }
    }
}

function Invoke-CleanCache {
    Write-Header 'LIMPEZA DE CACHE DO OFFICE 2024'
    $targets = @(
        (Join-Path $env:LocalAppData 'Microsoft\Office\16.0\OfficeFileCache'),
        (Join-Path $env:ProgramData 'Microsoft\OfficeTelemetry')
    )

    foreach ($t in $targets) {
        if (Test-Path -LiteralPath $t) {
            $stats = Get-FolderStats -Path $t
            Write-Host (" Removendo ({0}): {1}" -f (Format-Bytes $stats.TotalBytes), $t) -ForegroundColor Yellow
            Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue
            if (Test-Path -LiteralPath $t) {
                Write-Host "   [AVISO] Alguns arquivos ainda existem (podem estar em uso)." -ForegroundColor Red
            } else {
                Write-Host "   [OK] Removido." -ForegroundColor Green
            }
        } else {
            Write-Host " (Não existe): $t" -ForegroundColor DarkGray
        }
    }
    Write-Host ''
    Write-Host ' Limpeza de cache concluída.' -ForegroundColor Green
    Pause-Console
}

function Invoke-CleanLeftovers {
    Write-Header 'EXCLUIR TODAS AS SOBRAS DO OFFICE (POS-DESINSTALAÇÃO)'
    Write-Host ' ATENÇÃO: Use está opção SOMENTE depois de desinstalar o Office!' -ForegroundColor Red
    Write-Host ' Verificando sobras encontradas no computador...' -ForegroundColor DarkGray
    Write-Host ''

    $targets = @(
        (Join-Path $env:ProgramFiles 'Microsoft Office'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office'),
        (Join-Path $env:CommonProgramFiles 'Microsoft Shared\Office16'),
        (Join-Path $env:CommonProgramFiles 'Microsoft Shared\ClickToRun'),
        (Join-Path ${env:CommonProgramFiles(x86)} 'Microsoft Shared\Office16'),
        (Join-Path ${env:CommonProgramFiles(x86)} 'Microsoft Shared\ClickToRun'),
        (Join-Path $env:ProgramData 'Microsoft\Office'),
        (Join-Path $env:LocalAppData 'Microsoft\Office'),
        (Join-Path $env:AppData 'Microsoft\Office'),
        (Join-Path $env:LocalAppData 'Microsoft\Office\16.0\OfficeFileCache'),
        (Join-Path $env:ProgramData 'Microsoft\OfficeTelemetry')
    ) | Where-Object { $_ } | Select-Object -Unique

    $existingCount = 0
    foreach ($t in $targets) {
        if (Test-Path -LiteralPath $t) {
            $stats = Get-FolderStats -Path $t
            Write-Host ("  [ENCONTRADA] {0,-10} | {1}" -f (Format-Bytes $stats.TotalBytes), $t) -ForegroundColor Yellow
            $existingCount++
        } else {
            Write-Host ("  [LIMPA]      -          | {0}" -f $t) -ForegroundColor DarkGray
        }
    }

    $officeProcs = @(Get-Process -Name 'WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'ONENOTE', 'MSACCESS', 'MSPUB', 'OfficeClickToRun', 'OfficeC2RClient', 'integrator' -ErrorAction SilentlyContinue)
    if ($officeProcs.Count -gt 0) {
        $pNames = ($officeProcs | Select-Object -ExpandProperty ProcessName -Unique) -join ', '
        Write-Host ''
        Write-Host "  [PROCESSOS ATIVOS] $pNames (serao encerrados antes da limpeza)" -ForegroundColor Yellow
    }

    Write-Host ''
    if ($existingCount -eq 0 -and $officeProcs.Count -eq 0) {
        Write-Host ' Nenhuma sobra encontrada. Tudo já está limpo!' -ForegroundColor Green
        Pause-Console
        return
    }

    Write-Host ' [0] / [ENTER] Voltar ao menu anterior' -ForegroundColor DarkGray
    $ok = Read-Host ' Digite SIM para parar processos/ClickToRunSvc e remover as sobras acima'
    if ($ok -ne 'SIM') {
        Write-Host ' Cancelado.' -ForegroundColor Gray
        Pause-Console
        return
    }

    if ($officeProcs.Count -gt 0) {
        Write-Host ' Encerrando processos do Office...' -ForegroundColor Yellow
        $officeProcs | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 1
    }

    Write-Host ' Parando servico ClickToRunSvc...' -ForegroundColor Yellow
    & net stop ClickToRunSvc 2>&1 | Out-Null

    Write-Host ''
    foreach ($t in $targets) {
        if (Test-Path -LiteralPath $t) {
            Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue
            if (Test-Path -LiteralPath $t) {
                Write-Host "  [AVISO] Não foi possível apagar tudo (em uso): $t" -ForegroundColor Red
            } else {
                Write-Host "  [REMOVIDO] $t" -ForegroundColor Green
            }
        }
    }
    Write-Host ''
    Write-Host ' Limpeza de sobras concluída.' -ForegroundColor Green
    Pause-Console
}

function Invoke-CleanTempLogs {
    Write-Header 'LIMPEZA DE LOGS ANTIGOS DO INSTALADOR (%TEMP%)'
    $logs = @(Get-ChildItem -LiteralPath $env:TEMP -Filter '*.log' -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^(Office|Setup|DESK|C2R|WINWORD|EXCEL)' -or $_.Name -match '-\d{8}-\d{4}\.log$' })

    if ($logs.Count -eq 0) {
        Write-Host ' Nenhum log antigo do Office/ODT encontrado em %TEMP%.' -ForegroundColor Green
        Pause-Console
        return
    }

    $totalBytes = ($logs | Measure-Object -Property Length -Sum).Sum
    $logWord = if ($logs.Count -eq 1) { 'arquivo de log' } else { 'arquivos de log' }
    Write-Host (" Encontrados {0} {1} ({2}):" -f $logs.Count, $logWord, (Format-Bytes $totalBytes)) -ForegroundColor Yellow
    Write-Host ''
    $logs | Select-Object -First 8 | ForEach-Object {
        Write-Host ("  - {0} ({1})" -f $_.Name, (Format-Bytes $_.Length)) -ForegroundColor DarkGray
    }
    if ($logs.Count -gt 8) {
        $extraCount = $logs.Count - 8
        $extraWord = if ($extraCount -eq 1) { 'arquivo' } else { 'arquivos' }
        Write-Host ("  ... e mais {0} {1}." -f $extraCount, $extraWord) -ForegroundColor DarkGray
    }
    Write-Host ''
    $ok = Read-Host ' Remover todos esses logs agora? (S/N) [N]'
    if ($ok -notmatch '^[sS]') { return }

    $removed = 0
    foreach ($l in $logs) {
        try {
            Remove-Item -LiteralPath $l.FullName -Force -ErrorAction Stop
            $removed++
        } catch {}
    }
    Write-Host ''
    $remWord = if ($removed -eq 1) { 'log removido' } else { 'logs removidos' }
    Write-Host (" [OK] {0} de {1} {2} com sucesso." -f $removed, $logs.Count, $remWord) -ForegroundColor Green
    Pause-Console
}

function Get-CdnLatestOfficeVersion {
    param(
        [string]$CDNBaseUrl = 'http://officecdn.microsoft.com/pr/7983bac0-e531-40cf-be00-fd24fe66619c',
        [string]$Platform = 'x64'
    )
    $cabName = if ($Platform -eq 'x86') { 'v32.cab' } else { 'v64.cab' }
    $base = $CDNBaseUrl.TrimEnd('/')
    $url = "$base/Office/Data/$cabName"
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmssfff'
    $tmpCab = Join-Path $env:TEMP "office_cdn_$stamp.cab"
    $tmpDir = Join-Path $env:TEMP "office_cdn_$stamp"
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $url -OutFile $tmpCab -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
        New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
        & expand.exe $tmpCab -F:VersionDescriptor.xml $tmpDir 2>&1 | Out-Null
        $xmlFile = Join-Path $tmpDir 'VersionDescriptor.xml'
        if (Test-Path -LiteralPath $xmlFile) {
            [xml]$xd = Get-Content -LiteralPath $xmlFile -Raw -Encoding UTF8
            $build = $xd.Version.Available.Build
            if ($build) { return [string]$build.Trim() }
        }
    } catch {}
    finally {
        if (Test-Path -LiteralPath $tmpCab) { Remove-Item -LiteralPath $tmpCab -Force -ErrorAction SilentlyContinue }
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
    return $null
}

function Invoke-UpdateOffice {
    Write-Header 'VERIFICAR E ATUALIZAR O OFFICE 2024'
    $info = Get-InstalledOfficeInfo
    if (-not $info -or -not $info.Version) {
        Write-Host ' Nenhum Office Click-to-Run detectado neste computador.' -ForegroundColor Yellow
        Pause-Console
        return
    }

    Write-Host (" Versão instalada   : {0} ({1}, {2})" -f $info.Version, $info.Platform, $info.Culture) -ForegroundColor Cyan
    Write-Host ' Consultando a CDN oficial da Microsoft e a Microsoft Learn...' -ForegroundColor DarkGray
    Write-Host ''

    $cdnBase = if ($info.CDNBaseUrl) { $info.CDNBaseUrl } else { 'http://officecdn.microsoft.com/pr/7983bac0-e531-40cf-be00-fd24fe66619c' }
    $cdnBuild = Get-CdnLatestOfficeVersion -CDNBaseUrl $cdnBase -Platform $info.Platform

    $versions = @(Get-KnownVersionHistory)
    $learnLatest = $versions | Where-Object { $_.Source -eq 'Microsoft Learn (online)' } | Select-Object -First 1

    if ($cdnBuild) {
        Write-Host (" Última na CDN      : {0} (mais recente liberada pelo atualizador do Office)" -f $cdnBuild) -ForegroundColor Green
    } else {
        Write-Host ' Última na CDN      : não foi possível consultar agora' -ForegroundColor DarkGray
    }

    if ($learnLatest) {
        Write-Host (" Última no site     : {0} ({1} - histórico oficial Microsoft Learn)" -f $learnLatest.Build, $learnLatest.Date) -ForegroundColor Cyan
    } else {
        Write-Host ' Última no site     : não foi possível consultar agora' -ForegroundColor DarkGray
    }

    $hasUpdate = $false
    $refBuild = if ($cdnBuild) { $cdnBuild } elseif ($learnLatest) { $learnLatest.Build } else { $null }
    $refSource = if ($cdnBuild) { 'CDN oficial da Microsoft' } else { 'Microsoft Learn' }

    if ($refBuild) {
        try {
            $curV = [version]$info.Version
            $refV = [version]$refBuild
            Write-Host ''
            if ($refV -gt $curV) {
                $hasUpdate = $true
                Write-Host (" [ATUALIZAÇÃO DISPONÍVEL] Nova versão na {0}: {1}" -f $refSource, $refBuild) -ForegroundColor Yellow
            } elseif ($curV -eq $refV) {
                Write-Host (" [OK] Seu Office está exatamente na versão mais recente da {0}!" -f $refSource) -ForegroundColor Green
                if ($cdnBuild -and $learnLatest -and ([version]$cdnBuild -gt [version]$learnLatest.Build)) {
                    Write-Host (" (Nota: a página Microsoft Learn ainda lista {0} porque é atualizada depois.)" -f $learnLatest.Build) -ForegroundColor DarkGray
                }
            } else {
                Write-Host (" [OK] Sua versão instalada ({0}) é mais recente que a listada na {1} ({2})." -f $info.Version, $refSource, $refBuild) -ForegroundColor Cyan
            }
        } catch {
            Write-Host ''
            Write-Host ' Não foi possível comparar numericamente as versões.' -ForegroundColor Yellow
        }
    } else {
        Write-Host ''
        Write-Host ' Sem conexão para comparar versões agora. Você pode forçar a checagem oficial abaixo.' -ForegroundColor Yellow
    }

    $c2rCandidates = @(
        (Join-Path $env:CommonProgramFiles 'Microsoft Shared\ClickToRun\OfficeC2RClient.exe'),
        (Join-Path ${env:CommonProgramFiles(x86)} 'Microsoft Shared\ClickToRun\OfficeC2RClient.exe')
    ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) }
    $c2rExe = $c2rCandidates | Select-Object -First 1

    if (-not $c2rExe) {
        Write-Host ''
        Write-Host ' ERRO: OfficeC2RClient.exe não encontrado neste sistema.' -ForegroundColor Red
        Pause-Console
        return
    }

    Write-Host ''
    $prompt = if ($hasUpdate) {
        ' Deseja atualizar o Office agora? (S/N | 0 voltar) [S]'
    } else {
        ' Forçar verificação pelo atualizador da Microsoft mesmo assim? (S/N | 0 voltar) [N]'
    }
    $ans = Read-Host $prompt
    $at = $ans.Trim()
    if ($at -eq '0') { return }
    $shouldRun = if ($hasUpdate) { -not ($at -match '^[nN]') } else { ($at -match '^[sS]') }
    if (-not $shouldRun) {
        return
    }

    Write-Host ''
    Write-Host ' Iniciando atualizador oficial do Office (OfficeC2RClient.exe)...' -ForegroundColor Cyan
    Write-Host ' A janela do Office exibirá o progresso da verificação/atualização.' -ForegroundColor DarkGray
    Write-Host ''
    $proc = Start-Process -FilePath $c2rExe -ArgumentList '/update user displaylevel=true forceappshutdown=false' -PassThru
    $proc.WaitForExit()

    $after = Get-InstalledOfficeInfo
    Write-Host ''
    if ($after -and $after.Version) {
        if ($after.Version -ne $info.Version) {
            Write-Host (" [OK] Office atualizado de {0} para {1}!" -f $info.Version, $after.Version) -ForegroundColor Green
        } else {
            Write-Host (" [OK] Verificação concluída. Versão atual: {0} (já está atualizado)." -f $after.Version) -ForegroundColor Green
        }
    } else {
        Write-Host ' Verificação finalizada.' -ForegroundColor Gray
    }
    Pause-Console
}

function Show-MaintenanceMenu {
    while ($true) {
        Write-Header 'MANUTENÇÃO, ATIVAÇÃO E FERRAMENTAS'

        Write-Host ' DIAGNÓSTICO, ATIVAÇÃO E ATUALIZAÇÃO' -ForegroundColor Yellow
        Write-Host '  [1] Verificar ativação e informações do Office (Registro + ospp.vbs)' -ForegroundColor Green
        Write-Host '  [2] Verificar e atualizar o Office 2024 (compara versão e atualiza)' -ForegroundColor Green
        Write-Host ''
        Write-Host ' LIMPEZA E REMOÇÃO' -ForegroundColor Yellow
        Write-Host '  [3] Limpeza de cache do Office 2024 (mostra tamanho liberado)' -ForegroundColor Cyan
        Write-Host '  [4] Limpeza de logs antigos do instalador (%TEMP%)' -ForegroundColor Cyan
        Write-Host '  [5] Excluir TODAS as sobras do Office (pós-desinstalação)' -ForegroundColor Red
        Write-Host ''
        Write-Host ' VERSÕES, LINKS E PASTAS' -ForegroundColor Yellow
        Write-Host '  [6] Histórico de Versões do Office 2024 (lista ao vivo / local)' -ForegroundColor Magenta
        Write-Host '  [7] Abrir site oficial para criar XML (config.office.com)' -ForegroundColor Blue
        Write-Host '  [8] Abrir pasta de instalação do Office (detecção automática)' -ForegroundColor Gray
        Write-Host '  [9] Baixar Office Deployment Tool oficial (setup.exe - Microsoft)' -ForegroundColor Blue
        Write-Host ''
        Write-Host '  [0] Voltar ao menu principal' -ForegroundColor DarkGray
        Write-Host ''

        $c = Read-Host ' Escolha uma opção'
        switch ($c.Trim()) {
            '1' { Invoke-CheckActivation }
            '2' { Invoke-UpdateOffice }
            '3' { Invoke-CleanCache }
            '4' { Invoke-CleanTempLogs }
            '5' { Invoke-CleanLeftovers }
            '6' { Show-VersionHistory | Out-Null }
            '7' { Start-Process 'https://config.office.com/deploymentsettings' }
            '8' {
                $instDir = Get-OfficeInstallDir
                if ($instDir -and (Test-Path -LiteralPath $instDir)) { Start-Process explorer.exe -ArgumentList "`"$instDir`"" }
                else { Write-Host ' Pasta ainda não existe (Office não instalado).' -ForegroundColor Yellow; Pause-Console }
            }
            '9' { Start-Process 'https://www.microsoft.com/download/details.aspx?id=49117' }
            '0' { return }
        }
    }
}

# ------------------------- Loop Principal -------------------------

while ($true) {
    $offlineSources = @(Get-OfflineSources)
    Write-Header 'MENU PRINCIPAL'

    Write-Host ' INSTALAÇÃO E DOWNLOAD' -ForegroundColor Yellow
    Write-Host '  [1] Instalar ONLINE  (baixa e instala direto da Microsoft)' -ForegroundColor Green
    Write-Host '  [2] Baixar OFFLINE   (cria pasta com progresso, barra % e ETA)' -ForegroundColor Cyan
    if ($offlineSources.Count -gt 0) {
        $srcLabel = if ($offlineSources.Count -eq 1) { '1 fonte pronta' } else { "$($offlineSources.Count) fontes prontas" }
        Write-Host ("  [3] Instalar OFFLINE ($srcLabel - sem baixar de novo)") -ForegroundColor Yellow
    } else {
        Write-Host '  [3] Instalar OFFLINE (nenhuma fonte baixada ainda)' -ForegroundColor DarkGray
    }
    Write-Host ''
    Write-Host ' ARQUIVOS XML' -ForegroundColor Yellow
    Write-Host '  [4] Usar um arquivo .xml pronto desta pasta' -ForegroundColor DarkCyan
    Write-Host '  [5] Gerar e salvar um configuration.xml personalizado' -ForegroundColor Blue
    Write-Host ''
    Write-Host ' REMOÇÃO E MANUTENÇÃO' -ForegroundColor Yellow
    Write-Host '  [6] Desinstalar Office 2024 (tudo ou apps específicos)' -ForegroundColor Red
    Write-Host '  [7] Manutenção, ativação (ospp.vbs), limpeza e links úteis' -ForegroundColor Magenta
    Write-Host ''
    Write-Host '  [0] Sair' -ForegroundColor DarkGray
    Write-Host ''

    $choice = Read-Host ' Escolha uma opção'
    switch ($choice.Trim()) {
        '1' { Invoke-OnlineInstall }
        '2' { Invoke-OfflineDownload }
        '3' { Invoke-OfflineInstall }
        '4' { Invoke-ExistingXml }
        '5' { Invoke-GenerateXmlOnly }
        '6' { Invoke-UninstallOffice }
        '7' { Show-MaintenanceMenu }
        '0' { exit 0 }
        default {
            if (-not [string]::IsNullOrWhiteSpace($choice)) {
                Write-Host " Opção inválida: '$choice'. Escolha um número de 0 a 7." -ForegroundColor Yellow
                Start-Sleep -Milliseconds 900
            }
        }
    }
}
