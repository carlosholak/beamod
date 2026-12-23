<#
.SYNOPSIS
  Edits money or skill levels in RLS Career Overhaul saves (BeamNG.drive mod)
  and restores the backups it makes.

.DESCRIPTION
  Edits career\playerAttributes.json in every autosave of the chosen profile, with an
  automatic backup.

  When loading a save, RLS checks the balance against the history:
    balance = min(money.value, gains.all + losses.all, sum of attributeLog.json)
  So changing money.value is not enough: the difference is recorded as a transaction in
  attributeLog.json and added to gains.all/losses.all, keeping the three consistent.

  Skill levels are not saved: RLS derives them from XP. The script writes the minimum
  XP of the requested level. There are 11 skills, with 50 levels each.

  Searched location:
    %LOCALAPPDATA%\BeamNG\BeamNG.drive\current\settings\cloud\overhaul\saves\<profile>

  Open it with one of the .bat files; each one sets the interface language.
#>
[CmdletBinding()]
param(
    [ValidateSet('en', 'pt-BR', 'es')]
    [string]$Idioma = 'en'
)

$ErrorActionPreference = 'Stop'
$inv = [System.Globalization.CultureInfo]::InvariantCulture
$utf8 = New-Object System.Text.UTF8Encoding($false)

# Textos da interface em cada idioma
$textos = @{
    'en' = @{
        cultura        = 'en-US'
        logistica      = 'logistics'
        nivelDe        = '{0}: level {1}/{2}'
        perfilLinha    = '{0,2}) {1,-20} balance: $ {2}  ({3} autosaves)'
        semSaves       = 'No RLS Career Overhaul saves found. Folder searched: {0}'
        aberto1        = 'BeamNG is running. Close the game (or at least return to the main menu without loading the career),'
        aberto2        = 'or the next autosave will overwrite the change.'
        pergunta       = 'What do you want to do?'
        menuDinheiro   = 'Change money'
        menuNivel      = 'Change skill level'
        opcao          = 'Option'
        opcaoInvalida  = 'Invalid option.'
        numeroPerfil   = 'Profile number'
        nivelDesejado  = 'Desired level (1 to {0})'
        nivelInvalido  = 'Invalid level: use 1 to {0}.'
        modoDinheiro   = '1) Add money  2) Set exact balance'
        valor          = 'Amount'
        valorInvalido  = 'Invalid amount.'
        campoAusente   = '  {0}: {1} not found, skipped.'
        mudouNivel     = '  {0}: {1} level {2}  ->  {3}'
        nadaAlterar    = '  {0}: nothing to change.'
        historico      = 'Injected money'
        pronto         = 'Done: {0} autosave(s) of profile ''{1}'' changed.'
        backup         = 'Backup saved. To undo, choose Restore backup in the menu.'
        offroad        = 'off-road'
        velocidade     = 'speed'
        mayhem         = 'mayhem'
        circuito       = 'circuit racing'
        emergencia     = 'emergency'
        passageiros    = 'passenger'
        operador       = 'operator'
        resgate        = 'recovery'
        apostas        = 'gambling'
        resistencia    = 'stamina'
        menuRestaurar  = 'Restore backup'
        numeroHab      = 'Skill number'
        semBackup      = 'This profile has no backups.'
        numeroBackup   = 'Backup number'
        avisoRestaurar = 'Money, XP and reputation will go back to what they were in this backup. Vehicles and parts do not change.'
        confirmar      = 'Type 1 to restore'
        cancelado      = 'Canceled.'
        restaurado     = '  {0}: restored'
    }
    'pt-BR' = @{
        cultura        = 'pt-BR'
        logistica      = 'logística'
        nivelDe        = '{0}: nível {1}/{2}'
        perfilLinha    = '{0,2}) {1,-20} saldo: $ {2}  ({3} autosaves)'
        semSaves       = 'Nenhum save do RLS Career Overhaul encontrado. Pasta procurada: {0}'
        aberto1        = 'O BeamNG está aberto. Feche o jogo (ou ao menos volte ao menu principal sem carregar a carreira),'
        aberto2        = 'senão o próximo autosave sobrescreve a alteração.'
        pergunta       = 'O que você quer fazer?'
        menuDinheiro   = 'Alterar dinheiro'
        menuNivel      = 'Alterar nível de habilidade'
        opcao          = 'Opção'
        opcaoInvalida  = 'Opção inválida.'
        numeroPerfil   = 'Número do perfil'
        nivelDesejado  = 'Nível desejado (1 a {0})'
        nivelInvalido  = 'Nível inválido: use de 1 a {0}.'
        modoDinheiro   = '1) Adicionar dinheiro  2) Definir saldo exato'
        valor          = 'Valor'
        valorInvalido  = 'Valor inválido.'
        campoAusente   = '  {0}: {1} não encontrado no save, ignorado.'
        mudouNivel     = '  {0}: {1} nível {2}  ->  {3}'
        nadaAlterar    = '  {0}: nada a alterar.'
        historico      = 'Dinheiro injetado'
        pronto         = 'Pronto: {0} autosave(s) do perfil ''{1}'' alterados.'
        backup         = 'Backup salvo. Para desfazer, escolha Restaurar backup no menu.'
        offroad        = 'off-road'
        velocidade     = 'velocidade'
        mayhem         = 'caos (mayhem)'
        circuito       = 'corrida em circuito'
        emergencia     = 'emergência'
        passageiros    = 'passageiros'
        operador       = 'operador'
        resgate        = 'resgate'
        apostas        = 'apostas'
        resistencia    = 'resistência (stamina)'
        menuRestaurar  = 'Restaurar backup'
        numeroHab      = 'Número da habilidade'
        semBackup      = 'Este perfil não tem backups.'
        numeroBackup   = 'Número do backup'
        avisoRestaurar = 'Dinheiro, XP e reputação voltam ao que eram nesse backup. Veículos e peças não mudam.'
        confirmar      = 'Digite 1 para restaurar'
        cancelado      = 'Cancelado.'
        restaurado     = '  {0}: restaurado'
    }
    'es' = @{
        cultura        = 'es-ES'
        logistica      = 'logística'
        nivelDe        = '{0}: nivel {1}/{2}'
        perfilLinha    = '{0,2}) {1,-20} saldo: $ {2}  ({3} autosaves)'
        semSaves       = 'No se encontraron partidas de RLS Career Overhaul. Carpeta buscada: {0}'
        aberto1        = 'BeamNG está abierto. Cierra el juego (o al menos vuelve al menú principal sin cargar la carrera),'
        aberto2        = 'o el próximo autosave sobrescribirá el cambio.'
        pergunta       = '¿Qué quieres hacer?'
        menuDinheiro   = 'Cambiar dinero'
        menuNivel      = 'Cambiar nivel de habilidad'
        opcao          = 'Opción'
        opcaoInvalida  = 'Opción no válida.'
        numeroPerfil   = 'Número del perfil'
        nivelDesejado  = 'Nivel deseado (1 a {0})'
        nivelInvalido  = 'Nivel no válido: usa de 1 a {0}.'
        modoDinheiro   = '1) Agregar dinero  2) Establecer saldo exacto'
        valor          = 'Cantidad'
        valorInvalido  = 'Cantidad no válida.'
        campoAusente   = '  {0}: {1} no se encontró en la partida, se omite.'
        mudouNivel     = '  {0}: {1} nivel {2}  ->  {3}'
        nadaAlterar    = '  {0}: nada que cambiar.'
        historico      = 'Dinero inyectado'
        pronto         = 'Listo: {0} autosave(s) del perfil ''{1}'' modificados.'
        backup         = 'Copia de seguridad guardada. Para deshacer, elige Restaurar copia de seguridad en el menú.'
        offroad        = 'todoterreno'
        velocidade     = 'velocidad'
        mayhem         = 'caos (mayhem)'
        circuito       = 'carreras en circuito'
        emergencia     = 'emergencias'
        passageiros    = 'pasajeros'
        operador       = 'operador'
        resgate        = 'rescate'
        apostas        = 'apuestas'
        resistencia    = 'resistencia (stamina)'
        menuRestaurar  = 'Restaurar copia de seguridad'
        numeroHab      = 'Número de la habilidad'
        semBackup      = 'Este perfil no tiene copias de seguridad.'
        numeroBackup   = 'Número de la copia'
        avisoRestaurar = 'El dinero, el XP y la reputación vuelven a como estaban en esa copia. Los vehículos y las piezas no cambian.'
        confirmar      = 'Escribe 1 para restaurar'
        cancelado      = 'Cancelado.'
        restaurado     = '  {0}: restaurado'
    }
}
$t = $textos[$Idioma]

# XP mínimo de cada nível, copiado dos info.json de gameplay\overhaul\domains (RLS)
# shortcut: tabela fixa (RLS 2.9.0), atualizar se o mod mudar os níveis
$xpNiveis = 0, 200, 500, 900, 1400, 1900, 2600, 3400, 4300, 5300,
    6500, 7900, 9400, 11000, 13000, 15000, 17500, 20000, 23000, 26000, 29000, 33000, 37000, 41000, 46000,
    51000, 56000, 62000, 68000, 74000, 81000, 88000, 96000, 104000, 113000, 122000, 131000, 141000, 151000, 162000,
    174000, 186000, 198000, 211000, 225000, 239000, 254000, 269000, 285000, 301000
$habilidades = @(
    @{ Nome = $t.logistica   ; Chave = 'logistics-delivery'         }
    @{ Nome = $t.offroad     ; Chave = 'careerSkills-offroad'       }
    @{ Nome = $t.velocidade  ; Chave = 'careerSkills-speed'         }
    @{ Nome = $t.mayhem      ; Chave = 'careerSkills-mayhem'        }
    @{ Nome = $t.circuito    ; Chave = 'careerSkills-circuitRacing' }
    @{ Nome = $t.emergencia  ; Chave = 'careerSkills-emergency'     }
    @{ Nome = $t.passageiros ; Chave = 'careerSkills-passenger'     }
    @{ Nome = $t.operador    ; Chave = 'careerSkills-operator'      }
    @{ Nome = $t.resgate     ; Chave = 'careerSkills-recovery'      }
    @{ Nome = $t.apostas     ; Chave = 'careerSkills-gambling'      }
    @{ Nome = $t.resistencia ; Chave = 'stamina'                    }
)

$raiz = Join-Path $env:LOCALAPPDATA 'BeamNG\BeamNG.drive\current\settings\cloud\overhaul\saves'

# Devolve cada perfil encontrado: nome, pasta e autosaves
function Get-CareerProfiles {
    if (-not (Test-Path $raiz)) { return }
    foreach ($p in Get-ChildItem $raiz -Directory) {
        $saves = Get-ChildItem $p.FullName -Directory -Filter 'autosave*' |
            Where-Object { Test-Path (Join-Path $_.FullName 'career\playerAttributes.json') }
        if (-not $saves) { continue }
        [pscustomobject]@{ Nome = $p.Name; Pasta = $p.FullName; Autosaves = @($saves) }
    }
}

# Localiza o objeto "<nome>": { ... } inteiro respeitando chaves aninhadas (gains/losses)
# e strings. Retorna @{Start; Length; Obj} ou $null; o resto do arquivo fica intacto.
function Find-Attribute([string]$text, [string]$name) {
    $m = [regex]::Match($text, '"' + [regex]::Escape($name) + '"\s*:\s*(\{)')
    if (-not $m.Success) { return $null }
    $start = $m.Groups[1].Index
    $i = $start + 1
    $depth = 1
    while ($i -lt $text.Length -and $depth -gt 0) {
        $c = $text[$i]
        if ($c -eq '"') {
            $i++
            while ($i -lt $text.Length -and $text[$i] -ne '"') {
                if ($text[$i] -eq '\') { $i++ }
                $i++
            }
        } elseif ($c -eq '{') { $depth++ } elseif ($c -eq '}') { $depth-- }
        $i++
    }
    if ($depth -ne 0) { return $null }
    $len = $i - $start
    return @{ Start = $start; Length = $len; Obj = ($text.Substring($start, $len) | ConvertFrom-Json) }
}

function Get-Prop($obj, [string]$name) {
    if ($obj -and $obj.PSObject.Properties[$name]) { return $obj.$name }
    return $null
}

function Set-Prop($obj, [string]$name, $value) {
    if ($obj.PSObject.Properties[$name]) { $obj.$name = $value }
    else { $obj | Add-Member -NotePropertyName $name -NotePropertyValue $value }
}

# Soma as transações de dinheiro de attributeLog.json, como o jogo faz ao carregar.
function Read-Ledger([string]$file) {
    $l = @{ Exists = $false; Valid = $false; Sum = 0.0; Gains = 0.0; Losses = 0.0 }
    if (-not (Test-Path $file)) { return $l }
    $l.Exists = $true
    $raw = [System.IO.File]::ReadAllText($file, $utf8)
    # Parênteses extras: no PowerShell 5.1 ConvertFrom-Json devolve o array como um item só
    $entries = @(($raw | ConvertFrom-Json))
    $l.Valid = $entries.Count -gt 0
    foreach ($e in $entries) {
        $amount = Get-Prop (Get-Prop $e 'attributeChange') 'money'
        if ($null -eq $amount) { continue }
        $a = [double]$amount
        $l.Sum += $a
        if ($a -gt 0) { $l.Gains += $a } else { $l.Losses += $a }
    }
    return $l
}

# Saldo que o jogo vai mostrar de fato após carregar (mesma regra do playerAttributes.lua).
function Get-EffectiveMoney($money, $ledger) {
    $value = [double](Get-Prop $money 'value')
    $gAll = Get-Prop (Get-Prop $money 'gains') 'all'
    $lAll = Get-Prop (Get-Prop $money 'losses') 'all'
    $complete = $ledger.Valid -and $null -ne $gAll -and $null -ne $lAll -and
        [math]::Abs($ledger.Gains - [double]$gAll) -lt 0.01 -and
        [math]::Abs($ledger.Losses - [double]$lAll) -lt 0.01
    if ($complete) {
        return [math]::Min($value, [math]::Min([double]$gAll + [double]$lAll, $ledger.Sum))
    }
    return $value
}

function Get-SaveMoney($saveDir) {
    $career = Join-Path $saveDir 'career'
    $money = Find-Attribute ([System.IO.File]::ReadAllText((Join-Path $career 'playerAttributes.json'), $utf8)) 'money'
    if (-not $money) { return $null }
    return Get-EffectiveMoney $money.Obj (Read-Ledger (Join-Path $career 'attributeLog.json'))
}

# Nível correspondente ao XP (mesma regra do branches.lua: o último limite atingido).
function Get-Level([double]$value) { @($xpNiveis | Where-Object { $value -ge $_ }).Count }

function Format-Level($saveDir, $h) {
    $a = Find-Attribute ([System.IO.File]::ReadAllText((Join-Path $saveDir 'career\playerAttributes.json'), $utf8)) $h.Chave
    $nivelAtual = if ($a) { Get-Level $a.Obj.value } else { '?' }
    $t.nivelDe -f $h.Nome, $nivelAtual, $xpNiveis.Count
}

function Format-Money([double]$v) { $v.ToString('N2', [System.Globalization.CultureInfo]$t.cultura) }

function Get-LatestAutosave($prof) {
    $prof.Autosaves | Sort-Object {
        $info = Join-Path $_.FullName 'info.json'
        if (Test-Path $info) {
            $d = [regex]::Match((Get-Content $info -Raw), '"date"\s*:\s*"([^"]+)"').Groups[1].Value
            if ($d) { return $d }
        }
        $_.LastWriteTimeUtc.ToString('o')
    } -Descending | Select-Object -First 1
}

# Lê a escolha de uma lista numerada; encerra se for inválida
function Read-Index([string]$pergunta, [int]$total) {
    $idx = 0
    if (-not [int]::TryParse((Read-Host $pergunta), [ref]$idx) -or $idx -lt 1 -or $idx -gt $total) {
        Write-Host $t.opcaoInvalida -ForegroundColor Red; exit 1
    }
    return $idx - 1
}

function Copy-SaveToBackup($save, [string]$dest) {
    New-Item -ItemType Directory -Force $dest | Out-Null
    foreach ($n in 'playerAttributes.json', 'attributeLog.json') {
        $f = Join-Path $save.FullName "career\$n"
        if (Test-Path $f) { Copy-Item $f $dest }
    }
}

function Show-Profiles($profiles) {
    $n = 0
    foreach ($p in $profiles) {
        $n++
        $latest = Get-LatestAutosave $p
        $money = Get-SaveMoney $latest.FullName
        $saldo = if ($null -ne $money) { Format-Money $money } else { '?' }
        $t.perfilLinha -f $n, $p.Nome, $saldo, $p.Autosaves.Count
        '    {0}' -f (Format-Level $latest.FullName $habilidades[0])
    }
}

# ---------------------------------------------------------------------------

$profiles = @(Get-CareerProfiles)
if (-not $profiles) {
    Write-Host ($t.semSaves -f $raiz) -ForegroundColor Red
    exit 1
}

$running = Get-Process -ErrorAction SilentlyContinue | Where-Object Name -like 'BeamNG*'
if ($running) {
    Write-Host $t.aberto1 -ForegroundColor Yellow
    Write-Host $t.aberto2 -ForegroundColor Yellow
    exit 1
}

# Tela inicial
Write-Host ''
Write-Host '=== BeaMod ===' -ForegroundColor Cyan
Write-Host $t.pergunta
Write-Host "  1) $($t.menuDinheiro)"
Write-Host "  2) $($t.menuNivel)"
Write-Host "  3) $($t.menuRestaurar)"
$acao = (Read-Host $t.opcao).Trim()
if ($acao -notin '1', '2', '3') { Write-Host $t.opcaoInvalida -ForegroundColor Red; exit 1 }
Write-Host ''

# Escolha do perfil
Show-Profiles $profiles
$alvo = $profiles[(Read-Index $t.numeroPerfil $profiles.Count)]

# Repete se a pasta já existir: dois backups no mesmo segundo se sobrescreveriam
do {
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $backupDir = Join-Path $alvo.Pasta "_backup_beamod\$stamp"
    $repetido = Test-Path $backupDir
    if ($repetido) { Start-Sleep -Milliseconds 200 }
} while ($repetido)

if ($acao -eq '3') {
    # _backup_dinheiro: backups da versão antiga do script, mesmo formato
    $backups = @('_backup_beamod', '_backup_dinheiro' | ForEach-Object { Join-Path $alvo.Pasta $_ } | Where-Object { Test-Path $_ } |
        ForEach-Object { Get-ChildItem $_ -Directory } | Where-Object Name -match '^\d{8}-\d{6}$' | Sort-Object Name -Descending)
    if (-not $backups) { Write-Host $t.semBackup -ForegroundColor Yellow; exit 1 }
    for ($i = 0; $i -lt $backups.Count; $i++) {
        $data = [datetime]::ParseExact($backups[$i].Name, 'yyyyMMdd-HHmmss', $inv)
        '{0,2}) {1}' -f ($i + 1), $data.ToString('G', [System.Globalization.CultureInfo]$t.cultura)
    }
    $origem = $backups[(Read-Index $t.numeroBackup $backups.Count)]
    Write-Host $t.avisoRestaurar -ForegroundColor Yellow
    if ((Read-Host $t.confirmar).Trim() -ne '1') { Write-Host $t.cancelado; exit 0 }
    foreach ($save in $alvo.Autosaves) {
        $de = Join-Path $origem.FullName $save.Name
        if (-not (Test-Path (Join-Path $de 'playerAttributes.json'))) { continue }
        Copy-SaveToBackup $save (Join-Path $backupDir $save.Name)   # permite desfazer a restauração
        Copy-Item (Join-Path $de '*.json') (Join-Path $save.FullName 'career') -Force
        Write-Host ($t.restaurado -f $save.Name)
    }
    if (Test-Path $backupDir) { Write-Host $t.backup }
    exit 0
}

# Escolha do valor
$modo = $null; $quantia = 0
if ($acao -eq '2') {
    $modo = 'nivel'
    $latest = Get-LatestAutosave $alvo
    for ($i = 0; $i -lt $habilidades.Count; $i++) { '{0,2}) {1}' -f ($i + 1), (Format-Level $latest.FullName $habilidades[$i]) }
    $h = $habilidades[(Read-Index $t.numeroHab $habilidades.Count)]
    $max = $xpNiveis.Count
    $nivel = 0
    [void][int]::TryParse((Read-Host ($t.nivelDesejado -f $max)), [ref]$nivel)
    if ($nivel -lt 1 -or $nivel -gt $max) {
        Write-Host ($t.nivelInvalido -f $max) -ForegroundColor Red; exit 1
    }
}
else {
    $op = Read-Host $t.modoDinheiro
    $modo = if ($op -eq '2') { 'definir' } else { 'adicionar' }
    $txt = (Read-Host $t.valor) -replace '[\s\$R]', ''
    # Aceita 1.000.000,50 / 1,000,000.50 / 1.000.000 / 1000000
    if ($txt -match ',\d{1,2}$' -or $txt -match '^-?\d{1,3}(\.\d{3})+$') { $txt = $txt -replace '\.', '' -replace ',', '.' } else { $txt = $txt -replace ',', '' }
    if (-not [double]::TryParse($txt, [System.Globalization.NumberStyles]::Float, $inv, [ref]$quantia)) {
        Write-Host $t.valorInvalido -ForegroundColor Red; exit 1
    }
}

# Backup + escrita em todos os autosaves do perfil
$alterados = 0
foreach ($save in $alvo.Autosaves) {
    $file = Join-Path $save.FullName 'career\playerAttributes.json'
    $logFile = Join-Path $save.FullName 'career\attributeLog.json'
    $text = [System.IO.File]::ReadAllText($file, $utf8)
    $dest = Join-Path $backupDir $save.Name

    if ($modo -eq 'nivel') {
        $attr = Find-Attribute $text $h.Chave
        if (-not $attr) { Write-Host ($t.campoAusente -f $save.Name, $h.Nome) -ForegroundColor Yellow; continue }
        $a = $attr.Obj
        $antes = Get-Level $a.value
        # Já está no nível: preserva o progresso
        if ($antes -eq $nivel) { Write-Host ($t.nadaAlterar -f $save.Name); continue }
        $xp = $xpNiveis[$nivel - 1]
        $delta = $xp - [double]$a.value
        $grupo = if ($delta -gt 0) { 'gains' } else { 'losses' }
        if ($null -eq (Get-Prop $a $grupo)) { Set-Prop $a $grupo ([pscustomobject]@{}) }
        Set-Prop $a.$grupo 'all' ([double](Get-Prop $a.$grupo 'all') + $delta)
        $a.value = $xp
        $text = $text.Remove($attr.Start, $attr.Length).Insert($attr.Start, ($a | ConvertTo-Json -Compress -Depth 5))
        Copy-SaveToBackup $save $dest
        [System.IO.File]::WriteAllText($file, $text, $utf8)
        Write-Host ($t.mudouNivel -f $save.Name, $h.Nome, $antes, $nivel)
        $alterados++
        continue
    }

    $money = Find-Attribute $text 'money'
    if (-not $money) { Write-Host ($t.campoAusente -f $save.Name, 'money') -ForegroundColor Yellow; continue }

    $ledger = Read-Ledger $logFile
    $atual = Get-EffectiveMoney $money.Obj $ledger
    $novo = [math]::Round($(if ($modo -eq 'definir') { $quantia } else { $atual + $quantia }), 2)
    $delta = [math]::Round($novo - $atual, 2)

    Copy-SaveToBackup $save $dest

    # Mantém gains/losses coerentes com o histórico; o valor salvo passa a ser o saldo real
    $m = $money.Obj
    foreach ($k in 'gains', 'losses') { if ($null -eq (Get-Prop $m $k)) { Set-Prop $m $k ([pscustomobject]@{}) } }
    if ($delta -gt 0) {
        Set-Prop $m.gains 'all' ([double](Get-Prop $m.gains 'all') + $delta)
        Set-Prop $m.gains 'startingFunds' ([double](Get-Prop $m.gains 'startingFunds') + $delta)
    } elseif ($delta -lt 0) {
        Set-Prop $m.losses 'all' ([double](Get-Prop $m.losses 'all') + $delta)
    }
    Set-Prop $m 'value' $novo
    $text = $text.Remove($money.Start, $money.Length).Insert($money.Start, ($m | ConvertTo-Json -Compress -Depth 5))

    if ($delta -ne 0 -and $ledger.Exists) {
        $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        $entry = [ordered]@{
            attributeChange = @{ money = $delta }
            time            = $now
            finance         = [ordered]@{ isWork = $false; version = 1; vehicleRelated = $false; timestamp = $now
                                          categoryName = 'Starting funds'; category = 'starting_funds'; categoryAccent = '#248a3d' }
            reason          = [ordered]@{ tags = @{ startingFunds = 1 }; finance = @{ category = 'starting_funds' }; label = $t.historico }
        } | ConvertTo-Json -Compress -Depth 5
        $log = [System.IO.File]::ReadAllText($logFile, $utf8).TrimEnd()
        $log = if ($log -match '^\[\s*\]$' -or $log -eq '{}' -or $log -eq '') { "[$entry]" }
               else { $log.Substring(0, $log.Length - 1) + ",$entry]" }
        [System.IO.File]::WriteAllText($logFile, $log, $utf8)
    }
    [System.IO.File]::WriteAllText($file, $text, $utf8)

    Write-Host ('  {0}: $ {1}  ->  $ {2}' -f $save.Name, (Format-Money $atual), (Format-Money $novo))
    $alterados++
}

Write-Host ''
Write-Host ($t.pronto -f $alterados, $alvo.Nome) -ForegroundColor Green
if ($alterados) { Write-Host $t.backup }
