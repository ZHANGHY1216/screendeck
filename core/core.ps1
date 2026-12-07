# Screen Stocks 行情终端 —— 数据层 & 交易层
# 官方 Mod 接口：mods/export/*.json 读数据，mods/commands/<股票>/*.json 下单

$script:ModsRoot = Join-Path $env:USERPROFILE 'AppData\LocalLow\Conradical Games\Screen Stocks\mods'

function Get-ModsRoot { $script:ModsRoot }
function Get-MarketPath { Join-Path $script:ModsRoot 'export\market.json' }
function Get-HistoryPath { Join-Path $script:ModsRoot 'export\history.json' }
function Test-ModsReady { Test-Path (Get-MarketPath) }

function Read-JsonFile([string]$path) {
    if (-not (Test-Path $path)) { return $null }
    for ($i = 0; $i -lt 3; $i++) {
        try {
            $raw = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
            if (-not [string]::IsNullOrWhiteSpace($raw)) { return ($raw | ConvertFrom-Json) }
        } catch { }
        Start-Sleep -Milliseconds 25
    }
    return $null
}

function Read-Market { return Read-JsonFile (Get-MarketPath) }
function Read-History { return Read-JsonFile (Get-HistoryPath) }

# 历史文件 1MB，用 JavaScriptSerializer 解析（比 ConvertFrom-Json 快 3 倍），
# 并按"修改时间+大小"缓存，文件没变就直接返回上次结果
$script:HistCache = $null
$script:HistCacheKey = ''
$script:HistJs = $null
function Read-HistoryFast {
    $p = Get-HistoryPath
    if (-not (Test-Path $p)) { return $script:HistCache }
    $fi = Get-Item $p -ErrorAction SilentlyContinue
    if ($null -eq $fi) { return $script:HistCache }
    $key = ('{0}|{1}' -f $fi.LastWriteTimeUtc.Ticks, $fi.Length)
    if ($key -eq $script:HistCacheKey) { return $script:HistCache }
    try {
        if ($null -eq $script:HistJs) {
            Add-Type -AssemblyName System.Web.Extensions
            $script:HistJs = New-Object System.Web.Script.Serialization.JavaScriptSerializer
            $script:HistJs.MaxJsonLength = [int]::MaxValue
        }
        $raw = [System.IO.File]::ReadAllText($p, [System.Text.Encoding]::UTF8)
        $script:HistCache = $script:HistJs.DeserializeObject($raw)
        $script:HistCacheKey = $key
    } catch {
        return $script:HistCache
    }
    return $script:HistCache
}

function Get-CommandDir([string]$stock) { Join-Path $script:ModsRoot ('commands\' + $stock) }

# 写命令：action = buymax | buypercent | sellmax | sellpercent | shortmax | shortpercent | covermax | coverpercent | closemax | closepercent
function Send-TradeCommand([string]$stock, [string]$action, [int]$percent = 100) {
    $dir = Get-CommandDir $stock
    if (-not (Test-Path $dir)) { throw "该股票没有命令目录（未解锁？）: $stock" }
    $file = Join-Path $dir ($action + '.json')
    $obj = [ordered]@{ execute = $true }
    if ($action -like '*percent') { $obj.percent = $percent }
    $json = $obj | ConvertTo-Json -Compress
    [System.IO.File]::WriteAllText($file, $json, (New-Object System.Text.UTF8Encoding($false)))
    return (Get-Date)
}

# 等回执
function Wait-TradeResult([string]$stock, [string]$action, [int]$timeoutMs = 4000) {
    $id = "$stock/$action"
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $last = $null
    while ($sw.ElapsedMilliseconds -lt $timeoutMs) {
        Start-Sleep -Milliseconds 110
        $m = Read-Market
        if ($null -eq $m) { continue }
        foreach ($r in @($m.commandResults)) {
            if ($null -eq $r) { continue }
            if ($r.id -eq $id) {
                $last = $r
                if ($r.status -ne 'running' -and $r.status -ne 'pending' -and $r.status -ne 'queued') { return $r }
            }
        }
    }
    return $last
}

# 取账户
function Get-Player($market) {
    if ($null -eq $market) { return $null }
    $p = $market.player
    if ($null -eq $p) { return $null }

    # 注意：buyCooldownSeconds / shortCooldownSeconds 是"冷却总时长"（受升级影响），
    # 不是剩余时间。真正的剩余时间要用 nextXxxAtMs 和 serverTimeMs 相减。
    $srv = [long]$market.serverTimeMs
    if ($srv -le 0) { $srv = [DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds() }
    $buyRemain = ([double]([long]$p.nextBuyAtMs - $srv)) / 1000.0
    $shortRemain = ([double]([long]$p.nextShortAtMs - $srv)) / 1000.0
    if ($buyRemain -lt 0) { $buyRemain = 0 }
    if ($shortRemain -lt 0) { $shortRemain = 0 }

    return [pscustomobject]@{
        Cash        = [double]$p.cash
        NetWorth    = [double]$p.netWorth
        Level       = [int]$p.level
        BuyCd       = $buyRemain            # 剩余秒
        ShortCd     = $shortRemain          # 剩余秒
        BuyCdLen    = [double]$p.buyCooldownSeconds    # 总时长（参考）
        ShortCdLen  = [double]$p.shortCooldownSeconds
        NextBuyAt   = [long]$p.nextBuyAtMs
        NextShortAt = [long]$p.nextShortAtMs
        Positions   = @($p.positions)
    }
}

# 取某只股票的持仓
function Get-PositionOf($player, [string]$stock) {
    if ($null -eq $player) { return $null }
    $hit = @($player.Positions | Where-Object { $_.stockId -eq $stock }) | Select-Object -First 1
    if ($null -eq $hit) { return $null }
    $shares = [double]$hit.sharesOwned
    $short = [double]$hit.sharesShorted
    if ($shares -le 0.0000001 -and $short -le 0.0000001) { return $null }
    return [pscustomobject]@{
        Stock    = $stock
        Shares   = $shares
        AvgPrice = [double]$hit.averageBuyPrice
        Short    = $short
        AvgShort = [double]$hit.averageShortPrice
    }
}
