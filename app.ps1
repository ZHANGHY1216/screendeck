# Screen Stocks · 行情终端
# 界面层：行情列表 / K线 / 持仓 / 下单 / 自动交易 / 日志

param([switch]$AutoStart)

trap {
    $_ | Out-String | Add-Content -Path (Join-Path $PSScriptRoot 'terminal-error.log') -Encoding UTF8
    exit 1
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml

$ErrorActionPreference = 'Stop'
$script:Root = $PSScriptRoot
. (Join-Path $script:Root 'core\core.ps1')

Add-Type -AssemblyName PresentationCore, WindowsBase
Add-Type -ReferencedAssemblies PresentationCore, WindowsBase, System.Xaml @"
using System;
using System.ComponentModel;
using System.Windows.Media;
public class MRow : INotifyPropertyChanged {
    public event PropertyChangedEventHandler PropertyChanged;
    void R(string n) { var h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(n)); }
    string _code = "", _price = "", _chg = "", _pos = "";
    string _label = "", _name = "";
    Brush _chgB, _codeB;
    bool _vis = true;
    public string Code { get { return _code; } set { if (_code != value) { _code = value; R("Code"); } } }
    public string Label { get { return _label; } set { if (_label != value) { _label = value; R("Label"); } } }
    public string Name2 { get { return _name; } set { if (_name != value) { _name = value; R("Name2"); } } }
    public string PriceText { get { return _price; } set { if (_price != value) { _price = value; R("PriceText"); } } }
    public string ChgText { get { return _chg; } set { if (_chg != value) { _chg = value; R("ChgText"); } } }
    public string PosText { get { return _pos; } set { if (_pos != value) { _pos = value; R("PosText"); } } }
    public Brush ChgBrush { get { return _chgB; } set { if (_chgB != value) { _chgB = value; R("ChgBrush"); } } }
    public Brush CodeBrush { get { return _codeB; } set { if (_codeB != value) { _codeB = value; R("CodeBrush"); } } }
    public bool Visible { get { return _vis; } set { if (_vis != value) { _vis = value; R("Visible"); } } }
}
"@
# ---------------- 状态 ----------------
$script:SelCode = '$QUIK'
$script:FilterText = ''
$script:LastActionAt = [DateTime]::MinValue
$script:LastHistory = $null
$script:LastHistoryAt = [DateTime]::MinValue
$script:RowMap = @{}
$script:RowList = New-Object System.Collections.ArrayList
$script:MarketBound = $false
$bLocked = $null

# ---------------- 加载界面 ----------------
$xamlPath = Join-Path $script:Root 'ui\main.xaml'
$xml = [xml](Get-Content $xamlPath -Raw -Encoding UTF8)
$reader = New-Object System.Xml.XmlNodeReader $xml
$win = [Windows.Markup.XamlReader]::Load($reader)

$names = @(
    'lblNetWorth','lblCash','lblLevel','lblBuyCd','lblShortCd','lblConn','dotConn','lblClock','btnPanel',
    'txtFilter','dgMarket','lblMarketCount','lblMarketFoot',
    'lblSizeHint','pgTabTrade','pgTabAsset','pgTabAll','pgTabLog','pageTrade','pageAsset','pageAll','pageAuto','pageTrades','pageLog','pgTabTrades','dgTrades','lblTrCount','lblTrToday','lblTrPnl','lblTrAmt','lblTrWin','lblTrWinSub','lblTrHint','btnTrClear','pgTabAuto','chkPulse','lblPulseState','txtPulseWin','txtPulseDrop','txtPulseConfirm','txtPulseTarget','txtLoQ','txtHiQ','txtAddCode','btnAddSym','btnDelSym','dgAuto','lblPulseCount',
    'lblInfoLast','lblInfoChg','lblInfoHigh','lblInfoLow','lblInfoAvail','lblInfoPos','lblInfoDiv','lblInfoPnl','lstEvents','lblAssetNet','lblAssetNetChg','lblAssetCash','lblAssetPos','lblAssetPosCnt','lblAssetPnl','lblAssetPnlPct','lblEquityInfo','cvsEquity','dgPos2','lblAllFoot','dgAll','rtbLog2',
    'dgPos','lblPosCount','lblPosSummary',
    'lblOrdStock','lblSizeHint','rb10','rb25','rb50','rbMax','lblOrdPrice','btnBuy','btnSell','btnClose','lblOrdResult',
    'chkAuto','txtAutoBuy','txtAutoSell','txtAutoStop','lblAutoStatus',
    'dgTradesHome','lblHomeTrades','lblEffParams','lblStatus','hdr','rootGrid','btnFuse','btnWinMin','btnWinClose','btnSettings','setPanel','sldScale','lblScale','btnS100','btnS115','btnS130','btnSetClose','cvsTicker','tickTxt'
)
$ui = @{}
foreach ($n in $names) {
    $ctrl = $win.FindName($n)
    if ($null -eq $ctrl) { throw "缺少界面元素: $n" }
    $ui[$n] = $ctrl
}

function Brush([string]$hex) { return (New-Object System.Windows.Media.BrushConverter).ConvertFromString($hex) }
$bText = Brush '#d7dee8'
$bUp = Brush '#2ecc71'
$bDown = Brush '#e74c3c'
$bMuted = Brush '#7a8699'
$bAmber = Brush '#f0a93b'
$bLocked = Brush '#4d5766'

# ---------------- 桌面布局（默认吸附） ----------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class WinPos {
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
}
"@ -ErrorAction SilentlyContinue

function Get-GameHwnd {
    $p = Get-Process -Name 'Screen Stocks' -ErrorAction SilentlyContinue |
         Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
    if ($null -eq $p) { return [IntPtr]::Zero }
    return $p.MainWindowHandle
}

function Get-DpiScale {
    $d = [System.Windows.Media.VisualTreeHelper]::GetDpi($win)
    if ($d.DpiScaleX -gt 0) { return $d.DpiScaleX }
    return 1.0
}

# 把窗口摆到精确的像素矩形（DIP 换算 + 同步回读校正）
function Set-WindowPixels($w, [double]$px, [double]$py, [double]$pw, [double]$ph) {
    $s = Get-DpiScale
    $w.WindowState = 'Normal'
    $w.Left = $px / $s
    $w.Top = $py / $s
    $w.Width = $pw / $s
    $w.Height = $ph / $s
    $w.UpdateLayout()
    $h = (New-Object System.Windows.Interop.WindowInteropHelper($w)).Handle
    for ($k = 0; $k -lt 2; $k++) {
        $r = New-Object WinPos+RECT
        [void][WinPos]::GetWindowRect($h, [ref]$r)
        $dx = $px - $r.Left
        $dy = $py - $r.Top
        $dw = $pw - ($r.Right - $r.Left)
        $dh = $ph - ($r.Bottom - $r.Top)
        if ($dx -eq 0 -and $dy -eq 0 -and $dw -eq 0 -and $dh -eq 0) { break }
        $w.Left = $w.Left + $dx / $s
        $w.Top = $w.Top + $dy / $s
        $w.Width = $w.Width + $dw / $s
        $w.Height = $w.Height + $dh / $s
        $w.UpdateLayout()
    }
}

# 按桌面结构吸附：终端 = 右上半屏(1720x792)，游戏 = 右下角(600x600)
function Snap-Layout {
    $scr = [System.Windows.Forms.Screen]::PrimaryScreen
    $wa = $scr.WorkingArea
    $s = Get-DpiScale

    $script:WinHwnd = (New-Object System.Windows.Interop.WindowInteropHelper($win)).Handle
    $halfX = [int]($scr.Bounds.Width / 2)

    # 游戏：右下角 600x600
    $gh = Get-GameHwnd
    if ($gh -ne [IntPtr]::Zero) {
        $gx = $scr.Bounds.Width - 600
        $gy = $wa.Bottom - 600
        [void][WinPos]::SetWindowPos($gh, [IntPtr]::Zero, $gx, $gy, 600, 600, 0x0014)
        Write-Log ('已吸附游戏窗口：{0},{1} 600x600' -f $gx, $gy) 'info'
    } else {
        Write-Log '未找到游戏窗口（先启动游戏再点「吸附布局」）' 'warn'
    }

    # 终端：右上区域
    $tw = $scr.Bounds.Width - $halfX
    $th = $wa.Bottom - 600
    $script:WantPx = $halfX; $script:WantPy = 0; $script:WantPw = $tw; $script:WantPh = $th
    Set-WindowPixels $win $halfX 0 $tw $th
    Write-Log ('终端吸附：{0},0 {1}x{2}' -f $halfX, $tw, $th) 'info'
}
# 按钮两行结构：上=动作，下=快捷键/冷却倒计时
function New-BtnContent([string]$title, [string]$price, [string]$sub) {
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.HorizontalAlignment = 'Center'
    $t1 = New-Object System.Windows.Controls.TextBlock
    $t1.Text = $title; $t1.FontSize = 14; $t1.FontWeight = 'Bold'
    $t1.HorizontalAlignment = 'Center'; $t1.Foreground = (Brush '#ffffff'); $t1.Opacity = 0.9
    $t2 = New-Object System.Windows.Controls.TextBlock
    $t2.Text = $price; $t2.FontSize = 20; $t2.FontWeight = 'Bold'; $t2.FontFamily = 'Consolas'
    $t2.HorizontalAlignment = 'Center'; $t2.Foreground = (Brush '#ffffff')
    $t2.Margin = New-Object System.Windows.Thickness 0,1,0,1
    $t3 = New-Object System.Windows.Controls.TextBlock
    $t3.Text = $sub; $t3.FontSize = 11.5; $t3.HorizontalAlignment = 'Center'
    $t3.Foreground = (Brush '#d9e6da'); $t3.Opacity = 0.9
    $sp.Children.Add($t1) | Out-Null
    $sp.Children.Add($t2) | Out-Null
    $sp.Children.Add($t3) | Out-Null
    return @{ Panel = $sp; Price = $t2; Sub = $t3 }
}
$script:btnBuyTxt = New-BtnContent '买入' '--' '8 · 就绪'
$ui['btnBuy'].Content = $script:btnBuyTxt.Panel
$script:btnSellTxt = New-BtnContent '卖出' '--' '2 · 就绪'
$ui['btnSell'].Content = $script:btnSellTxt.Panel
$script:btnCloseTxt = New-BtnContent '平仓' '--' '0 · 无冷却'
$ui['btnClose'].Content = $script:btnCloseTxt.Panel
$script:btnCloseTxt.Price.Visibility = 'Collapsed'

$script:LogAll = New-Object System.Collections.Generic.List[object]

function Append-LogLine($rtb, [string]$msg, [string]$kind) {
    $color = switch ($kind) {
        'buy' { $bUp }
        'sell' { $bDown }
        'warn' { $bAmber }
        'error' { $bDown }
        'trade' { Brush '#c58bff' }
        default { Brush '#b9b9c2' }
    }
    $para = New-Object System.Windows.Documents.Paragraph
    $para.Margin = New-Object System.Windows.Thickness 0
    $run = New-Object System.Windows.Documents.Run(('[{0:HH:mm:ss}] {1}' -f (Get-Date), $msg))
    $run.Foreground = $color
    $para.Inlines.Add($run) | Out-Null
    $doc = $rtb.Document
    $doc.Blocks.Add($para) | Out-Null
    while ($doc.Blocks.Count -gt 500) { $doc.Blocks.Remove($doc.Blocks.FirstBlock) }
    $rtb.ScrollToEnd()
}

function Write-Log([string]$msg, [string]$kind = 'info') {
    $script:LogAll.Add(@{ t = (Get-Date); m = $msg; k = $kind })
    if ($script:LogAll.Count -gt 800) { $script:LogAll.RemoveAt(0) }
    Append-LogLine $ui['rtbLog2'] $msg $kind
}
function Fmt([double]$v, [int]$d = 2) { return $v.ToString('N' + $d) }

# ---------------- 行情刷新 ----------------
# 行情索引缓存：每条 history 只建一次索引（不再每只股票扫描+复制 900 点）
$script:HistIdx = @{}
$script:HistKey = ''

function Get-HistoryFor([string]$code, $hist) {
    if ($null -eq $hist) { return $null }
    $k = [string]$hist['writtenAtMs']
    if ($k -ne $script:HistKey) {
        $script:HistIdx = @{}
        foreach ($s in $hist['stocks']) { $script:HistIdx[$s['stockId']] = $s['samples'] }
        $script:HistKey = $k
    }
    if ($script:HistIdx.ContainsKey($code)) { return $script:HistIdx[$code] }
    return $null
}

function Update-Market($market, $hist) {
    $now = Get-Date
    $player = Get-Player $market
    if ($null -ne $player) {
        $ui['lblNetWorth'].Text = '$' + (Fmt $player.NetWorth 0)
        $ui['lblCash'].Text = '$' + (Fmt $player.Cash 0)
        $ui['lblLevel'].Text = [string]$player.Level
        $ui['lblBuyCd'].Text = if ($player.BuyCd -gt 0.5) { [string][Math]::Ceiling($player.BuyCd) + 's' } else { '就绪' }
        $ui['lblShortCd'].Text = if ($player.ShortCd -gt 0.5) { [string][Math]::Ceiling($player.ShortCd) + 's' } else { '就绪' }
        $ui['lblBuyCd'].Foreground = if ($player.BuyCd -gt 0.5) { $bMuted } else { $bUp }
        $ui['lblShortCd'].Foreground = if ($player.ShortCd -gt 0.5) { $bMuted } else { $bUp }
    }

    # 行情表：行对象复用，原地更新属性（不重建 ItemsSource）
    $unlockedCount = 0
    $shown = 0
    foreach ($s in $market.stocks) {
        $code = [string]$s.stockId
        if ($s.unlocked) { $unlockedCount++ }

        if (-not $script:RowMap.ContainsKey($code)) {
            $r0 = New-Object MRow
            $r0.Code = $code
            $script:RowMap[$code] = $r0
            [void]$script:RowList.Add($r0)
        }
        $r = $script:RowMap[$code]
        $nm = [string]$s.name
        $r.Name2 = $nm
        $r.Label = if ($nm -and $nm -ne $code) { $nm } else { $code }

        $samples = Get-HistoryFor $code $hist
        $ref = if ($null -ne $samples -and $samples.Count -gt 0) { [double]$samples[0]['price'] } else { [double]$s.price }
        $chg = if ($ref -gt 0) { ([double]$s.price / $ref - 1) * 100 } else { 0 }
        $pos = Get-PositionOf $player $code
        $posText = ''
        if ($null -ne $pos) {
            if ($pos.Shares -gt 0) { $posText = '{0:N0}' -f $pos.Shares }
            elseif ($pos.Short -gt 0) { $posText = '-{0:N0}' -f $pos.Short }
        }
        $r.PriceText = (Fmt ([double]$s.price) 2)
        $r.ChgText = ('{0:+0.00;-0.00;0.00}%' -f $chg)
        $r.PosText = $posText
        $r.ChgBrush = if ($chg -gt 0.0001) { $bUp } elseif ($chg -lt -0.0001) { $bDown } else { $bText }
        $r.CodeBrush = if ($s.unlocked) { $bText } else { $bLocked }

        $ft = [string]$script:FilterText
        $match = (-not $ft) -or ($code -like ('*' + $ft + '*')) -or ($nm -like ('*' + $ft + '*'))
        $r.Visible = $match
        if ($match) { $shown++ }
    }

    if (-not $script:MarketBound) {
        $script:MarketBound = $true
        $script:rebuilding = $true
        $ui['dgMarket'].ItemsSource = $script:RowList
        if ($script:RowMap.ContainsKey($script:SelCode)) { $ui['dgMarket'].SelectedItem = $script:RowMap[$script:SelCode] }
        $script:rebuilding = $false
    }
    $ui['lblMarketCount'].Text = ('已解锁 {0}/{1}' -f $unlockedCount, $market.stocks.Count)
    $ui['lblMarketFoot'].Text = ('共 {0} 只 · 显示 {1} 只 · 数据 {2:HH:mm:ss}' -f $market.stocks.Count, $shown, $now)

    # 持仓表
    $posRows = New-Object System.Collections.ArrayList
    if ($null -ne $player) {
        foreach ($p in $player.Positions) {
            $sh = [double]$p.sharesOwned; $ash = [double]$p.sharesShorted
            if ($sh -le 0.0000001 -and $ash -le 0.0000001) { continue }
            $st = $market.stocks | Where-Object { $_.stockId -eq $p.stockId } | Select-Object -First 1
            $px = if ($st) { [double]$st.price } else { 0 }
            if ($sh -gt 0) {
                $pnl = if ([double]$p.averageBuyPrice -gt 0) { ($px / [double]$p.averageBuyPrice - 1) * 100 } else { 0 }
                [void]$posRows.Add([pscustomobject]@{
                    Code = $p.stockId; Label = $(if ($st -and $st.name -ne $p.stockId) { [string]$st.name } else { [string]$p.stockId }); Side = '多头'; Shares = ('{0:N0}' -f $sh)
                    Avg = (Fmt ([double]$p.averageBuyPrice) 2); Price = (Fmt $px 2)
                    Value = (Fmt ($sh * $px) 0)
                    Pnl = ('{0:+0.00;-0.00;0.00}%' -f $pnl)
                    PnlBrush = if ($pnl -ge 0) { $bUp } else { $bDown }
                })
            }
            if ($ash -gt 0) {
                $pnl = if ([double]$p.averageShortPrice -gt 0) { ([double]$p.averageShortPrice / $px - 1) * 100 } else { 0 }
                [void]$posRows.Add([pscustomobject]@{
                    Code = $p.stockId; Label = $(if ($st -and $st.name -ne $p.stockId) { [string]$st.name } else { [string]$p.stockId }); Side = '空头'; Shares = ('{0:N0}' -f $ash)
                    Avg = (Fmt ([double]$p.averageShortPrice) 2); Price = (Fmt $px 2)
                    Value = (Fmt ($ash * $px) 0)
                    Pnl = ('{0:+0.00;-0.00;0.00}%' -f $pnl)
                    PnlBrush = if ($pnl -ge 0) { $bUp } else { $bDown }
                })
            }
        }
    }
    $script:SyncSel = $true
    $ui['dgPos'].ItemsSource = $posRows
    $ui['dgPos2'].ItemsSource = $posRows
    $script:SyncSel = $false
    $hitRow = $posRows | Where-Object { $_.Code -eq $script:SelCode } | Select-Object -First 1
    if ($null -ne $hitRow) { $ui['dgPos'].SelectedItem = $hitRow; $ui['dgPos2'].SelectedItem = $hitRow }
    $ui['lblPosCount'].Text = ('{0} 笔' -f $posRows.Count)

    # 下单板行情摘要（可买/持仓/浮盈）
    $selPos = Get-PositionOf $player $script:SelCode
    $pxNow = if ($script:CurPrice -gt 0) { [double]$script:CurPrice } else { 0 }
    $cashNow = if ($null -ne $player) { [double]$player.Cash } else { 0 }
    $ui['lblInfoAvail'].Text = if ($pxNow -gt 0) { (Fmt ([Math]::Floor($cashNow / $pxNow)) 0) } else { '--' }
    if ($null -ne $selPos -and $selPos.Shares -gt 0) {
        $ui['lblInfoPos'].Text = ('多 ' + (Fmt $selPos.Shares 0))
        $pnlS = if ($selPos.AvgPrice -gt 0) { ($pxNow / $selPos.AvgPrice - 1) * 100 } else { 0 }
        $ui['lblInfoPnl'].Text = ('{0:+0.00;-0.00;0.00}%' -f $pnlS)
        $ui['lblInfoPnl'].Foreground = if ($pnlS -ge 0) { $bUp } else { $bDown }
    } elseif ($null -ne $selPos -and $selPos.Short -gt 0) {
        $ui['lblInfoPos'].Text = ('空 ' + (Fmt $selPos.Short 0))
        $pnlS = if ($pxNow -gt 0) { ($selPos.AvgShort / $pxNow - 1) * 100 } else { 0 }
        $ui['lblInfoPnl'].Text = ('{0:+0.00;-0.00;0.00}%' -f $pnlS)
        $ui['lblInfoPnl'].Foreground = if ($pnlS -ge 0) { $bUp } else { $bDown }
    } else {
        $ui['lblInfoPos'].Text = '空仓'
        $ui['lblInfoPnl'].Text = '--'
        $ui['lblInfoPnl'].Foreground = $bMuted
    }

    # 持仓汇总
    $posCost = 0.0; $posPnl = 0.0
    if ($null -ne $player) {
        foreach ($p in $player.Positions) {
            $sh = [double]$p.sharesOwned; $ash = [double]$p.sharesShorted
            $st2 = $market.stocks | Where-Object { $_.stockId -eq $p.stockId } | Select-Object -First 1
            $px2 = if ($st2) { [double]$st2.price } else { 0 }
            if ($sh -gt 0) {
                $posCost += $sh * [double]$p.averageBuyPrice
                $posPnl += $sh * ($px2 - [double]$p.averageBuyPrice)
            }
            if ($ash -gt 0) {
                $posCost += $ash * [double]$p.averageShortPrice
                $posPnl += $ash * ([double]$p.averageShortPrice - $px2)
            }
        }
    }
    if ($posCost -gt 0.01) {
        $pct = $posPnl / $posCost * 100.0
        $ui['lblPosSummary'].Text = ('浮盈 {0}{1:N0} ({2:+0.0;-0.0}%)' -f $(if ($posPnl -ge 0) { '+' } else { '-' }), [Math]::Abs($posPnl), $pct)
        $ui['lblPosSummary'].Foreground = if ($posPnl -ge 0) { $bUp } else { $bDown }
    } else {
        $ui['lblPosSummary'].Text = '空仓'
        $ui['lblPosSummary'].Foreground = $bMuted
    }

    # 资讯（只在内容变化时刷新）
    $news = @($market.marketNews)
    if ($news.Count -gt 0) {
        $sig = ($news | ForEach-Object { "$($_.createdAtMs)-$($_.stockId)" }) -join '|'
        if ($sig -ne $script:NewsSig) {
            $script:NewsSig = $sig
            $newsItems = @()
            foreach ($n in $news) {
                $kind = if ($n.kind -eq 'high') { '新高' } elseif ($n.kind -eq 'low') { '新低' } else { $n.kind }
                $t = [DateTimeOffset]::FromUnixTimeMilliseconds([long]$n.createdAtMs).ToLocalTime()
                $newsItems += ('{0:HH:mm} {1} {2} ${3}' -f $t, $n.stockId, $kind, [math]::Round([double]$n.price, 2))
            }
            $items = @()
            foreach ($n in @($news)) {
                $kd = if ($n.kind -eq 'high') { '新高' } elseif ($n.kind -eq 'low') { '新低' } else { [string]$n.kind }
                $items += @{ id = [string]$n.id; t = [DateTimeOffset]::FromUnixTimeMilliseconds([long]$n.createdAtMs).ToLocalTime(); code = [string]$n.stockId; kind = $kd; price = [double]$n.price }
            }
            $newest = $items[$items.Count - 1]
            if ($newest.id -ne $script:TickerLastId) {
                $script:TickerLastId = [string]$newest.id
                $script:TickerItem = $newest
                Set-TickerItems @($newest)
            }
        }
    }

    # 选中股票头部
    $sel = $market.stocks | Where-Object { $_.stockId -eq $script:SelCode } | Select-Object -First 1
    if ($null -ne $sel) {
        $samples = Get-HistoryFor $sel.stockId $hist
        $ref = if ($null -ne $samples -and $samples.Count -gt 0) { [double]$samples[0]['price'] } else { [double]$sel.price }
        $chg = if ($ref -gt 0) { ([double]$sel.price / $ref - 1) * 100 } else { 0 }

        # 单次遍历取高低（不再用 Measure-Object 管道）
        $hi = [double]$sel.price; $lo = [double]$sel.price
        if ($null -ne $samples -and $samples.Count -gt 0) {
            $hi = [double]$samples[0]['price']; $lo = $hi
            for ($k = 0; $k -lt $samples.Count; $k++) {
                $pp = [double]$samples[$k]['price']
                if ($pp -gt $hi) { $hi = $pp }
                if ($pp -lt $lo) { $lo = $pp }
            }
        }
        $ui['lblOrdStock'].Text = [string]$sel.stockId
        $selName = [string]$sel.name
        $ui['lblOrdStock'].Text = if ($selName -and $selName -ne $sel.stockId) { ($selName + '  ·  ' + $sel.stockId) } else { [string]$sel.stockId }
        $ui['lblOrdPrice'].Text = (Fmt ([double]$sel.price) 2)
        $ui['lblInfoLast'].Text = (Fmt ([double]$sel.price) 2)
        $ui['lblInfoChg'].Text = ('{0:+0.00;-0.00;0.00}%' -f $chg)
        $ui['lblInfoChg'].Foreground = if ($chg -ge 0) { $bUp } else { $bDown }
        $ui['lblInfoHigh'].Text = (Fmt $hi 2)
        $ui['lblInfoLow'].Text = (Fmt $lo 2)
        $ui['lblInfoDiv'].Text = ('{0:N2}%' -f ([double]$sel.dividendRate * 100))
        $script:CurPrice = [double]$sel.price
    }

    $ui['lblClock'].Text = (Get-Date -Format 'HH:mm:ss')
    # 资讯过期就清空（3 分钟没有新资讯则不显示）
    if (-not $script:TickerRunning -and $null -ne $script:TickerItem) {
        if (([DateTimeOffset]::Now - $script:TickerItem.t).TotalSeconds -gt 180) {
            $ui['tickTxt'].Inlines.Clear()
            $script:TickerItem = $null
        }
    }

    # 下单按钮显示实时价（放在最后，避免慢一拍）
    if ($script:CurPrice -gt 0) {
        $pxTxt = (Fmt $script:CurPrice 2)
        $script:btnBuyTxt.Price.Text = $pxTxt
        $script:btnSellTxt.Price.Text = $pxTxt
        $script:btnCloseTxt.Price.Text = $pxTxt
    }
}

# ---------------- K 线绘制（状态封装，主窗/副窗共用） ----------------
function Get-NiceCeil([double]$v) {
    if ($v -le 0) { return 1.0 }
    $mag = [Math]::Pow(10, [Math]::Floor([Math]::Log10($v)))
    $norm = $v / $mag
    foreach ($s in @(1.0, 1.25, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0)) {
        if ($norm -le ($s + 0.000001)) { return $s * $mag }
    }
    return 10.0 * $mag
}

function New-ChartState {
    return @{ Built = $false; GridL = @(); GridT = @(); Wick = @(); Body = @(); Dash = $null; Tag = $null; TagTxt = $null; YCeil = 0.0; LastSig = '' }
}

function Ensure-ChartShapes($cvs, $st) {
    if ($st.Built) { return }
    $cvs.Children.Clear()
    $st.GridL = @()
    $st.GridT = @()
    for ($g = 0; $g -le 4; $g++) {
        $ln = New-Object System.Windows.Shapes.Line
        $ln.StrokeThickness = 1
        [void]$cvs.Children.Add($ln)
        $st.GridL += $ln
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.FontFamily = 'Consolas'; $tb.FontSize = 10; $tb.Foreground = $bMuted
        [void]$cvs.Children.Add($tb)
        $st.GridT += $tb
    }
    $st.Wick = @()
    $st.Body = @()
    for ($i = 0; $i -lt 200; $i++) {
        $w1 = New-Object System.Windows.Shapes.Line
        $w1.StrokeThickness = 1; $w1.Visibility = 'Collapsed'
        [void]$cvs.Children.Add($w1)
        $st.Wick += $w1
        $r1 = New-Object System.Windows.Shapes.Rectangle
        $r1.Visibility = 'Collapsed'
        [void]$cvs.Children.Add($r1)
        $st.Body += $r1
    }
    $st.Dash = New-Object System.Windows.Shapes.Line
    $st.Dash.Stroke = $bAmber; $st.Dash.StrokeThickness = 1
    $da = New-Object System.Windows.Media.DoubleCollection
    $da.Add(4) | Out-Null
    $da.Add(3) | Out-Null
    $st.Dash.StrokeDashArray = $da
    $st.Dash.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.Dash)

    $st.Tag = New-Object System.Windows.Shapes.Rectangle
    $st.Tag.Fill = $bAmber; $st.Tag.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.Tag)
    $st.TagTxt = New-Object System.Windows.Controls.TextBlock
    $st.TagTxt.FontFamily = 'Consolas'; $st.TagTxt.FontSize = 10
    $st.TagTxt.FontWeight = 'Bold'; $st.TagTxt.Foreground = (Brush '#101418')
    $st.TagTxt.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.TagTxt)

    $st.Built = $true
}

# 返回 @{ Cnt; YMax; Last }
function Draw-Candles($cvs, $st, $samples, [int]$bucketSec, [double]$livePrice = 0) {
    if ($null -eq $samples -or $samples.Count -lt 2) { return $null }
    $w = $cvs.ActualWidth; $h = $cvs.ActualHeight
    if ($w -lt 80 -or $h -lt 60) { return $null }
    Ensure-ChartShapes $cvs $st

    # 按绝对时间戳分桶：桶边界钉在时钟上，新采样只影响最后一根
    $bucketMs = [long][Math]::Max(1, $bucketSec) * 1000
    $n = $samples.Count
    $lastMs = [long]$samples[$n - 1]['timeMs']
    $bFirst = [long][Math]::Floor([double]$samples[0]['timeMs'] / $bucketMs)
    $bLast = [long][Math]::Floor([double]$lastMs / $bucketMs)
    $avail = [int]($bLast - $bFirst + 1)
    $want = if ($script:VisBars -gt 0) { [Math]::Min([int]$script:VisBars, $avail) } else { $avail }
    if ($want -lt 10) { $want = [Math]::Min(10, $avail) }
    if ($want -gt 200) { $want = 200 }
    $cutMs = ($bLast - $want + 1) * $bucketMs

    $os = New-Object 'double[]' 200
    $cs = New-Object 'double[]' 200
    $hs = New-Object 'double[]' 200
    $ls = New-Object 'double[]' 200
    $tms = New-Object 'long[]' 200
    $cnt = 0
    $gHi = 0.0
    $i = 0
    while ($i -lt $n -and [long]$samples[$i]['timeMs'] -lt $cutMs) { $i++ }
    while ($i -lt $n -and $cnt -lt 200) {
        $b = [long][Math]::Floor([double]$samples[$i]['timeMs'] / $bucketMs)
        $j = $i
        $o = [double]$samples[$j]['price']
        $hi = $o; $lo = $o; $c = $o
        while ($j -lt $n -and [long][Math]::Floor([double]$samples[$j]['timeMs'] / $bucketMs) -eq $b) {
            $p = [double]$samples[$j]['price']
            if ($p -gt $hi) { $hi = $p }
            if ($p -lt $lo) { $lo = $p }
            $c = $p
            $j++
        }
        $tms[$cnt] = $b * $bucketMs
        $os[$cnt] = $o; $cs[$cnt] = $c; $hs[$cnt] = $hi; $ls[$cnt] = $lo
        if ($hi -gt $gHi) { $gHi = $hi }
        $cnt++
        $i = $j
    }
    if ($cnt -lt 2) { return $null }

    if ($livePrice -gt 0) {
        $cs[$cnt - 1] = $livePrice
        if ($livePrice -gt $hs[$cnt - 1]) { $hs[$cnt - 1] = $livePrice }
        if ($livePrice -lt $ls[$cnt - 1]) { $ls[$cnt - 1] = $livePrice }
        if ($hs[$cnt - 1] -gt $gHi) { $gHi = $hs[$cnt - 1] }
    }

    # 0 轴 + 整数台阶 + 滞回
    # 布林带若开启，上轨也要纳入纵轴范围
    if ($script:PInd -eq 'BOLL' -and $cnt -ge 20) {
        for ($bi = 19; $bi -lt $cnt; $bi++) {
            $sumB = 0.0
            for ($bj = 0; $bj -lt 20; $bj++) { $sumB += $cs[$bi - $bj] }
            $meanB = $sumB / 20.0
            $varB = 0.0
            for ($bj = 0; $bj -lt 20; $bj++) { $dB = $cs[$bi - $bj] - $meanB; $varB += $dB * $dB }
            $upB = $meanB + 2.0 * [Math]::Sqrt($varB / 20.0)
            if ($upB -gt $gHi) { $gHi = $upB }
        }
    }
    $need = [Math]::Max(1.0, $gHi * 1.02)
    if ($st.YCeil -le 0) { $st.YCeil = Get-NiceCeil $need }
    elseif ($need -gt $st.YCeil) { $st.YCeil = Get-NiceCeil $need }
    elseif ($need -lt ($st.YCeil / 3.0)) { $st.YCeil = Get-NiceCeil $need }

    $padL = 54; $padR = 74; $padT = 12; $padB = 16
    $plotW = $w - $padL - $padR
    $plotH = $h - $padT - $padB
    if ($plotW -lt 30 -or $plotH -lt 30) { return $null }
    $yMax = [double]$st.YCeil
    $scale = $plotH / $yMax
    $xStep = $plotW / [Math]::Max(1, $cnt)

    for ($gi = 0; $gi -le 4; $gi++) {
        $yy = $padT + $plotH * $gi / 4
        $ln = $st.GridL[$gi]
        $ln.X1 = $padL; $ln.X2 = $w - $padR; $ln.Y1 = $yy; $ln.Y2 = $yy
        $ln.Stroke = if ($gi -eq 4) { Brush '#2c3644' } else { Brush '#18202c' }
        $tb = $st.GridT[$gi]
        $tb.Text = ('{0:N2}' -f ($yMax - $yMax * $gi / 4))
        [System.Windows.Controls.Canvas]::SetLeft($tb, 2)
        [System.Windows.Controls.Canvas]::SetTop($tb, $yy - 7)
    }

    for ($ci = 0; $ci -lt 200; $ci++) {
        if ($ci -lt $cnt) {
            $x = $padL + ($ci + 0.5) * $xStep
            $col = if ($cs[$ci] -ge $os[$ci]) { $bUp } else { $bDown }
            $w1 = $st.Wick[$ci]
            $w1.Visibility = 'Visible'; $w1.Stroke = $col
            $w1.X1 = $x; $w1.X2 = $x
            $w1.Y1 = $padT + ($yMax - $hs[$ci]) * $scale
            $w1.Y2 = $padT + ($yMax - $ls[$ci]) * $scale
            $r1 = $st.Body[$ci]
            $r1.Visibility = 'Visible'; $r1.Fill = $col; $r1.Stroke = $col
            $bodyW = [Math]::Max(1.5, $xStep * 0.62)
            $r1.Width = $bodyW
            $r1.Height = [Math]::Max(1.2, [Math]::Abs($cs[$ci] - $os[$ci]) * $scale)
            [System.Windows.Controls.Canvas]::SetLeft($r1, $x - $bodyW / 2)
            [System.Windows.Controls.Canvas]::SetTop($r1, $padT + ($yMax - [Math]::Max($os[$ci], $cs[$ci])) * $scale)
        } else {
            if ($st.Wick[$ci].Visibility -ne 'Collapsed') { $st.Wick[$ci].Visibility = 'Collapsed' }
            if ($st.Body[$ci].Visibility -ne 'Collapsed') { $st.Body[$ci].Visibility = 'Collapsed' }
        }
    }

    $last = $cs[$cnt - 1]
    $ly = $padT + ($yMax - $last) * $scale
    $st.Dash.Visibility = 'Visible'
    $st.Dash.X1 = $padL; $st.Dash.X2 = $w - $padR
    $st.Dash.Y1 = $ly; $st.Dash.Y2 = $ly

    $tagTop = [Math]::Max(0, [Math]::Min($h - 16, $ly - 8))
    $st.Tag.Visibility = 'Visible'
    $st.Tag.Width = 64; $st.Tag.Height = 16
    [System.Windows.Controls.Canvas]::SetLeft($st.Tag, $w - $padR + 3)
    [System.Windows.Controls.Canvas]::SetTop($st.Tag, $tagTop)
    $st.TagTxt.Visibility = 'Visible'
    $st.TagTxt.Text = ('{0:N2}' -f $last)
    [System.Windows.Controls.Canvas]::SetLeft($st.TagTxt, $w - $padR + 7)
    [System.Windows.Controls.Canvas]::SetTop($st.TagTxt, $tagTop)

    $cl = New-Object 'double[]' $cnt
    for ($q = 0; $q -lt $cnt; $q++) { $cl[$q] = $cs[$q] }
    $osA = New-Object 'double[]' $cnt; $hsA = New-Object 'double[]' $cnt; $lsA = New-Object 'double[]' $cnt; $tmsA = New-Object 'long[]' $cnt
    for ($q = 0; $q -lt $cnt; $q++) { $osA[$q] = $os[$q]; $hsA[$q] = $hs[$q]; $lsA[$q] = $ls[$q]; $tmsA[$q] = $tms[$q] }
    return @{ Cnt = $cnt; YMax = $yMax; Last = $last; Closes = $cl; Os = $osA; Hs = $hsA; Ls = $lsA; Tms = $tmsA; PadL = $padL; Avail = $avail; PadT = $padT; PadR = $padR; PlotW = $plotW; PlotH = $plotH; XStep = $xStep; Scale = $scale }
}

# 迷你走势线
function Draw-Spark($cvs, $poly, $samples, $color) {
    if ($null -eq $samples -or $samples.Count -lt 2) { return }
    $w = $cvs.ActualWidth; $h = $cvs.ActualHeight
    if ($w -lt 20 -or $h -lt 12) { return }
    $take = [Math]::Min(120, $samples.Count)
    $start = $samples.Count - $take
    $minP = [double]$samples[$start]['price']; $maxP = $minP
    for ($k = $start; $k -lt $samples.Count; $k++) {
        $p = [double]$samples[$k]['price']
        if ($p -gt $maxP) { $maxP = $p }
        if ($p -lt $minP) { $minP = $p }
    }
    $rng = $maxP - $minP
    if ($rng -le 0) { $rng = 0.0001 }
    $pad = 4
    $pts = New-Object System.Windows.Media.PointCollection
    for ($k = 0; $k -lt $take; $k++) {
        $x = $k / [double]($take - 1) * $w
        $y = $pad + ($maxP - [double]$samples[$start + $k]['price']) / $rng * ($h - $pad * 2)
        $pts.Add([System.Windows.Point]::new($x, $y))
    }
    $poly.Points = $pts
    $poly.Stroke = $color
}


# ---------------- 交易 ----------------
function Get-SizeSel {
    if ($ui['rb10'].IsChecked) { return '10' }
    if ($ui['rb50'].IsChecked) { return '50' }
    if ($ui['rbMax'].IsChecked) { return 'max' }
    return '25'
}

function Get-SizePercent {
    if ($ui['rbMax'].IsChecked) { return @{ mode = 'max'; pct = 100 } }
    if ($ui['rb50'].IsChecked) { return @{ mode = 'percent'; pct = 50 } }
    if ($ui['rb25'].IsChecked) { return @{ mode = 'percent'; pct = 25 } }
    return @{ mode = 'percent'; pct = 10 }
}

function Invoke-Order([string]$side, [string]$src = 'button') {
    $code = $script:SelCode
    $sz = Get-SizePercent
    $action = switch ($side) {
        'buy' { if ($sz.mode -eq 'max') { 'buymax' } else { 'buypercent' } }
        'sell' { if ($sz.mode -eq 'max') { 'shortmax' } else { 'shortpercent' } }
        'close' { 'closemax' }
    }
    try {
        $r = Invoke-TradeCore $code $action $src
        if ($null -eq $r) {
            $ui['lblOrdResult'].Text = ('{0} {1} → 无回执（超时）' -f $side, $code)
            $ui['lblOrdResult'].Foreground = $bAmber
            Write-Log ('{0} {1} {2} → 超时无回执 [{3}]' -f $side, $code, $action, $src) 'warn'
        } else {
            $ok = ($r.status -eq 'done')
            $ui['lblOrdResult'].Text = ('{0} {1} · {2} → {3} {4}' -f $side, $code, $action, $r.status, $r.reason)
            $ui['lblOrdResult'].Foreground = if ($ok) { $bUp } else { $bDown }
            $amtTxt = if ($sz.mode -eq 'max') { 'MAX' } else { ('{0}%' -f $sz.pct) }
            Write-Log ('{0} {1} {2} → {3} {4} [{5}]' -f $side, $code, $amtTxt, $r.status, $r.reason, $src) $(if ($ok) { 'trade' } else { 'error' })
            Add-Detail ('{0} {1} {2} → {3} {4}' -f $side, $code, $amtTxt, $r.status, $r.reason)
        }
    } catch {
        $ui['lblOrdResult'].Text = $_.Exception.Message
        $ui['lblOrdResult'].Foreground = $bDown
        Write-Log ('下单失败: ' + $_.Exception.Message) 'error'
    }
}

# ---------------- 自动交易 ----------------
function Run-AutoTrade {
    if (-not $ui['chkAuto'].IsChecked) {
        $ui['lblAutoStatus'].Text = '未启用'
        return
    }
    $code = $script:SelCode
    $buyP = 0.0; $sellP = 0.0; $stopP = 0.0
    if (-not [double]::TryParse($ui['txtAutoBuy'].Text, [ref]$buyP)) { $ui['lblAutoStatus'].Text = '买入价无效'; return }
    if (-not [double]::TryParse($ui['txtAutoSell'].Text, [ref]$sellP)) { $ui['lblAutoStatus'].Text = '卖出价无效'; return }
    [void][double]::TryParse($ui['txtAutoStop'].Text, [ref]$stopP)

    $m = Read-Market
    if ($null -eq $m) { $ui['lblAutoStatus'].Text = '行情不可用'; return }
    $player = Get-Player $m
    $st = $m.stocks | Where-Object { $_.stockId -eq $code } | Select-Object -First 1
    if ($null -eq $st -or $null -eq $player) { $ui['lblAutoStatus'].Text = '标的不存在'; return }
    $px = [double]$st.price
    $pos = Get-PositionOf $player $code
    $holding = ($null -ne $pos -and $pos.Shares -gt 0)
    $since = ((Get-Date) - $script:LastActionAt).TotalSeconds

    $ui['lblAutoStatus'].Text = ('{0} · 现价 {1:N2} · {2} · 买入冷却 {3:N0}s' -f $code, $px, $(if ($holding) { '持仓' } else { '空仓' }), $player.BuyCd)

    if ($holding) {
        $reason = $null
        if ($px -ge $sellP) { $reason = "到达卖出价 $sellP" }
        elseif ($stopP -gt 0 -and $px -le $stopP) { $reason = "跌破止损价 $stopP" }
        if ($reason -and $since -ge 3) {
            try {
        $r = Invoke-TradeCore $code 'sellmax' 'auto'
                if ($r -and $r.status -eq 'done') {
                    $script:LastActionAt = Get-Date
                    Write-Log ("[自动] 卖出 $code @ {0:N2} — {1}" -f $px, $reason) 'sell'
                } else {
                    Write-Log ("[自动] 卖出失败: " + $(if ($r) { $r.status } else { '超时' })) 'error'
                    $script:LastActionAt = Get-Date
                }
            } catch { Write-Log ('[自动] 卖出异常: ' + $_.Exception.Message) 'error' }
        }
    } else {
        if ($px -le $buyP -and $player.BuyCd -le 0.5 -and $since -ge 3) {
            try {
        $r = Invoke-TradeCore $code 'buymax' 'auto'
                if ($r -and $r.status -eq 'done') {
                    $script:LastActionAt = Get-Date
                    Write-Log ("[自动] 买入 $code @ {0:N2} — 触及买入价 {1:N2}" -f $px, $buyP) 'buy'
                } else {
                    Write-Log ("[自动] 买入失败: " + $(if ($r) { $r.status } else { '超时' })) 'error'
                    $script:LastActionAt = Get-Date
                }
            } catch { Write-Log ('[自动] 买入异常: ' + $_.Exception.Message) 'error' }
        }
    }
}

# ---------------- 副窗：K线 + 技术指标 ----------------
$script:stBig = $null
$script:Wall = @()
$script:DetailLines = New-Object System.Collections.Generic.List[string]
$script:PanelShown = $false
$script:PTf = 15
$script:PInd = 'MACD'
$script:SizeSel = '25'

$pxamlPath = Join-Path $script:Root 'ui\panel.xaml'
$pxml = [xml](Get-Content $pxamlPath -Raw -Encoding UTF8)
$pwin = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $pxml))
$pnames = @('phdr','lblPanelStock','lblPanelPrice','lblPanelChg','tabChart','tabWall','tabDetail',
            'lblPanelInfo','btnPanelSnap','btnPanelClose','pgChart','cvsBig','cvsBoll','cvsInd','lblIndName',
            'pgWall','ugWall','pgDetail','rtbDetail','tf5','tf15','tf60','btnInd','indPanel','txtIndSearch','lstInd','btnIndClose','cvsCross','crossV','crossH','crossTag','crossTagTxt','crossInfo','crossInfoTxt')
$pui = @{}
foreach ($n in $pnames) {
    $c = $pwin.FindName($n)
    if ($null -eq $c) { throw "副窗缺少元素: $n" }
    $pui[$n] = $c
}

# ---------- 配置持久化 ----------
$script:StatePath = Join-Path $script:Root 'state.json'
function Save-State {
    try {
        $o = [ordered]@{ Size = [string](Get-SizeSel); PTf = $script:PTf; PInd = $script:PInd; Scale = [double]$script:ScalePct }
        [System.IO.File]::WriteAllText($script:StatePath, ($o | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}
function Load-State {
    try {
        if (-not (Test-Path $script:StatePath)) { return }
        $o = Get-Content $script:StatePath -Raw | ConvertFrom-Json
        if ($o.Size) { $script:SizeSel = [string]$o.Size }
        if ($o.PTf) { $script:PTf = [int]$o.PTf }
        if ($o.PInd) { $script:PInd = [string]$o.PInd }
        if ($o.Scale) { $script:ScalePct = [double]$o.Scale }
    } catch { }
}

function Snap-Panel {
    $scr = [System.Windows.Forms.Screen]::PrimaryScreen
    $wa = $scr.WorkingArea
    $halfX = [int]($scr.Bounds.Width / 2)
    $gLeft = $scr.Bounds.Width - 600
    $gTop = $wa.Bottom - 600
    $w = $gLeft - $halfX
    $h = $wa.Bottom - $gTop
    if ($w -lt 400 -or $h -lt 300) { return }
    Set-WindowPixels $pwin $halfX $gTop $w $h
}

function Show-Detail {
    $pui['rtbDetail'].Document.Blocks.Clear()
    $take = [Math]::Min(200, $script:DetailLines.Count)
    $start = $script:DetailLines.Count - $take
    for ($k = $start; $k -lt $script:DetailLines.Count; $k++) {
        $para = New-Object System.Windows.Documents.Paragraph
        $para.Margin = New-Object System.Windows.Thickness 0
        $run = New-Object System.Windows.Documents.Run($script:DetailLines[$k])
        $run.Foreground = (Brush '#9fb0c4')
        $para.Inlines.Add($run) | Out-Null
        $pui['rtbDetail'].Document.Blocks.Add($para) | Out-Null
    }
    $pui['rtbDetail'].ScrollToEnd()
}

function Add-Detail([string]$text) {
    $script:DetailLines.Add(('[{0:HH:mm:ss}] {1}' -f (Get-Date), $text))
    if ($script:DetailLines.Count -gt 400) { $script:DetailLines.RemoveAt(0) }
    if ($null -ne $ui -and $ui.ContainsKey('lstEvents')) {
        $tail = @($script:DetailLines | Select-Object -Last 9)
        $ui['lstEvents'].ItemsSource = $tail
    }
    if ($script:PanelShown -and $pui['pgDetail'].Visibility -eq 'Visible') { Show-Detail }
}

# ---------- 技术指标 ----------
function Get-EmaArr($vals, [int]$n) {
    $out = New-Object 'double[]' $vals.Count
    $k = 2.0 / ($n + 1)
    $prev = [double]$vals[0]
    for ($i = 0; $i -lt $vals.Count; $i++) {
        $prev = [double]$vals[$i] * $k + $prev * (1 - $k)
        $out[$i] = $prev
    }
    return $out
}

$script:IndState = @{ Built = $false; Bars = @(); A = $null; B = $null; C = $null; Zero = $null; G1 = $null; G2 = $null }

function Ensure-Ind($cvs, $st) {
    if ($st.Built) { return }
    $cvs.Children.Clear()
    $st.Bars = @()
    for ($i = 0; $i -lt 200; $i++) {
        $r = New-Object System.Windows.Shapes.Rectangle
        $r.Visibility = 'Collapsed'
        [void]$cvs.Children.Add($r)
        $st.Bars += $r
    }
    $st.Zero = New-Object System.Windows.Shapes.Line
    $st.Zero.Stroke = (Brush '#2c3644'); $st.Zero.StrokeThickness = 1; $st.Zero.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.Zero)
    $st.G1 = New-Object System.Windows.Shapes.Line
    $st.G1.Stroke = (Brush '#243044'); $st.G1.StrokeThickness = 1; $st.G1.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.G1)
    $st.G2 = New-Object System.Windows.Shapes.Line
    $st.G2.Stroke = (Brush '#243044'); $st.G2.StrokeThickness = 1; $st.G2.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.G2)
    $st.A = New-Object System.Windows.Shapes.Polyline
    $st.A.StrokeThickness = 1.3; $st.A.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.A)
    $st.B = New-Object System.Windows.Shapes.Polyline
    $st.B.StrokeThickness = 1.3; $st.B.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.B)
    $st.C = New-Object System.Windows.Shapes.Polyline
    $st.C.StrokeThickness = 1.3; $st.C.Visibility = 'Collapsed'
    [void]$cvs.Children.Add($st.C)
    $st.Built = $true
}

# $map = @{PadL;PadT;PlotW;PlotH;XStep;Cnt;YMax;Scale}
function Draw-Indicator($cvs, $closes, [int]$cnt, $map, [string]$mode) {
    if ($null -eq $closes -or $cnt -lt 3) { return }
    Ensure-Ind $cvs $script:IndState
    $st = $script:IndState
    foreach ($b in $st.Bars) { if ($b.Visibility -ne 'Collapsed') { $b.Visibility = 'Collapsed' } }
    $st.A.Visibility = 'Collapsed'; $st.B.Visibility = 'Collapsed'; $st.C.Visibility = 'Collapsed'
    $st.Zero.Visibility = 'Collapsed'; $st.G1.Visibility = 'Collapsed'; $st.G2.Visibility = 'Collapsed'

    $w = $cvs.ActualWidth; $h = $cvs.ActualHeight
    if ($w -lt 40 -or $h -lt 30) { return }
    $padL = $map.PadL; $padR = 74
    $plotW = $w - $padL - $padR
    $padT = 8; $padB = 8
    $plotH = $h - $padT - $padB
    if ($plotW -lt 30 -or $plotH -lt 20) { return }
    $xStep = $plotW / [Math]::Max(1, $cnt)

    if ($mode -eq 'RSI') {
        $pui['lblIndName'].Text = 'RSI(14)'
        $period = 14
        $gains = 0.0; $losses = 0.0
        $rsiArr = New-Object 'double[]' $cnt
        for ($i = 0; $i -lt $cnt; $i++) {
            if ($i -eq 0) { $rsiArr[$i] = 50; continue }
            $ch = [double]$closes[$i] - [double]$closes[$i - 1]
            $g = if ($ch -gt 0) { $ch } else { 0 }
            $l = if ($ch -lt 0) { -$ch } else { 0 }
            $gains = ($gains * ($period - 1) + $g) / $period
            $losses = ($losses * ($period - 1) + $l) / $period
            $rs = if ($losses -le 0) { 100 } else { $gains / $losses }
            $rsiArr[$i] = 100 - (100 / (1 + $rs))
        }
        $yOf = { param($v) $padT + (100 - $v) / 100 * $plotH }
        foreach ($lvl in @(30, 70)) {
            $yy = & $yOf $lvl
            if ($lvl -eq 70) { $st.G1.Visibility = 'Visible'; $st.G1.X1 = $padL; $st.G1.X2 = $w - $padR; $st.G1.Y1 = $yy; $st.G1.Y2 = $yy }
            else { $st.G2.Visibility = 'Visible'; $st.G2.X1 = $padL; $st.G2.X2 = $w - $padR; $st.G2.Y1 = $yy; $st.G2.Y2 = $yy }
        }
        $pts = New-Object System.Windows.Media.PointCollection
        for ($i = 0; $i -lt $cnt; $i++) { $pts.Add([System.Windows.Point]::new($padL + ($i + 0.5) * $xStep, (& $yOf $rsiArr[$i]))) }
        $st.C.Points = $pts
        $st.C.Stroke = (Brush '#c58bff')
        $st.C.Visibility = 'Visible'
        return
    }

    if ($mode -eq 'MACD') {
        $pui['lblIndName'].Text = 'MACD(12,26,9)'
        $ema12 = Get-EmaArr $closes 12
        $ema26 = Get-EmaArr $closes 26
        $dif = New-Object 'double[]' $cnt
        for ($i = 0; $i -lt $cnt; $i++) { $dif[$i] = $ema12[$i] - $ema26[$i] }
        $dea = Get-EmaArr $dif 9
        $macd = New-Object 'double[]' $cnt
        $mx = 0.000001
        for ($i = 0; $i -lt $cnt; $i++) {
            $macd[$i] = 2 * ($dif[$i] - $dea[$i])
            if ([Math]::Abs($macd[$i]) -gt $mx) { $mx = [Math]::Abs($macd[$i]) }
        }
        $zeroY = $padT + $plotH / 2
        $st.Zero.Visibility = 'Visible'; $st.Zero.X1 = $padL; $st.Zero.X2 = $w - $padR; $st.Zero.Y1 = $zeroY; $st.Zero.Y2 = $zeroY
        $half = $plotH / 2 - 2
        for ($i = 0; $i -lt $cnt; $i++) {
            $bx = $padL + ($i + 0.5) * $xStep
            $bh = [Math]::Abs($macd[$i]) / $mx * $half
            if ($bh -lt 0.6) { $bh = 0.6 }
            $r = $st.Bars[$i]
            $r.Width = [Math]::Max(1.2, $xStep * 0.6)
            $r.Height = $bh
            $r.Fill = if ($macd[$i] -ge 0) { $bUp } else { $bDown }
            $r.Visibility = 'Visible'
            [System.Windows.Controls.Canvas]::SetLeft($r, $bx - $r.Width / 2)
            [System.Windows.Controls.Canvas]::SetTop($r, $(if ($macd[$i] -ge 0) { $zeroY - $bh } else { $zeroY }))
        }
        $ptsA = New-Object System.Windows.Media.PointCollection
        $ptsB = New-Object System.Windows.Media.PointCollection
        for ($i = 0; $i -lt $cnt; $i++) {
            $bx = $padL + ($i + 0.5) * $xStep
            $ptsA.Add([System.Windows.Point]::new($bx, $zeroY - ($dif[$i] / $mx) * $half))
            $ptsB.Add([System.Windows.Point]::new($bx, $zeroY - ($dea[$i] / $mx) * $half))
        }
        $st.A.Points = $ptsA; $st.A.Stroke = (Brush '#ffd24a'); $st.A.Visibility = 'Visible'
        $st.B.Points = $ptsB; $st.B.Stroke = (Brush '#4d9fff'); $st.B.Visibility = 'Visible'
        return
    }

    $pui['lblIndName'].Text = '无指标'
}

# 均线（叠加在 K 线上）
$script:maLines = @()
function Draw-MA($cvs, $closes, [int]$cnt, $map, [bool]$show) {
    if ($script:maLines.Count -eq 0) {
        foreach ($n in @(5, 10, 20)) {
            $pl = New-Object System.Windows.Shapes.Polyline
            $pl.StrokeThickness = 1.2; $pl.Visibility = 'Collapsed'
            $pl.Stroke = switch ($n) { 5 { Brush '#f0a93b' } 10 { Brush '#4d9fff' } 20 { Brush '#c58bff' } }
            [void]$cvs.Children.Add($pl)
            $script:maLines += @{ N = $n; Line = $pl }
        }
    }
    foreach ($m in $script:maLines) {
        if (-not $show -or $cnt -lt $m.N) { $m.Line.Visibility = 'Collapsed'; continue }
        $pts = New-Object System.Windows.Media.PointCollection
        for ($i = 0; $i -lt $cnt; $i++) {
            if ($i -lt ($m.N - 1)) { continue }
            $sum = 0.0
            for ($k = 0; $k -lt $m.N; $k++) { $sum += [double]$closes[$i - $k] }
            $avg = $sum / $m.N
            $x = ($i + 0.5) * $map.XStep
            $y = $map.PadT + ($map.YMax - $avg) * $map.Scale
            $pts.Add([System.Windows.Point]::new($x, $y))
        }
        $m.Line.Points = $pts
        $m.Line.Visibility = 'Visible'
    }
}

# ---------- 多图 ----------
function Build-Wall($market) {
    if ($script:Wall.Count -gt 0) { return }
    if ($null -eq $market) { return }
    $codes = @($market.stocks | Where-Object { $_.unlocked } | Select-Object -First 6 | ForEach-Object { $_.stockId })
    foreach ($code in $codes) {
        $b = New-Object System.Windows.Controls.Border
        $b.Background = (Brush '#0d1118')
        $b.BorderBrush = (Brush '#1b2330')
        $b.BorderThickness = 1
        $b.CornerRadius = 3
        $b.Margin = New-Object System.Windows.Thickness 3
        $b.Padding = New-Object System.Windows.Thickness 6
        $b.Tag = $code
        $b.Cursor = 'Hand'
        $g = New-Object System.Windows.Controls.Grid
        $rd1 = New-Object System.Windows.Controls.RowDefinition; $rd1.Height = [System.Windows.GridLength]::Auto
        $rd2 = New-Object System.Windows.Controls.RowDefinition
        $g.RowDefinitions.Add($rd1)
        $g.RowDefinitions.Add($rd2)
        $sp = New-Object System.Windows.Controls.StackPanel
        $sp.Orientation = 'Horizontal'
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = $code; $tb.FontFamily = 'Consolas'; $tb.FontWeight = 'Bold'; $tb.FontSize = 11; $tb.Foreground = (Brush '#cfd8e3')
        $pr = New-Object System.Windows.Controls.TextBlock
        $pr.Text = '--'; $pr.FontFamily = 'Consolas'; $pr.FontSize = 11; $pr.Margin = (New-Object System.Windows.Thickness 8,0,0,0)
        $cg = New-Object System.Windows.Controls.TextBlock
        $cg.Text = ''; $cg.FontFamily = 'Consolas'; $cg.FontSize = 10; $cg.Margin = (New-Object System.Windows.Thickness 6,0,0,0)
        $sp.Children.Add($tb) | Out-Null
        $sp.Children.Add($pr) | Out-Null
        $sp.Children.Add($cg) | Out-Null
        [System.Windows.Controls.Grid]::SetRow($sp, 0)
        $g.Children.Add($sp) | Out-Null
        $cv = New-Object System.Windows.Controls.Canvas
        $cv.ClipToBounds = $true
        $cv.Margin = New-Object System.Windows.Thickness 0,4,0,0
        $cv.MinHeight = 20
        $poly = New-Object System.Windows.Shapes.Polyline
        $poly.StrokeThickness = 1.5
        $cv.Children.Add($poly) | Out-Null
        [System.Windows.Controls.Grid]::SetRow($cv, 1)
        $g.Children.Add($cv) | Out-Null
        $b.Child = $g
        $script:Wall += @{ Code = $code; PriceTb = $pr; ChgTb = $cg; Canvas = $cv; Poly = $poly; Border = $b }
        [void]$pui['ugWall'].Children.Add($b)
        $b.Add_MouseLeftButtonUp({
            param($s, $e)
            $script:SelCode = [string]$s.Tag
            if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 }
            Add-Detail ('切换标的 → ' + $script:SelCode)
        })
    }
}

# ---------- 副窗刷新 ----------
# ---------- 布林带 ----------
$script:boLines = @()
function Draw-Boll($cvs, $closes, [int]$cnt, $map, [bool]$show) {
    if ($script:boLines.Count -eq 0) {
        foreach ($k in @('up', 'mid', 'low')) {
            $pl = New-Object System.Windows.Shapes.Polyline
            $pl.StrokeThickness = 1.2; $pl.Visibility = 'Collapsed'
            $pl.Stroke = switch ($k) { 'up' { Brush '#f0a93b' } 'mid' { Brush '#8d9ab0' } 'low' { Brush '#f0a93b' } }
            [void]$cvs.Children.Add($pl)
            $script:boLines += @{ K = $k; Line = $pl }
        }
    }
    foreach ($o in $script:boLines) { if ($o.Line.Visibility -ne 'Collapsed') { $o.Line.Visibility = 'Collapsed' } }
    if (-not $show -or $cnt -lt 20) { return }
    $p = 20; $k2 = 2.0
    $ups = New-Object 'double[]' $cnt; $mids = New-Object 'double[]' $cnt; $lows = New-Object 'double[]' $cnt
    for ($i = 0; $i -lt $cnt; $i++) {
        if ($i -lt $p - 1) { $ups[$i] = [double]$closes[$i]; $mids[$i] = $ups[$i]; $lows[$i] = $ups[$i]; continue }
        $sum = 0.0
        for ($j = 0; $j -lt $p; $j++) { $sum += [double]$closes[$i - $j] }
        $mean = $sum / $p
        $var = 0.0
        for ($j = 0; $j -lt $p; $j++) { $d = [double]$closes[$i - $j] - $mean; $var += $d * $d }
        $sd = [Math]::Sqrt($var / $p)
        $mids[$i] = $mean; $ups[$i] = $mean + $k2 * $sd; $lows[$i] = $mean - $k2 * $sd
    }
    foreach ($o in $script:boLines) {
        $arr = switch ($o.K) { 'up' { $ups } 'mid' { $mids } default { $lows } }
        $pts = New-Object System.Windows.Media.PointCollection
        for ($i = 0; $i -lt $cnt; $i++) {
            $x = ($i + 0.5) * $map.XStep
            $y = ($map.YMax - $arr[$i]) * $map.Scale
            $pts.Add([System.Windows.Point]::new($x, $y))
        }
        $o.Line.Points = $pts
        $o.Line.Visibility = 'Visible'
    }
}

# ---------- 指标弹窗 ----------
$script:IndList = @(
    @{ id = 'MACD'; name = 'MACD · 指数平滑异同'; hint = '副图' },
    @{ id = 'RSI';  name = 'RSI · 相对强弱'; hint = '副图' },
    @{ id = 'BOLL'; name = 'BOLL · 布林带'; hint = '主图' },
    @{ id = 'MA';   name = 'MA · 均线 5/10/20'; hint = '主图' },
    @{ id = 'NONE'; name = '无指标'; hint = '' }
)
function Ind-Label([string]$id) {
    switch ($id) { 'MACD' { 'MACD' } 'RSI' { 'RSI' } 'BOLL' { 'BOLL' } 'MA' { 'MA' } default { '无' } }
}
function Fill-IndList {
    $q = [string]$pui['txtIndSearch'].Text
    $items = @()
    foreach ($it in $script:IndList) {
        if ($q -and -not ($it.name -like "*$q*" -or $it.id -like "*$q*")) { continue }
        $items += [pscustomobject]@{ Id = $it.id; Text = ('{0}    [{1}]' -f $it.name, $it.hint) }
    }
    $pui['lstInd'].ItemsSource = $items
    if ($items.Count -gt 0) { $pui['lstInd'].SelectedIndex = -1 }
}


# ---------- 十字线 ----------
function Hide-Cross {
    foreach ($n in @('crossV', 'crossH', 'crossTag', 'crossTagTxt', 'crossInfo')) { $pui[$n].Visibility = 'Collapsed' }
}

function Show-Cross($e) {
    $m = $script:ChartMap
    if ($null -eq $m -or $m.Cnt -lt 1) { return }
    $cv = $pui['cvsBig']
    $pos = $e.GetPosition($cv)
    $x = [double]$pos.X; $y = [double]$pos.Y
    $idx = [int][Math]::Floor(($x - $m.PadL) / $m.XStep)
    if ($idx -lt 0) { $idx = 0 }
    if ($idx -ge $m.Cnt) { $idx = $m.Cnt - 1 }
    $cx = $m.PadL + ($idx + 0.5) * $m.XStep
    $top = $m.PadT; $bot = $m.PadT + $m.PlotH
    if ($y -lt $top) { $y = $top }
    if ($y -gt $bot) { $y = $bot }
    $px = $m.YMax - ($y - $m.PadT) / $m.Scale
    $w = $cv.ActualWidth

    $pui['crossV'].Visibility = 'Visible'
    $pui['crossV'].X1 = $cx; $pui['crossV'].X2 = $cx
    $pui['crossV'].Y1 = $top; $pui['crossV'].Y2 = $bot
    $pui['crossH'].Visibility = 'Visible'
    $pui['crossH'].X1 = $m.PadL; $pui['crossH'].X2 = $w - $m.PadR
    $pui['crossH'].Y1 = $y; $pui['crossH'].Y2 = $y

    $pui['crossTag'].Visibility = 'Visible'
    $pui['crossTag'].Width = 74; $pui['crossTag'].Height = 18
    [System.Windows.Controls.Canvas]::SetLeft($pui['crossTag'], $w - $m.PadR + 2)
    [System.Windows.Controls.Canvas]::SetTop($pui['crossTag'], $y - 9)
    $pui['crossTagTxt'].Visibility = 'Visible'
    $pui['crossTagTxt'].Text = ('{0:N2}' -f $px)
    [System.Windows.Controls.Canvas]::SetLeft($pui['crossTagTxt'], $w - $m.PadR + 8)
    [System.Windows.Controls.Canvas]::SetTop($pui['crossTagTxt'], $y - 9)

    $osArr = $m['Os']; $hsArr = $m['Hs']; $lsArr = $m['Ls']; $csArr = $m['Closes']; $tmArr = $m['Tms']
    if ($null -eq $osArr -or $idx -ge $osArr.Length) { return }
    $o = [double]$osArr[$idx]; $h = [double]$hsArr[$idx]; $l = [double]$lsArr[$idx]; $c = [double]$csArr[$idx]
    $t0 = [DateTimeOffset]::FromUnixTimeMilliseconds([long]$tmArr[$idx]).ToLocalTime()
    $chg = if ($o -gt 0) { ($c / $o - 1) * 100 } else { 0 }
    $pui['crossInfoTxt'].Text = ("{0:MM-dd HH:mm:ss}`n开 {1:N2}   高 {2:N2}`n低 {3:N2}   收 {4:N2}`n涨跌 {5:+0.00;-0.00;0.00}%" -f $t0, $o, $h, $l, $c, $chg)
    $pui['crossInfo'].Visibility = 'Visible'
    [System.Windows.Controls.Canvas]::SetLeft($pui['crossInfo'], 64)
    [System.Windows.Controls.Canvas]::SetTop($pui['crossInfo'], 8)
}

function Update-Panel($market, $hist) {
    if (-not $script:PanelShown) { return }
    $st = $market.stocks | Where-Object { $_.stockId -eq $script:SelCode } | Select-Object -First 1
    if ($null -ne $st) {
        $smp = Get-HistoryFor $script:SelCode $hist
        $ref = if ($null -ne $smp -and $smp.Count -gt 0) { [double]$smp[0]['price'] } else { [double]$st.price }
        $chg = if ($ref -gt 0) { ([double]$st.price / $ref - 1) * 100 } else { 0 }
        $pui['lblPanelStock'].Text = $script:SelCode
        $pui['lblPanelPrice'].Text = (Fmt ([double]$st.price) 2)
        $pui['lblPanelPrice'].Foreground = if ($chg -ge 0) { $bUp } else { $bDown }
        $pui['lblPanelChg'].Text = ('{0:+0.00;-0.00;0.00}%' -f $chg)
        $pui['lblPanelChg'].Foreground = if ($chg -ge 0) { $bUp } else { $bDown }
    }

    if ($pui['tabChart'].IsChecked) {
        if ($null -eq $script:stBig) { $script:stBig = New-ChartState }
        $s = Get-HistoryFor $script:SelCode $hist
        $r = Draw-Candles $pui['cvsBig'] $script:stBig $s ([int]$script:PTf) $script:CurPrice
        if ($null -ne $r) {
            $script:ChartMap = $r
            $subMode = if ($script:PInd -in @('BOLL', 'MA', 'NONE')) { 'NONE' } else { $script:PInd }
            Draw-Indicator $pui['cvsInd'] $r.Closes $r.Cnt $r $subMode
            $rowH = if ($subMode -eq 'NONE') { 0 } else { 168 }
            $pui['pgChart'].RowDefinitions[1].Height = [System.Windows.GridLength]::new([double]$rowH)
            Draw-MA $pui['cvsBig'] $r.Closes $r.Cnt $r ($script:PInd -eq 'MA')
            Draw-Boll $pui['cvsBoll'] $r.Closes $r.Cnt $r ($script:PInd -eq 'BOLL')
            $pui['lblPanelInfo'].Text = ('{0}/{1} 根 · {2}S · 轴 0~{3:N0} · 最后 {4:N2}' -f $r.Cnt, $r.Avail, $script:PTf, $r.YMax, $r.Last)
        }
    } elseif ($pui['tabWall'].IsChecked) {
        $pui['lblPanelInfo'].Text = '自选 6 只 · 点击卡片切换主标的'
        Build-Wall $market
        foreach ($slot in $script:Wall) {
            $s2 = $market.stocks | Where-Object { $_.stockId -eq $slot.Code } | Select-Object -First 1
            if ($null -eq $s2) { continue }
            $smp = Get-HistoryFor $slot.Code $hist
            $ref2 = if ($null -ne $smp -and $smp.Count -gt 0) { [double]$smp[0]['price'] } else { [double]$s2.price }
            $chg2 = if ($ref2 -gt 0) { ([double]$s2.price / $ref2 - 1) * 100 } else { 0 }
            $slot.PriceTb.Text = (Fmt ([double]$s2.price) 2)
            $slot.PriceTb.Foreground = if ($chg2 -ge 0) { $bUp } else { $bDown }
            $slot.ChgTb.Text = ('{0:+0.00;-0.00;0.00}%' -f $chg2)
            $slot.ChgTb.Foreground = if ($chg2 -ge 0) { $bUp } else { $bDown }
            $slot.Poly.Stroke = if ($chg2 -ge 0) { $bUp } else { $bDown }
            $slot.Border.BorderBrush = if ($slot.Code -eq $script:SelCode) { (Brush '#3d7eff') } else { (Brush '#1b2330') }
            Draw-Spark $slot.Canvas $slot.Poly $smp $slot.Poly.Stroke
        }
    } elseif ($pui['tabDetail'].IsChecked) {
        $pui['lblPanelInfo'].Text = '成交 / 委托回执'
    }
}

function Toggle-Panel([bool]$show) {
    if ($show) {
        if (-not $script:PanelShown) {
            $pwin.Show()
            $script:PanelShown = $true
            Snap-Panel
        }
        $pui['pgChart'].Visibility = if ($pui['tabChart'].IsChecked) { 'Visible' } else { 'Collapsed' }
        $pui['pgWall'].Visibility = if ($pui['tabWall'].IsChecked) { 'Visible' } else { 'Collapsed' }
        $pui['pgDetail'].Visibility = if ($pui['tabDetail'].IsChecked) { 'Visible' } else { 'Collapsed' }
    } else {
        if ($script:PanelShown) { $pwin.Hide(); $script:PanelShown = $false }
    }
    $ui['btnPanel'].Background = if ($script:PanelShown) { Brush '#1e4f8f' } else { Brush '#17263a' }
}


# ---------------- 走马灯 / 界面缩放 ----------------
$script:TickerText = ''
$script:TickerItems = @()
$script:TickerRunning = $false
$script:TickerItem = $null
$script:TickerLastId = ''
$script:VisBars = 0      # 0 = 全部可见，滚轮可调
$script:ScalePct = 100

function Apply-Scale([double]$pct) {
    $v = [Math]::Max(0.85, [Math]::Min(1.4, $pct / 100.0))
    if ($null -eq $script:UiScale) { $script:UiScale = $ui['rootGrid'].LayoutTransform }
    if ($null -eq $script:UiScale) { $script:UiScale = New-Object System.Windows.Media.ScaleTransform; $ui['rootGrid'].LayoutTransform = $script:UiScale }
    $script:UiScale.ScaleX = $v
    $script:UiScale.ScaleY = $v
    $script:ScalePct = $pct
    $ui['lblScale'].Text = ('{0:N0}%' -f $pct)
    if ([Math]::Abs([double]$ui['sldScale'].Value - $pct) -gt 0.5) { $ui['sldScale'].Value = $pct }
}

function Add-TickerItem($tb, $it, [bool]$withSep) {
    $r1 = New-Object System.Windows.Documents.Run(('[{0:HH:mm}] ' -f $it.t))
    $r1.Foreground = (Brush '#6b7787')
    $tb.Inlines.Add($r1) | Out-Null
    $r2 = New-Object System.Windows.Documents.Run([string]$it.code)
    $r2.Foreground = (Brush '#7fc4ff'); $r2.FontWeight = 'Bold'
    $tb.Inlines.Add($r2) | Out-Null
    $rk = New-Object System.Windows.Documents.Run((' ' + $it.kind))
    $rk.Foreground = if ($it.kind -eq '新高') { $bUp } else { $bDown }
    $tb.Inlines.Add($rk) | Out-Null
    $rp = New-Object System.Windows.Documents.Run('  ' + (Fmt ([double]$it.price) 2))
    $rp.Foreground = (Brush '#e8eef7'); $rp.FontFamily = 'Consolas'
    $tb.Inlines.Add($rp) | Out-Null
    if ($withSep) {
        $rs = New-Object System.Windows.Documents.Run('      ·      ')
        $rs.Foreground = (Brush '#39424f')
        $tb.Inlines.Add($rs) | Out-Null
    }
}

function Set-TickerItems($items) {
    if ($null -eq $items -or $items.Count -eq 0) { return }
    $script:TickerItems = $items
    $tb = $ui['tickTxt']
    $tb.Inlines.Clear()
    foreach ($it in $items) { Add-TickerItem $tb $it $true }
    [System.Windows.Controls.Canvas]::SetLeft($tb, [double]$ui['cvsTicker'].ActualWidth)
    $script:TickerRunning = $true
}

function Set-TickerLast {
    if ($null -eq $script:TickerItems -or $script:TickerItems.Count -eq 0) { return }
    $tb = $ui['tickTxt']
    $tb.Inlines.Clear()
    Add-TickerItem $tb $script:TickerItems[$script:TickerItems.Count - 1] $false
    [System.Windows.Controls.Canvas]::SetLeft($tb, 0)
}

# ---------------- 事件 ----------------
$ui['dgMarket'].Add_SelectionChanged({
    if ($script:rebuilding) { return }
    $it = $ui['dgMarket'].SelectedItem
    if ($null -ne $it -and $it.Code -ne $script:SelCode) { $script:SelCode = $it.Code; if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 } }
})
$ui['txtFilter'].Add_TextChanged({
    $script:FilterText = $ui['txtFilter'].Text.Trim()
})

$ui['btnBuy'].Add_Click({ Invoke-Order 'buy' })
$ui['btnSell'].Add_Click({ Invoke-Order 'sell' })
$ui['btnClose'].Add_Click({ Invoke-Order 'close' })
$win.Add_PreviewKeyDown({
    param($sender, $e)
    if ($e.OriginalSource -is [System.Windows.Controls.TextBox]) { return }
    switch ([string]$e.Key) {
        'NumPad8' { Invoke-Order 'buy'   'key'; $e.Handled = $true }
        'NumPad2' { Invoke-Order 'sell'  'key'; $e.Handled = $true }
        'NumPad0' { Invoke-Order 'close' 'key'; $e.Handled = $true }
    }
})

# 无边框窗口：拖动 / 双击最大化 / 最小化 / 关闭 / 融合
$ui['hdr'].Add_MouseLeftButtonDown({
    param($sender, $e)
    if ($e.ClickCount -eq 2) {
        if ($win.WindowState -eq 'Maximized') { $win.WindowState = 'Normal' } else { $win.WindowState = 'Maximized' }
        return
    }
    if ($win.WindowState -ne 'Maximized') { try { $win.DragMove() } catch { } }
})
$ui['btnWinMin'].Add_Click({ $win.WindowState = 'Minimized' })
$ui['btnWinClose'].Add_Click({ $win.Close() })
$ui['btnFuse'].Add_Click({ Snap-Layout })

# 走马灯点击 → 跳到该股交易
$ui['cvsTicker'].Add_MouseLeftButtonUp({
    if ($null -eq $script:TickerItem) { return }
    $code = [string]$script:TickerItem.code
    if ([string]::IsNullOrEmpty($code)) { return }
    $script:SelCode = $code
    if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 }
    $ui['pgTabTrade'].IsChecked = $true
    Set-Page 'trade'
    Add-Detail ('资讯跳转 → ' + $code)
})
$ui['tickTxt'].Add_MouseLeftButtonUp({
    if ($null -eq $script:TickerItem) { return }
    $script:SelCode = [string]$script:TickerItem.code
    $ui['pgTabTrade'].IsChecked = $true
    Set-Page 'trade'
})

# 持仓点击 → 切换标的（联动行情/下单/副窗）
$ui['dgPos'].Add_SelectionChanged({
    if ($script:SyncSel) { return }
    $row = $ui['dgPos'].SelectedItem
    if ($null -eq $row -or [string]::IsNullOrEmpty($row.Code)) { return }
    if ($row.Code -ne $script:SelCode) {
        $script:SelCode = [string]$row.Code
        if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 }
        Add-Detail ('切换标的 → ' + $script:SelCode)
        Write-Log ('联动切换 ' + $script:SelCode) 'info'
    }
})
$ui['dgPos2'].Add_SelectionChanged({
    if ($script:SyncSel) { return }
    $row = $ui['dgPos2'].SelectedItem
    if ($null -eq $row -or [string]::IsNullOrEmpty($row.Code)) { return }
    if ($row.Code -ne $script:SelCode) { $script:SelCode = [string]$row.Code }
})

# 设置：界面缩放
$ui['btnSettings'].Add_Click({ $ui['setPanel'].Visibility = if ($ui['setPanel'].Visibility -eq 'Visible') { 'Collapsed' } else { 'Visible' } })
$ui['btnSetClose'].Add_MouseLeftButtonUp({ $ui['setPanel'].Visibility = 'Collapsed' })
$ui['sldScale'].Add_ValueChanged({ Apply-Scale ([double]$ui['sldScale'].Value); Save-State })
$ui['btnS100'].Add_Click({ $ui['sldScale'].Value = 100 })
$ui['btnS115'].Add_Click({ $ui['sldScale'].Value = 115 })
$ui['btnS130'].Add_Click({ $ui['sldScale'].Value = 130 })

# 分页
$ui['pgTabTrade'].Add_Click({ Set-Page 'trade' })
$ui['pgTabAsset'].Add_Click({ Set-Page 'asset' })
$ui['pgTabAll'].Add_Click({ Set-Page 'all' })
$ui['pgTabLog'].Add_Click({
    Set-Page 'log'
    $ui['rtbLog2'].Document.Blocks.Clear()
    $take = [Math]::Min(500, $script:LogAll.Count)
    for ($q = $script:LogAll.Count - $take; $q -lt $script:LogAll.Count; $q++) {
        if ($q -lt 0) { continue }
        Append-LogLine $ui['rtbLog2'] $script:LogAll[$q].m $script:LogAll[$q].k
    }
})
$ui['pgTabAuto'].Add_Click({ Set-Page 'auto'; Update-AutoPage (Read-Market) })
$ui['pgTabTrades'].Add_Click({ Set-Page 'trades'; Update-TradesPage })
$ui['btnTrClear'].Add_Click({
    $script:Trades.Clear()
    Save-Trades
    try { Track-Positions $m } catch { }
    Update-TradesPage
    Write-Log '已清空成交明细' 'warn'
})

# 脉冲策略：参数变更 / 添加品种 / 删除
$ui['btnAddSym'].Add_Click({
    $strat = if ($ui['cmbStrat'].SelectedIndex -eq 1) { 'range' } else { 'pulse' }
    Add-PulseItem ([string]$ui['txtAddCode'].Text) $strat
    Write-Log ('[脉冲] 添加品种 ' + $ui['txtAddCode'].Text) 'trade'
    Update-AutoPage (Read-Market)
})
$ui['btnDelSym'].Add_Click({
    $row = $ui['dgAuto'].SelectedItem
    if ($null -eq $row) { return }
    $script:Pulse.Items = @($script:Pulse.Items | Where-Object { $_.Code -ne $row.Code })
    Save-Pulse
    Update-AutoPage (Read-Market)
})
$ui['dgAuto'].Add_SelectionChanged({
    $row = $ui['dgAuto'].SelectedItem
    if ($null -ne $row) { $script:SelCode = [string]$row.Code }
})
$ui['chkPulse'].Add_Click({ Sync-PulseParams })
foreach ($tb in @('txtPulseWin', 'txtPulseDrop', 'txtPulseConfirm', 'txtPulseTarget', 'txtLoQ', 'txtHiQ')) {
    $ui[$tb].Add_LostFocus({ Sync-PulseParams })
}

        # 仓位记忆（Save-State 直接读当前单选状态）
foreach ($nm in @('rb10','rb25','rb50','rbMax')) { $ui[$nm].Add_Click({ Save-State }) }

# 副窗控制
$ui['btnPanel'].Add_Click({ Toggle-Panel (-not $script:PanelShown) })
$pui['tabChart'].Add_Click({
    $pui['pgChart'].Visibility = 'Visible'; $pui['pgWall'].Visibility = 'Collapsed'; $pui['pgDetail'].Visibility = 'Collapsed'
    if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 }
})
$pui['tabWall'].Add_Click({
    $pui['pgChart'].Visibility = 'Collapsed'; $pui['pgWall'].Visibility = 'Visible'; $pui['pgDetail'].Visibility = 'Collapsed'
})
$pui['tabDetail'].Add_Click({
    $pui['pgChart'].Visibility = 'Collapsed'; $pui['pgWall'].Visibility = 'Collapsed'; $pui['pgDetail'].Visibility = 'Visible'
    Show-Detail
})
$pui['tf5'].Add_Click({ $script:PTf = 5; $script:VisBars = 0; Save-State; if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 } })
$pui['tf15'].Add_Click({ $script:PTf = 15; $script:VisBars = 0; Save-State; if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 } })
$pui['tf60'].Add_Click({ $script:PTf = 60; $script:VisBars = 0; Save-State; if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 } })
$pui['btnPanelSnap'].Add_Click({ Snap-Panel })
$pui['btnPanelClose'].Add_Click({ Toggle-Panel $false })

# 指标弹窗 / 十字线事件
$pui['btnInd'].Add_Click({
    if ($pui['indPanel'].Visibility -eq 'Visible') { $pui['indPanel'].Visibility = 'Collapsed'; return }
    $pui['txtIndSearch'].Text = ''
    Fill-IndList
    $pui['indPanel'].Visibility = 'Visible'
    $pui['txtIndSearch'].Focus() | Out-Null
})
$pui['btnIndClose'].Add_MouseLeftButtonUp({ $pui['indPanel'].Visibility = 'Collapsed' })
$pui['txtIndSearch'].Add_TextChanged({ Fill-IndList })
$pui['lstInd'].Add_SelectionChanged({
    $it = $pui['lstInd'].SelectedItem
    if ($null -eq $it) { return }
    $script:PInd = [string]$it.Id
    $pui['btnInd'].Content = '指标 · ' + (Ind-Label $script:PInd)
    $pui['indPanel'].Visibility = 'Collapsed'
    if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 }
    Save-State
})
$pui['cvsBig'].Add_MouseMove({ param($s, $e) try { Show-Cross $e } catch { [System.IO.File]::AppendAllText((Join-Path $script:Root 'cross-error.log'), ($_.Exception.Message + "\
" + $_.ScriptStackTrace + "\
"), (New-Object System.Text.UTF8Encoding($true))) } })
$pui['cvsBig'].Add_MouseLeave({ Hide-Cross })

# 滚轮缩放（参考传统软件：向上放大、向下缩小）
$pui['cvsBig'].Add_MouseWheel({
    param($s, $e)
    $m = $script:ChartMap
    if ($null -eq $m) { return }
    $avail = [int]$m.Avail
    $cur = if ($script:VisBars -gt 0) { [int]$script:VisBars } else { [int]$m.Cnt }
    if ($e.Delta -gt 0) { $cur = [int][Math]::Floor($cur / 1.25) } else { $cur = [int][Math]::Ceiling($cur * 1.25) }
    if ($cur -lt 10) { $cur = 10 }
    if ($cur -gt $avail) { $cur = $avail }
    $script:VisBars = $cur
    if ($null -ne $script:stBig) { $script:stBig.YCeil = 0 }
    $e.Handled = $true
})
$win.Add_Loaded({
    try {
        Load-State
        Load-Pulse
        Load-Trades
        $ui['txtPulseWin'].Text = [string]$script:Pulse.Win
        $ui['txtPulseDrop'].Text = [string]$script:Pulse.Drop
        $ui['txtPulseConfirm'].Text = [string]$script:Pulse.Confirm
        $ui['txtPulseTarget'].Text = [string]$script:Pulse.Target
        $ui['txtLoQ'].Text = [string]$script:Pulse.LoQ
        $ui['txtHiQ'].Text = [string]$script:Pulse.HiQ
        $ui['chkPulse'].IsChecked = [bool]$script:Pulse.On
        Apply-Scale ([double]$script:ScalePct)
        switch ([string]$script:SizeSel) {
            '10'  { $ui['rb10'].IsChecked = $true }
            '50'  { $ui['rb50'].IsChecked = $true }
            '100' { $ui['rbMax'].IsChecked = $true }
            'max' { $ui['rbMax'].IsChecked = $true }
            default { $ui['rb25'].IsChecked = $true }
        }
        if ($script:PTf -eq 5) { $pui['tf5'].IsChecked = $true }
        elseif ($script:PTf -eq 60) { $pui['tf60'].IsChecked = $true }
        else { $pui['tf15'].IsChecked = $true }
        $pui['btnInd'].Content = '指标 · ' + (Ind-Label $script:PInd)
        $pui['lstInd'].DisplayMemberPath = 'Text'
        Snap-Layout
        $pwin.Owner = $win
        Toggle-Panel $true
    } catch {
        [System.IO.File]::AppendAllText((Join-Path $script:Root 'panel-error.log'), ($_.Exception.Message + "`n" + $_.ScriptStackTrace + "`n"), (New-Object System.Text.UTF8Encoding($true)))
    }
})

$ui['chkAuto'].Add_Click({
    if ($ui['chkAuto'].IsChecked) {
        Write-Log ('[自动] 已启用 — 标的 {0}，买 ≤ {1}，卖 ≥ {2}，止损 {3}' -f $script:SelCode, $ui['txtAutoBuy'].Text, $ui['txtAutoSell'].Text, $ui['txtAutoStop'].Text) 'warn'
    } else {
        Write-Log '[自动] 已停止' 'warn'
    }
})

# ---------------- 分页：资产 / 全景 / 日志 ----------------
$script:Equity = New-Object System.Collections.Generic.List[object]
$script:EquityAt = Get-Date

function Set-Page([string]$name) {
    $ui['pageTrade'].Visibility = if ($name -eq 'trade') { 'Visible' } else { 'Collapsed' }
    $ui['pageAsset'].Visibility = if ($name -eq 'asset') { 'Visible' } else { 'Collapsed' }
    $ui['pageAll'].Visibility = if ($name -eq 'all') { 'Visible' } else { 'Collapsed' }
    $ui['pageAuto'].Visibility = if ($name -eq 'auto') { 'Visible' } else { 'Collapsed' }
    $ui['pageTrades'].Visibility = if ($name -eq 'trades') { 'Visible' } else { 'Collapsed' }
    $ui['pageLog'].Visibility = if ($name -eq 'log') { 'Visible' } else { 'Collapsed' }
}

function Draw-Equity {
    $cv = $ui['cvsEquity']
    $w = $cv.ActualWidth; $h = $cv.ActualHeight
    if ($w -lt 60 -or $h -lt 40) { return }
    $cv.Children.Clear()
    if ($script:Equity.Count -lt 2) {
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = '正在采集净值…（每 2 秒一个点）'
        $tb.Foreground = $bMuted; $tb.FontSize = 10
        [System.Windows.Controls.Canvas]::SetLeft($tb, 10)
        [System.Windows.Controls.Canvas]::SetTop($tb, $h / 2 - 8)
        [void]$cv.Children.Add($tb)
        return
    }
    $minV = [double]$script:Equity[0].v; $maxV = $minV
    foreach ($e in $script:Equity) {
        if ([double]$e.v -gt $maxV) { $maxV = [double]$e.v }
        if ([double]$e.v -lt $minV) { $minV = [double]$e.v }
    }
    $rng = $maxV - $minV
    if ($rng -lt 1) { $rng = 1 }
    $padL = 4; $padR = 70; $padT = 8; $padB = 8
    $plotW = $w - $padL - $padR
    $plotH = $h - $padT - $padB
    for ($g = 0; $g -le 3; $g++) {
        $ln = New-Object System.Windows.Shapes.Line
        $yy = $padT + $plotH * $g / 3
        $ln.X1 = $padL; $ln.X2 = $w - $padR; $ln.Y1 = $yy; $ln.Y2 = $yy
        $ln.Stroke = (Brush '#18202c'); $ln.StrokeThickness = 1
        [void]$cv.Children.Add($ln)
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = (Fmt ($maxV - $rng * $g / 3) 0)
        $tb.Foreground = $bMuted; $tb.FontSize = 9.5
        [System.Windows.Controls.Canvas]::SetLeft($tb, $w - $padR + 4)
        [System.Windows.Controls.Canvas]::SetTop($tb, $yy - 7)
        [void]$cv.Children.Add($tb)
    }
    $n = $script:Equity.Count
    $pts = New-Object System.Windows.Media.PointCollection
    for ($i = 0; $i -lt $n; $i++) {
        $x = $padL + $i / [double]($n - 1) * $plotW
        $y = $padT + ($maxV - [double]$script:Equity[$i].v) / $rng * $plotH
        $pts.Add([System.Windows.Point]::new($x, $y))
    }
    $pl = New-Object System.Windows.Shapes.Polyline
    $pl.Points = $pts; $pl.StrokeThickness = 1.6
    $pl.Stroke = (Brush '#2f7cf6')
    [void]$cv.Children.Add($pl)
    $ui['lblEquityInfo'].Text = ('{0} 点 · 最高 {1} · 最低 {2}' -f $n, (Fmt $maxV 0), (Fmt $minV 0))
}

function Update-Pages($m, $hist) {
    $p = Get-Player $m
    if ($null -eq $p) { return }

    if (((Get-Date) - $script:EquityAt).TotalSeconds -ge 2) {
        $script:Equity.Add(@{ v = [double]$p.NetWorth })
        if ($script:Equity.Count -gt 900) { $script:Equity.RemoveAt(0) }
        $script:EquityAt = Get-Date
    }

    if ($ui['pageAsset'].Visibility -eq 'Visible') {
        $net = [double]$p.NetWorth; $cash = [double]$p.Cash
        $cost = 0.0; $pnl = 0.0; $pn = 0
        foreach ($pp in $p.Positions) {
            $sh = [double]$pp.sharesOwned; $ash = [double]$pp.sharesShorted
            $st2 = $m.stocks | Where-Object { $_.stockId -eq $pp.stockId } | Select-Object -First 1
            $px2 = if ($st2) { [double]$st2.price } else { 0 }
            if ($sh -gt 0) { $cost += $sh * [double]$pp.averageBuyPrice; $pnl += $sh * ($px2 - [double]$pp.averageBuyPrice); $pn++ }
            if ($ash -gt 0) { $cost += $ash * [double]$pp.averageShortPrice; $pnl += $ash * ([double]$pp.averageShortPrice - $px2); $pn++ }
        }
        $ui['lblAssetNet'].Text = (Fmt $net 0)
        $ui['lblAssetNetChg'].Text = ('净值 = 现金 + 持仓市值')
        $ui['lblAssetCash'].Text = (Fmt $cash 0)
        $ui['lblAssetPos'].Text = (Fmt ([Math]::Max(0.0, $net - $cash)) 0)
        $ui['lblAssetPosCnt'].Text = ('{0} 笔持仓' -f $pn)
        $ui['lblAssetPnl'].Text = ('{0}{1:N0}' -f $(if ($pnl -ge 0) { '+' } else { '-' }), [Math]::Abs($pnl))
        $ui['lblAssetPnl'].Foreground = if ($pnl -ge 0) { $bUp } else { $bDown }
        if ($cost -gt 0.01) {
            $ui['lblAssetPnlPct'].Text = ('{0:+0.0;-0.0}%' -f ($pnl / $cost * 100))
            $ui['lblAssetPnlPct'].Foreground = if ($pnl -ge 0) { $bUp } else { $bDown }
        } else { $ui['lblAssetPnlPct'].Text = '空仓' }
        Draw-Equity
    }

    if ($ui['pageAll'].Visibility -eq 'Visible') {
        $rows = @()
        foreach ($s in $m.stocks) {
            $smpA = Get-HistoryFor $s.stockId $hist
            $refA = if ($null -ne $smpA -and $smpA.Count -gt 0) { [double]$smpA[0]['price'] } else { [double]$s.price }
            $chgA = if ($refA -gt 0) { ([double]$s.price / $refA - 1) * 100 } else { 0 }
            $pos = Get-PositionOf $p $s.stockId
            $posTxt = '--'
            if ($null -ne $pos) {
                if ($pos.Shares -gt 0) { $posTxt = ('多 ' + (Fmt $pos.Shares 0)) }
                elseif ($pos.Short -gt 0) { $posTxt = ('空 ' + (Fmt $pos.Short 0)) }
            }
            $rows += [pscustomobject]@{
                Code = [string]$s.stockId
                Label = $(if ($s.name -ne $s.stockId) { [string]$s.name } else { [string]$s.stockId })
                Price = (Fmt ([double]$s.price) 2)
                Chg = ('{0:+0.00;-0.00;0.00}%' -f $chgA)
                ChgBrush = if ($chgA -ge 0) { $bUp } else { $bDown }
                Div = ('{0:N2}' -f ([double]$s.dividendRate * 100))
                Avail = (Fmt ([double]$s.availableShares) 0)
                Pos = $posTxt
                State = if ($s.unlocked) { '已解锁' } else { '未解锁' }
            }
        }
        $ui['dgAll'].ItemsSource = $rows
        $ui['lblAllFoot'].Text = ('{0} 只 · 已解锁 {1} 只' -f $rows.Count, @($m.stocks | Where-Object { $_.unlocked }).Count)
    }
}

# ---------------- 脉冲回归自动交易 ----------------
$script:PulsePath = Join-Path $script:Root 'auto.json'
$script:Pulse = @{ On = $false; Win = 20; Drop = 2.0; Confirm = 0.3; Target = 60.0; LoQ = 25.0; HiQ = 75.0; Items = @() }

function Save-Pulse {
    try {
        $o = [ordered]@{ On = $script:Pulse.On; Win = $script:Pulse.Win; Drop = $script:Pulse.Drop; Confirm = $script:Pulse.Confirm; Target = $script:Pulse.Target; LoQ = $script:Pulse.LoQ; HiQ = $script:Pulse.HiQ }
        $list = @()
        foreach ($it in $script:Pulse.Items) { $list += [ordered]@{ Code = $it.Code; On = $it.On; Strategy = $it.Strategy } }
        $o.Items = $list
        [System.IO.File]::WriteAllText($script:PulsePath, ($o | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}

function Load-Pulse {
    try {
        if (-not (Test-Path $script:PulsePath)) { return }
        $o = Get-Content $script:PulsePath -Raw | ConvertFrom-Json
        $script:Pulse.On = [bool]$o.On
        if ($o.Win) { $script:Pulse.Win = [double]$o.Win }
        if ($o.Drop) { $script:Pulse.Drop = [double]$o.Drop }
        if ($o.Confirm) { $script:Pulse.Confirm = [double]$o.Confirm }
        if ($o.Target) { $script:Pulse.Target = [double]$o.Target }
        if ($o.LoQ) { $script:Pulse.LoQ = [double]$o.LoQ }; if ($o.HiQ) { $script:Pulse.HiQ = [double]$o.HiQ }
        foreach ($x in @($o.Items)) {
            if ([string]::IsNullOrEmpty($x.Code)) { continue }
            $script:Pulse.Items += @{ Code = [string]$x.Code; On = [bool]$x.On; Strategy = $(if ($x.Strategy) { [string]$x.Strategy } else { 'pulse' }); Stage = 'IDLE'; Low = 0.0; High = 0.0; LowAt = (Get-Date); Entry = 0.0; TargetPx = 0.0; Msg = '待机' }
        }
    } catch { }
}

function Add-PulseItem([string]$code, [string]$strat = 'pulse') {
    $code = $code.Trim().ToUpper()
    if (-not $code.StartsWith('$')) { $code = '$' + $code }
    foreach ($it in $script:Pulse.Items) { if ($it.Code -eq $code) { return } }
    $script:Pulse.Items += @{ Code = $code; On = $true; Strategy = $strat; Stage = 'IDLE'; Low = 0.0; High = 0.0; LowAt = (Get-Date); Entry = 0.0; TargetPx = 0.0; Msg = '待机' }
    Save-Pulse
}

function Sync-PulseParams {
    $script:Pulse.Win = [Math]::Max(5, [double]$ui['txtPulseWin'].Text)
    $script:Pulse.Drop = [Math]::Max(0.2, [double]$ui['txtPulseDrop'].Text)
    $script:Pulse.Confirm = [Math]::Max(0.05, [double]$ui['txtPulseConfirm'].Text)
    $script:Pulse.Target = [Math]::Min(100, [Math]::Max(10, [double]$ui['txtPulseTarget'].Text))
    $script:Pulse.LoQ = [Math]::Max(1, [Math]::Min(49, [double]$ui['txtLoQ'].Text))
    $script:Pulse.HiQ = [Math]::Max(51, [Math]::Min(99, [double]$ui['txtHiQ'].Text))
    $script:Pulse.On = [bool]$ui['chkPulse'].IsChecked
    Save-Pulse
}

# 记录：连续两次同样信号只记一次
$script:PulseLastMsg = @{}

function Set-PulseMsg($it, [string]$msg) {
    $it.Msg = $msg
    if ($script:PulseLastMsg[$it.Code] -ne $msg) {
        $script:PulseLastMsg[$it.Code] = $msg
        Write-Log ('[脉冲] ' + $it.Code + ' · ' + $msg) 'trade'
    }
}

function Invoke-PulseOrder([string]$code, [string]$action) {
    try {
        $r = Invoke-TradeCore $code $action 'auto'
        if ($null -eq $r) { return $false }
        return ($r.status -eq 'done')
    } catch { return $false }
}


# ---------- 区间策略（低买高卖 + 高抛做空） ----------
function Get-RangeBands($hist, [string]$code) {
    $smp = Get-HistoryFor $code $hist
    if ($null -eq $smp -or $smp.Count -lt 120) { return $null }
    # 用全部原始采样（约 900 个，15 分钟）直接算分布，不分桶
    $arr = New-Object 'double[]' $smp.Count
    for ($i = 0; $i -lt $smp.Count; $i++) { $arr[$i] = [double]$smp[$i]['price'] }
    $sorted = @($arr | Sort-Object)
    $n = $sorted.Count
    $loQ = [double]$script:Pulse.LoQ / 100.0
    $hiQ = [double]$script:Pulse.HiQ / 100.0
    $lo = [double]$sorted[[int][Math]::Floor(($n - 1) * $loQ)]
    $hi = [double]$sorted[[int][Math]::Floor(($n - 1) * $hiQ)]
    if ($hi -le $lo * 1.005) { return $null }
    return @{ Lo = $lo; Hi = $hi; Mid = ($lo + $hi) / 2.0; Bars = $n }
}

function Run-RangeItem($it, $m, $hist) {
    $s = $m.stocks | Where-Object { $_.stockId -eq $it.Code } | Select-Object -First 1
    if ($null -eq $s) { Set-PulseMsg $it '标的不存在'; return }
    $px = [double]$s.price
    $rng = Get-RangeBands $hist $it.Code
    if ($null -eq $rng) { Set-PulseMsg $it '样本不足，等待'; return }
    $it.Low = $rng.Lo; $it.TargetPx = $rng.Hi
    $player = Get-Player $m
    $pos = Get-PositionOf $player $it.Code
    $hasLong = ($null -ne $pos -and $pos.Shares -gt 0)
    $hasShort = ($null -ne $pos -and $pos.Short -gt 0)

    if (-not $hasLong -and -not $hasShort) {
        if ($px -le $rng.Lo) {
            if ($player.BuyCd -gt 0.5) { Set-PulseMsg $it ('买入冷却 {0:N0}s' -f $player.BuyCd); return }
            if (Invoke-PulseOrder $it.Code 'buymax') {
                $it.Stage = 'HOLDING'
                Set-PulseMsg $it ('低吸 {0:N2} → 目标 {1:N2}' -f $px, $rng.Hi)
            } else { Set-PulseMsg $it '低吸失败' }
        } elseif ($px -ge $rng.Hi) {
            if ($player.ShortCd -gt 0.5) { Set-PulseMsg $it ('做空冷却 {0:N0}s' -f $player.ShortCd); return }
            if (Invoke-PulseOrder $it.Code 'shortmax') {
                $it.Stage = 'HOLDING'
                Set-PulseMsg $it ('高抛做空 {0:N2} → 目标 {1:N2}' -f $px, $rng.Lo)
            } else { Set-PulseMsg $it '做空失败' }
        } else {
            Set-PulseMsg $it ('区间 {0:N2}~{1:N2}（{2}个采样, P{3:N0}/P{4:N0}）· 现价 {5:N2}' -f $rng.Lo, $rng.Hi, $rng.Bars, $script:Pulse.LoQ, $script:Pulse.HiQ, $px)
        }
        return
    }

    if ($hasLong) {
        if ($px -ge $rng.Hi) {
            if (Invoke-PulseOrder $it.Code 'closemax') { $it.Stage = 'IDLE'; Set-PulseMsg $it ('平多到上沿 @ {0:N2}' -f $px) }
        } else { Set-PulseMsg $it ('持多 {0:N2} → 目标 {1:N2}' -f $px, $rng.Hi) }
        return
    }

    if ($hasShort) {
        if ($px -le $rng.Lo) {
            if (Invoke-PulseOrder $it.Code 'covermax') { $it.Stage = 'IDLE'; Set-PulseMsg $it ('补空到下沿 @ {0:N2}' -f $px) }
        } else { Set-PulseMsg $it ('持空 {0:N2} → 目标 {1:N2}' -f $px, $rng.Lo) }
    }
}

function Run-PulseStrategy {
    if (-not $script:Pulse.On) { return }
    if ($script:Pulse.Items.Count -eq 0) { return }
    $m = Read-Market; if ($null -eq $m) { return }
    $hist = $script:LastHistory

    foreach ($it in $script:Pulse.Items) {
        if (-not $it.On) { continue }
        $s = $m.stocks | Where-Object { $_.stockId -eq $it.Code } | Select-Object -First 1
        if ($null -eq $s) { Set-PulseMsg $it '标的不存在'; continue }
        $px = [double]$s.price
        if ($it.Strategy -eq 'range') { Run-RangeItem $it $m $hist; continue }
        $player = Get-Player $m
        $pos = Get-PositionOf $player $it.Code

        switch ($it.Stage) {
            'IDLE' {
                if ($null -ne $pos -and $pos.Shares -gt 0) {
                    # 已有持仓（比如手动买的），接管管理
                    $it.Stage = 'HOLDING'; $it.Entry = $pos.AvgPrice
                    $it.TargetPx = $pos.AvgPrice * 1.02
                    Set-PulseMsg $it ('接管持仓，均价 ' + (Fmt $pos.AvgPrice 2))
                    continue
                }
                $smp = Get-HistoryFor $it.Code $hist
                if ($null -eq $smp -or $smp.Count -lt 5) { continue }
                $lastMs = [long]$smp[$smp.Count - 1]['timeMs']
                $cut = $lastMs - [long]($script:Pulse.Win * 1000)
                $hi = 0.0
                foreach ($x in $smp) { if ([long]$x['timeMs'] -ge $cut) { $p = [double]$x['price']; if ($p -gt $hi) { $hi = $p } } }
                if ($hi -le 0) { continue }
                $dropPct = ($px / $hi - 1) * 100
                if ($dropPct -le (-1 * $script:Pulse.Drop)) {
                    $it.Stage = 'ARMED'; $it.Low = $px; $it.High = $hi; $it.LowAt = Get-Date; $it.TargetPx = 0.0
                    Set-PulseMsg $it ('脉冲 -{0:N2}%（高 {1:N2}）等反弹' -f [Math]::Abs($dropPct), $hi)
                } else {
                    Set-PulseMsg $it ('观察中 {0:+0.0;-0.0}%' -f $dropPct)
                }
            }
            'ARMED' {
                if ($px -lt $it.Low) { $it.Low = $px; $it.LowAt = Get-Date }
                $reb = ($px / $it.Low - 1) * 100
                if ($reb -ge $script:Pulse.Confirm) {
                    if ($player.BuyCd -gt 0.5) { Set-PulseMsg $it ('等买入冷却 {0:N0}s' -f $player.BuyCd); continue }
                    if ([double]$player.Cash -lt ($px * 2)) { Set-PulseMsg $it '现金不足'; continue }
                    if (Invoke-PulseOrder $it.Code 'buymax') {
                        $m2 = Read-Market
                        $p2 = Get-Player $m2
                        $pos2 = Get-PositionOf $p2 $it.Code
                        $it.Entry = if ($null -ne $pos2) { $pos2.AvgPrice } else { $px }
                        $it.TargetPx = $it.Low + ($it.High - $it.Low) * ($script:Pulse.Target / 100.0)
                        if ($it.TargetPx -le $it.Entry * 1.003) { $it.TargetPx = $it.Entry * 1.02 }
                        $it.Stage = 'HOLDING'
                        Set-PulseMsg $it ('买入 {0:N2} → 目标 {1:N2}' -f $it.Entry, $it.TargetPx)
                    } else {
                        Set-PulseMsg $it '买入失败/超时'
                    }
                } elseif (((Get-Date) - $it.LowAt).TotalSeconds -gt 120) {
                    $it.Stage = 'IDLE'
                    Set-PulseMsg $it '脉冲未确认，放弃'
                } else {
                    Set-PulseMsg $it ('反弹确认 {0:N2}%/{1:N2}%' -f $reb, $script:Pulse.Confirm)
                }
            }
            'HOLDING' {
                $holdSec = ((Get-Date) - $it.LowAt).TotalSeconds
                $hitTarget = ($px -ge $it.TargetPx)

                $timeout = ($holdSec -gt 1800)
                if ($hitTarget -or $timeout) {
                    $why = if ($hitTarget) { '达标' } else { '超时' }
                    if (Invoke-PulseOrder $it.Code 'closemax') {
                        $pnl = if ($it.Entry -gt 0) { ($px / $it.Entry - 1) * 100 } else { 0 }
                        $it.Stage = 'IDLE'; $it.Low = 0; $it.High = 0
                        Set-PulseMsg $it ('平仓 {0} {1:+0.00;-0.00}%' -f $why, $pnl)
                    } else {
                        Set-PulseMsg $it ('平仓失败（' + $why + '）')
                    }
                } else {
                    $cur = if ($it.Entry -gt 0) { ($px / $it.Entry - 1) * 100 } else { 0 }
                    Set-PulseMsg $it ('持仓 {0:+0.00;-0.00}% → 目标 {1:N2}' -f $cur, $it.TargetPx)
                }
            }
        }
    }
}

function Update-AutoPage($market) {
    if ($ui['pageAuto'].Visibility -ne 'Visible') { return }
    $rows = @()
    $onCnt = 0
    foreach ($it in $script:Pulse.Items) {
        if ($it.On) { $onCnt++ }
        $s = $market.stocks | Where-Object { $_.stockId -eq $it.Code } | Select-Object -First 1
        $px = if ($s) { [double]$s.price } else { 0 }
        $posTxt = '--'
        $p = Get-Player $market
        $pos = Get-PositionOf $p $it.Code
        if ($null -ne $pos) {
            if ($pos.Shares -gt 0) { $posTxt = '多 ' + (Fmt $pos.Shares 0) }
            elseif ($pos.Short -gt 0) { $posTxt = '空 ' + (Fmt $pos.Short 0) }
        }
        $stratTxt = if ($it.Strategy -eq 'range') { '区间' } else { '脉冲' }
        if ($it.Strategy -eq 'range' -and $null -ne $script:LastHistory) {
            $rgTmp = Get-RangeBands $script:LastHistory $it.Code
            if ($null -ne $rgTmp) { $it.Low = $rgTmp.Lo; $it.TargetPx = $rgTmp.Hi }
        }
        $stageTxt = switch ($it.Stage) { 'IDLE' { '观察' } 'ARMED' { '等反弹' } 'HOLDING' { '持仓' } default { $it.Stage } }
        $rows += [pscustomobject]@{
            Code = $it.Code
            Strat = $stratTxt
            On = if ($it.On) { '是' } else { '否' }
            Price = if ($px -gt 0) { (Fmt $px 2) } else { '--' }
            Stage = $stageTxt
            Pos = $posTxt
            Low = if ($it.Low -gt 0) { (Fmt $it.Low 2) } else { '--' }
            Target = if ($it.TargetPx -gt 0) { (Fmt $it.TargetPx 2) } else { '--' }
            Msg = $it.Msg
        }
    }
    $ui['dgAuto'].ItemsSource = $rows
    $ui['lblPulseCount'].Text = ('{0} 个品种 · 启用 {1}' -f $rows.Count, $onCnt)
    $ui['lblPulseState'].Text = if ($script:Pulse.On) { '运行中' } else { '已停止' }
    $ui['lblPulseState'].Foreground = if ($script:Pulse.On) { $bUp } else { $bMuted }
    $ui['lblEffParams'].Text = ('生效参数：观察 {0:N0}s · 跌幅 {1:N2}% · 确认 {2:N2}% · 回补 {3:N0}% · 下轨 P{4:N0} · 上轨 P{5:N0}   （改动后点一下别处即生效）' -f $script:Pulse.Win, $script:Pulse.Drop, $script:Pulse.Confirm, $script:Pulse.Target, $script:Pulse.LoQ, $script:Pulse.HiQ)
}


# ---------------- 交易明细 ----------------
$script:TradesPath = Join-Path $script:Root 'trades.json'
$script:Trades = New-Object System.Collections.Generic.List[object]

function Load-Trades {
    try {
        if (-not (Test-Path $script:TradesPath)) { return }
        $raw = [System.IO.File]::ReadAllText($script:TradesPath, [System.Text.Encoding]::UTF8)
        $arr = $raw | ConvertFrom-Json
        foreach ($x in @($arr)) { $script:Trades.Add($x) }
    } catch { }
}

function Save-Trades {
    try {
        $arr = @($script:Trades | Select-Object -Last 500)
        [System.IO.File]::WriteAllText($script:TradesPath, ($arr | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}

function Add-Trade($code, [string]$action, $posB, $posA, [double]$pxRef, [string]$src, [double]$avgB, [double]$avgA) {
    $side = '买入'
    $qty = 0.0
    $pnl = 0.0
    $hasPnl = $false
    $sB = if ($null -ne $posB) { [double]$posB.Shares } else { 0 }
    $hB = if ($null -ne $posB) { [double]$posB.Short } else { 0 }
    $sA = if ($null -ne $posA) { [double]$posA.Shares } else { 0 }
    $hA = if ($null -ne $posA) { [double]$posA.Short } else { 0 }

    if ($action -like 'buy*') {
        $side = '买入'
        $qty = $sA - $sB
    } elseif ($action -like 'short*') {
        $side = '做空'
        $qty = $hA - $hB
    } else {
        $side = '平仓'
        if ($sA -lt $sB) {
            $qty = $sB - $sA
            if ($avgB -gt 0) { $pnl = ($pxRef - $avgB) * $qty; $hasPnl = $true }
        } elseif ($hA -lt $hB) {
            $qty = $hB - $hA
            if ($avgB -gt 0) { $pnl = ($avgB - $pxRef) * $qty; $hasPnl = $true }
        } else {
            $qty = $sB + $hB
        }
    }
    if ($qty -le 0.0000001) { return }

    $px = if ($action -like 'buy*' -and $avgA -gt 0) { $avgA } else { $pxRef }
    if ($px -le 0) { $px = $pxRef }
    $amt = $qty * $px

    $rec = [pscustomobject]@{
        Time = (Get-Date -Format 'MM-dd HH:mm:ss')
        ts = [DateTimeOffset]::Now.ToUnixTimeMilliseconds()
        Code = $code
        Side = $side
        Qty = [double]$qty
        Price = [double]$px
        Amount = [double]$amt
        Pnl = if ($hasPnl) { [double]$pnl } else { 0.0 }
        HasPnl = $hasPnl
        Src = $src
        Action = $action
    }
    $script:Trades.Add($rec)
    if ($script:Trades.Count -gt 500) { $script:Trades.RemoveAt(0) }
    Save-Trades
}

# 统一的下单入口：自动记录成交
function Invoke-TradeCore([string]$code, [string]$action, [string]$src) {
    $script:SuppressUntil[$code] = (Get-Date).AddSeconds(6)
    $mB = Read-Market
    $pB = Get-Player $mB
    $posB = Get-PositionOf $pB $code
    $pxRef = 0.0
    $st = $mB.stocks | Where-Object { $_.stockId -eq $code } | Select-Object -First 1
    if ($null -ne $st) { $pxRef = [double]$st.price }
    $avgB = 0.0
    if ($null -ne $posB) { if ($posB.Shares -gt 0) { $avgB = $posB.AvgPrice } elseif ($posB.Short -gt 0) { $avgB = $posB.AvgShort } }

    [void](Send-TradeCommand $code $action 100)
    $r = Wait-TradeResult $code $action 4000
    if ($null -eq $r) { return $null }

    if ($r.status -eq 'done') {
        $mA = Read-Market
        $pA = Get-Player $mA
        $posA = Get-PositionOf $pA $code
        $avgA = 0.0
        if ($null -ne $posA) { if ($posA.Shares -gt 0) { $avgA = $posA.AvgPrice } elseif ($posA.Short -gt 0) { $avgA = $posA.AvgShort } }
        try { Add-Trade $code $action $posB $posA $pxRef $src $avgB $avgA } catch { }
    }
    return $r
}


# ---------- 持仓快照差分：捕捉所有成交（含外部/游戏自带自动交易） ----------
$script:PosSnap = @{}
$script:SuppressUntil = @{}

function Get-PosMap($m) {
    $map = @{}
    $p = Get-Player $m
    if ($null -eq $p) { return $map }
    foreach ($pos in $p.Positions) {
        $map[[string]$pos.stockId] = @{ sh = [double]$pos.sharesOwned; hk = [double]$pos.sharesShorted; avg = [double]$pos.averageBuyPrice; avgs = [double]$pos.averageShortPrice }
    }
    return $map
}

function Track-Positions($m) {
    if ($null -eq $m) { return }
    $cur = Get-PosMap $m
    $codes = @($script:PosSnap.Keys) + @($cur.Keys) | Sort-Object -Unique
    foreach ($code in $codes) {
        $a0 = $script:PosSnap[$code]
        $b0 = $cur[$code]
        $shA = if ($null -ne $a0) { $a0.sh } else { 0.0 }
        $hkA = if ($null -ne $a0) { $a0.hk } else { 0.0 }
        $shB = if ($null -ne $b0) { $b0.sh } else { 0.0 }
        $hkB = if ($null -ne $b0) { $b0.hk } else { 0.0 }
        if ([Math]::Abs($shB - $shA) -lt 0.5 -and [Math]::Abs($hkB - $hkA) -lt 0.5) { continue }
        $sup = $script:SuppressUntil[$code]
        if ($null -ne $sup -and (Get-Date) -lt $sup) { continue }
        $st = $m.stocks | Where-Object { $_.stockId -eq $code } | Select-Object -First 1
        $px = if ($st) { [double]$st.price } else { 0 }
        $dSh = $shB - $shA
        $dHk = $hkB - $hkA
        $side = ""
        $qty = 0.0
        $pnl = 0.0; $hasPnl = $false
        if ($dSh -gt 0.5) { $side = "买入"; $qty = $dSh }
        elseif ($dSh -lt -0.5) { $side = "卖出"; $qty = -$dSh; if ($null -ne $a0 -and $a0.avg -gt 0) { $pnl = ($px - $a0.avg) * $qty; $hasPnl = $true } }
        elseif ($dHk -gt 0.5) { $side = "做空"; $qty = $dHk }
        elseif ($dHk -lt -0.5) { $side = "平空"; $qty = -$dHk; if ($null -ne $a0 -and $a0.avgs -gt 0) { $pnl = ($a0.avgs - $px) * $qty; $hasPnl = $true } }
        if ($qty -gt 0.5) {
            $rec = [pscustomobject]@{
                Time = (Get-Date -Format "MM-dd HH:mm:ss")
                ts = [DateTimeOffset]::Now.ToUnixTimeMilliseconds()
                Code = $code
                Side = $side
                Qty = [double]$qty
                Price = [double]$px
                Amount = [double]($qty * $px)
                Pnl = [double]$pnl
                HasPnl = $hasPnl
                Src = "外部"
                Action = "position-diff"
            }
            $script:Trades.Add($rec)
            if ($script:Trades.Count -gt 500) { $script:Trades.RemoveAt(0) }
            Save-Trades
            Write-Log ("[外部成交] " + $code + " " + $side + " " + [Math]::Round($qty) + " @ " + [Math]::Round($px, 2)) "trade"
        }
    }
    $script:PosSnap = $cur
}

function Update-TradesPage {
    $showFull = ($ui['pageTrades'].Visibility -eq 'Visible')
    $showHome = ($ui['pageTrade'].Visibility -eq 'Visible')
    if (-not $showFull -and -not $showHome) { return }
    $rows = @()
    $total = 0.0; $amt = 0.0; $wins = 0; $losses = 0; $today = 0
    $todayStr = (Get-Date -Format 'MM-dd')
    for ($i = $script:Trades.Count - 1; $i -ge 0; $i--) {
        $x = $script:Trades[$i]
        $amt += [double]$x.Amount
        if ($x.HasPnl) {
            $total += [double]$x.Pnl
            if ([double]$x.Pnl -ge 0) { $wins++ } else { $losses++ }
        }
        if ([string]$x.Time -like "$todayStr*") { $today++ }
        $sideBrush = switch ($x.Side) { '买入' { $bUp } '做空' { $bDown } default { Brush '#5f9bff' } }
        $pnlTxt = '--'
        $pnlBrush = $bMuted
        if ($x.HasPnl) {
            $pnlTxt = ('{0}{1:N0}' -f $(if ([double]$x.Pnl -ge 0) { '+' } else { '-' }), [Math]::Abs([double]$x.Pnl))
            $pnlBrush = if ([double]$x.Pnl -ge 0) { $bUp } else { $bDown }
        }
        $rows += [pscustomobject]@{
            Time = $x.Time
            Code = $x.Code
            Side = $x.Side
            SideBrush = $sideBrush
            Qty = ('{0:N0}' -f [double]$x.Qty)
            Price = ('{0:N2}' -f [double]$x.Price)
            Amount = ('{0:N0}' -f [double]$x.Amount)
            Pnl = $pnlTxt
            PnlBrush = $pnlBrush
            Src = $(switch ([string]$x.Src) { 'button' { '手动' } 'auto' { '策略' } '外部' { '外部' } default { [string]$x.Src } })
        }
        if ($rows.Count -ge 400) { break }
    }
    if ($showHome) {
        $ui['dgTradesHome'].ItemsSource = @($rows | Select-Object -First 12)
        $ui['lblHomeTrades'].Text = ('共 {0} 笔 · 显示最近 12 笔' -f $script:Trades.Count)
    }
    if (-not $showFull) { return }
    $ui['dgTrades'].ItemsSource = $rows
    $ui['lblTrCount'].Text = [string]$script:Trades.Count
    $ui['lblTrToday'].Text = ('今日 {0} 笔' -f $today)
    $ui['lblTrPnl'].Text = ('{0}{1:N0}' -f $(if ($total -ge 0) { '+' } else { '-' }), [Math]::Abs($total))
    $ui['lblTrPnl'].Foreground = if ($total -ge 0) { $bUp } else { $bDown }
    $ui['lblTrAmt'].Text = (Fmt $amt 0)
    $n = $wins + $losses
    if ($n -gt 0) {
        $ui['lblTrWin'].Text = ('{0:N0}%' -f ($wins / $n * 100))
        $ui['lblTrWin'].Foreground = if ($wins -ge $losses) { $bUp } else { $bDown }
        $ui['lblTrWinSub'].Text = ('{0} 胜 / {1} 负' -f $wins, $losses)
    } else {
        $ui['lblTrWin'].Text = '--'
        $ui['lblTrWinSub'].Text = '暂无平仓'
    }
    $ui['lblTrHint'].Text = ('记录 {0} 条 · 最近 400 条显示' -f $script:Trades.Count)
}


# ---------------- 主刷新 ----------------


function Refresh {
    $swRefresh = [System.Diagnostics.Stopwatch]::StartNew()
    $m = Read-Market
    if ($null -eq $m -or $null -eq $m.player) {
        $ui['dotConn'].Fill = $bDown
        $ui['lblConn'].Text = '未连接'
        $ui['lblStatus'].Text = '找不到 mods/export/market.json —— 请确认游戏已开启 modSupport 并进入主界面'
        return
    }
    $ui['dotConn'].Fill = $bUp
    $ui['lblConn'].Text = '已连接'

    # 按钮可用性贴合游戏规则：有持仓才能卖/平，有现金才能买，持有空单时不能买
    $p0 = Get-Player $m
    $pos0 = Get-PositionOf $p0 $script:SelCode
    $hasLong = ($null -ne $pos0 -and $pos0.Shares -gt 0)
    $hasShort = ($null -ne $pos0 -and $pos0.Short -gt 0)
    $hasCash = ($null -ne $p0 -and $p0.Cash -gt 1)
    $buyCd = if ($null -ne $p0) { [double]$p0.BuyCd } else { 0 }
    $shortCd = if ($null -ne $p0) { [double]$p0.ShortCd } else { 0 }

    # 按钮副标题：就绪显示快捷键，冷却中高亮倒计时
    if ($buyCd -gt 0.5) {
        $script:btnBuyTxt.Sub.Text = ('CD {0:N0}s' -f [Math]::Ceiling($buyCd))
        $script:btnBuyTxt.Sub.Foreground = (Brush '#ffcc55')
        $script:btnBuyTxt.Sub.FontSize = 13.5
        $script:btnBuyTxt.Sub.FontWeight = 'Bold'
        $ui['btnBuy'].Background = (Brush '#5a4410')
    } else {
        $script:btnBuyTxt.Sub.Text = '8 · 就绪'
        $script:btnBuyTxt.Sub.Foreground = (Brush '#cfe9d6')
        $script:btnBuyTxt.Sub.FontSize = 11.5
        $script:btnBuyTxt.Sub.FontWeight = 'Normal'
        $ui['btnBuy'].Background = (Brush '#1e7a4c')
    }
    if ($shortCd -gt 0.5) {
        $script:btnSellTxt.Sub.Text = ('CD {0:N0}s' -f [Math]::Ceiling($shortCd))
        $script:btnSellTxt.Sub.Foreground = (Brush '#ffcc55')
        $script:btnSellTxt.Sub.FontSize = 13.5
        $script:btnSellTxt.Sub.FontWeight = 'Bold'
        $ui['btnSell'].Background = (Brush '#5a1f1f')
    } else {
        $script:btnSellTxt.Sub.Text = '2 · 就绪'
        $script:btnSellTxt.Sub.Foreground = (Brush '#f3d2d2')
        $script:btnSellTxt.Sub.FontSize = 11.5
        $script:btnSellTxt.Sub.FontWeight = 'Normal'
        $ui['btnSell'].Background = (Brush '#8c2f2f')
    }
    if ($null -ne $script:btnCloseTxt) { $script:btnCloseTxt.Sub.Text = '0 · 无冷却' }


    $ui['btnBuy'].IsEnabled = ((-not $hasShort) -and $hasCash -and ($buyCd -le 0.5))
    $ui['btnSell'].IsEnabled = ((-not $hasLong) -and $hasCash -and ($shortCd -le 0.5))
    $ui['btnClose'].IsEnabled = ($hasLong -or $hasShort)
    $ui['btnBuy'].ToolTip = ('买入冷却剩余 {0:N0} 秒' -f [Math]::Ceiling($buyCd))
    $ui['btnSell'].ToolTip = ('做空冷却剩余 {0:N0} 秒' -f [Math]::Ceiling($shortCd))

    $szNow = Get-SizePercent
    $ui['lblSizeHint'].Text = if ($szNow.mode -eq 'max') { '最大' } else { ('{0}%' -f $szNow.pct) }

    if (((Get-Date) - $script:LastHistoryAt).TotalMilliseconds -gt 2500) {
        $swH = [System.Diagnostics.Stopwatch]::StartNew()
        $script:LastHistory = Read-HistoryFast
        $swH.Stop()
        $script:MsHist = $swH.Elapsed.TotalMilliseconds
        $script:LastHistoryAt = Get-Date
    }
    $swM = [System.Diagnostics.Stopwatch]::StartNew()
    Update-Market $m $script:LastHistory
    $swM.Stop()
    $swC = [System.Diagnostics.Stopwatch]::StartNew()
    Update-Panel $m $script:LastHistory
    Update-Pages $m $script:LastHistory
    Update-AutoPage $m
    Update-TradesPage
    $swC.Stop()
    $script:MsMarket = $swM.Elapsed.TotalMilliseconds
    $script:MsChart = $swC.Elapsed.TotalMilliseconds

    $swRefresh.Stop()
    $script:RefreshMs = $swRefresh.Elapsed.TotalMilliseconds
    $ui['lblStatus'].Text = ('数据源 mods/export · 刷新 {0:N0}ms (行情 {1:N0} + 图表 {2:N0} + 解析 {5:N0}) · 自动交易 {3} · {4:HH:mm:ss}' -f $script:RefreshMs, $script:MsMarket, $script:MsChart, $(if ($ui['chkAuto'].IsChecked) { '运行中' } else { '停止' }), (Get-Date), $script:MsHist)
}

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(400)
$timer.Add_Tick({
    try { Refresh } catch {
        Write-Log ('刷新异常: ' + $_.Exception.Message) 'error'
        try { [System.IO.File]::AppendAllText((Join-Path $script:Root 'refresh-error.log'), ($_.Exception.Message + "`n" + $_.ScriptStackTrace + "`n`n"), (New-Object System.Text.UTF8Encoding($true))) } catch { }
    }
})
$timer.Start()

$tickTimer = New-Object System.Windows.Threading.DispatcherTimer
$tickTimer.Interval = [TimeSpan]::FromMilliseconds(40)
$tickTimer.Add_Tick({
    $tb = $ui['tickTxt']; $cv = $ui['cvsTicker']
    if (-not $script:TickerRunning) { return }
    $w = $cv.ActualWidth; if ($w -lt 10) { return }
    $x = [double]$tb.GetValue([System.Windows.Controls.Canvas]::LeftProperty)
    $x -= 2.2
    if ($x -le 0) {
        [System.Windows.Controls.Canvas]::SetLeft($tb, 0)
        $script:TickerRunning = $false
        return
    }
    [System.Windows.Controls.Canvas]::SetLeft($tb, $x)
})
$tickTimer.Start()

$autoTimer = New-Object System.Windows.Threading.DispatcherTimer
$autoTimer.Interval = [TimeSpan]::FromMilliseconds(1000)
$autoTimer.Add_Tick({ try { Run-AutoTrade } catch { Write-Log ('自动交易异常: ' + $_.Exception.Message) 'error' }; try { Run-PulseStrategy } catch { Write-Log ('脉冲策略异常: ' + $_.Exception.Message) 'error' } })
$autoTimer.Start()

$win.Add_Closed({
    $timer.Stop()
    $autoTimer.Stop()
    try { $pwin.Close() } catch { }
})

Write-Log '行情终端已启动 · 数据源 mods/export' 'info'
Add-Detail '终端已启动，数据源 mods/export'
if (-not (Test-ModsReady)) {
    Write-Log '未检测到 mods 导出文件：请在游戏设置文件里把 modSupport 设为 true 并重启游戏' 'error'
}
if ($AutoStart) { $ui['chkAuto'].IsChecked = $true }

$win.ShowDialog() | Out-Null
