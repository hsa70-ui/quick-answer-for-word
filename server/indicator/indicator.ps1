# Tiny status dot for the bottom-right corner of the primary screen.
# Started hidden by the Node server; reads JSON lines on stdin:
#   {"inFlight": <n>, "failure": "<short reason>"|null}
# Shows a small pulsing dot while inFlight > 0 (with a count when > 1),
# turns red for ~6 s on failure (reason as tooltip), hidden otherwise.
# Never takes focus: WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT,
# ShowActivated=false, not in taskbar / Alt-Tab. Exits when stdin closes or
# the parent process exits.
param([int]$ParentPid = 0)

$ErrorActionPreference = 'Stop'
try { [Console]::InputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

Add-Type -Namespace Native -Name Win32 -MemberDefinition @'
[DllImport("user32.dll", EntryPoint="GetWindowLongPtrW")] public static extern IntPtr GetWindowLongPtr(IntPtr hWnd, int nIndex);
[DllImport("user32.dll", EntryPoint="SetWindowLongPtrW")] public static extern IntPtr SetWindowLongPtr(IntPtr hWnd, int nIndex, IntPtr dwNewLong);
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
[DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
'@

$GWL_EXSTYLE      = -20
$WS_EX_TRANSPARENT = 0x00000020
$WS_EX_TOOLWINDOW  = 0x00000080
$WS_EX_TOPMOST     = 0x00000008
$WS_EX_LAYERED     = 0x00080000
$WS_EX_NOACTIVATE  = 0x08000000
$SW_HIDE = 0
$SW_SHOWNOACTIVATE = 4
$HWND_TOPMOST = [IntPtr](-1)
$SWP_NOSIZE = 0x0001; $SWP_NOMOVE = 0x0002; $SWP_NOACTIVATE = 0x0010

$busyColor  = [Windows.Media.Color]::FromRgb(0x3B, 0x82, 0xF6)
$errorColor = [Windows.Media.Color]::FromRgb(0xE5, 0x48, 0x4D)

$win = New-Object Windows.Window
$win.Title = 'WordAnswerIndicator'
$win.WindowStyle = 'None'
$win.ResizeMode = 'NoResize'
$win.AllowsTransparency = $true
$win.Background = [Windows.Media.Brushes]::Transparent
$win.Topmost = $true
$win.ShowInTaskbar = $false
$win.ShowActivated = $false
$win.Focusable = $false
$win.SizeToContent = 'Manual'
$win.Width = 30; $win.Height = 14

$pill = New-Object Windows.Controls.Border
$pill.CornerRadius = New-Object Windows.CornerRadius(7)
$pill.Height = 12
$pill.MinWidth = 12
$pill.HorizontalAlignment = 'Right'
$pill.VerticalAlignment = 'Center'
$brush = New-Object Windows.Media.SolidColorBrush($busyColor)
$pill.Background = $brush
$label = New-Object Windows.Controls.TextBlock
$label.FontSize = 9
$label.FontWeight = 'SemiBold'
$label.Foreground = [Windows.Media.Brushes]::White
$label.HorizontalAlignment = 'Center'
$label.VerticalAlignment = 'Center'
$label.Margin = New-Object Windows.Thickness(4, -1, 4, 0)
$pill.Child = $label
$win.Content = $pill

$pulse = New-Object Windows.Media.Animation.DoubleAnimation(1.0, 0.35, (New-Object Windows.Duration([TimeSpan]::FromMilliseconds(900))))
$pulse.AutoReverse = $true
$pulse.RepeatBehavior = [Windows.Media.Animation.RepeatBehavior]::Forever

# Create the HWND without showing, then set the no-activate styles.
$helper = New-Object Windows.Interop.WindowInteropHelper($win)
$hwnd = $helper.EnsureHandle()
$baseEx = $WS_EX_NOACTIVATE -bor $WS_EX_TOOLWINDOW -bor $WS_EX_TOPMOST -bor $WS_EX_LAYERED
function Set-ExStyle([bool]$clickThrough) {
  $ex = [Native.Win32]::GetWindowLongPtr($hwnd, $GWL_EXSTYLE).ToInt64() -bor $baseEx
  if ($clickThrough) { $ex = $ex -bor $WS_EX_TRANSPARENT } else { $ex = $ex -band (-bnot $WS_EX_TRANSPARENT) }
  [void][Native.Win32]::SetWindowLongPtr($hwnd, $GWL_EXSTYLE, [IntPtr]$ex)
}
Set-ExStyle $true

function Set-Position {
  $wa = [Windows.SystemParameters]::WorkArea
  $win.Left = $wa.Right - $win.Width - 10
  $win.Top = $wa.Bottom - $win.Height - 10
}

$state = @{ inFlight = 0; errorUntil = [DateTime]::MinValue; reason = ''; visible = $false; mode = '' }

function Render {
  $now = [DateTime]::UtcNow
  $mode = 'hidden'
  if ($now -lt $state.errorUntil) { $mode = 'error' } elseif ($state.inFlight -gt 0) { $mode = 'busy' }

  if ($mode -eq 'hidden') {
    if ($state.visible) { $win.Hide(); $state.visible = $false }
    $pill.BeginAnimation([Windows.UIElement]::OpacityProperty, $null)
    $state.mode = 'hidden'
    return
  }

  if ($state.inFlight -gt 1) { $label.Text = [string]$state.inFlight; $label.Visibility = 'Visible' }
  else { $label.Text = ''; $label.Visibility = 'Collapsed' }

  if ($mode -ne $state.mode) {
    if ($mode -eq 'error') {
      $brush.Color = $errorColor
      $pill.BeginAnimation([Windows.UIElement]::OpacityProperty, $null)
      $pill.Opacity = 1.0
      $pill.ToolTip = $state.reason
      Set-ExStyle $false   # hoverable for the tooltip; still never activates
    } else {
      $brush.Color = $busyColor
      $pill.ToolTip = $null
      $pill.BeginAnimation([Windows.UIElement]::OpacityProperty, $pulse)
      Set-ExStyle $true    # click-through while busy
    }
    $state.mode = $mode
  }

  if (-not $state.visible) {
    Set-Position
    $win.Show()   # ShowActivated=false -> SW_SHOWNA, never activates
    Set-ExStyle ($state.mode -ne 'error')
    [void][Native.Win32]::SetWindowPos($hwnd, $HWND_TOPMOST, 0, 0, 0, 0, ($SWP_NOSIZE -bor $SWP_NOMOVE -bor $SWP_NOACTIVATE))
    $state.visible = $true
  }
}

function Apply-Line([string]$line) {
  try { $msg = $line | ConvertFrom-Json } catch { return }
  if ($null -ne $msg.inFlight) { $state.inFlight = [int]$msg.inFlight }
  if ($msg.failure) {
    $state.reason = [string]$msg.failure
    $state.errorUntil = [DateTime]::UtcNow.AddSeconds(6)
    $state.mode = ''   # force restyle
  }
  Render
}

# Note: [Console]::In.ReadLineAsync() completes synchronously on .NET Framework
# (it would block the UI thread), so read the raw stdin stream instead, whose
# async reads run off the UI thread.
$stdin = New-Object IO.StreamReader([Console]::OpenStandardInput(), (New-Object Text.UTF8Encoding($false)))
$pending = $stdin.ReadLineAsync()

$timer = New-Object Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(100)
$script:ticks = 0
$timer.Add_Tick({
  try {
    $script:ticks++
    while ($pending.IsCompleted) {
      $line = $null
      if (-not $pending.IsFaulted) { $line = $pending.Result }
      if ($null -eq $line) { $timer.Stop(); $win.Close(); return }
      Apply-Line $line
      $pending = $stdin.ReadLineAsync()
      Set-Variable -Name pending -Value $pending -Scope Script
    }
    Render   # expire the red state
    if ($ParentPid -gt 0 -and ($script:ticks % 20) -eq 0 -and -not (Get-Process -Id $ParentPid -ErrorAction SilentlyContinue)) { $timer.Stop(); $win.Close() }
  } catch {
    $timer.Stop(); $win.Close()
  }
})
$timer.Start()

$app = New-Object Windows.Application
$app.ShutdownMode = 'OnExplicitShutdown'
$win.Add_Closed({ $app.Shutdown() })
[void]$app.Run()
