# A real PowerPoint slide show, pressed by a script, in a window behind the user's own windows.
# rehearse.py calls this; it also runs alone:
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File show.ps1 -Deck C:\x\deck.pptx -Presses "2:next;5:next;7:prev;9:goto=3;14:end"
#              [-Log show.log] [-Video show.mkv] [-Meter sound.csv] [-First 4 -Last 9] [-FullScreen] [-Yield]
#
# -Presses  when:action;when:action ...
#           when   = seconds from the start (2.5), or a state and how long after it came (3/1+0.8 = slide 3,
#                    after its 1st press, 0.8 s later). If the state does not come within -Wait s, the show stops.
#           action = next | prev | goto=<slide> | click=<x>,<y> | end
#           next is what a remote or the keyboard sends. click is a mouse click at a point of the window, in
#           fractions, posted to PowerPoint (the real cursor stays put): only with -FullScreen, a show in a
#           window ignores the mouse
# -Log      one line per change: "<s> slide <n> click <k>", and ">> <action>" for every press. "<k>~": counted by
#           this script, because PowerPoint answers -1 for some steps that begin with a clip or a sound
# -Video    records only the show's window (needs ffmpeg 8 or newer: its gfxcapture source)
# -Meter    PowerPoint's own sound level every 10 ms (time,peak), read from Windows: nothing has to be audible
# -FullScreen is refused while somebody uses the computer; -Yield stops the show when they come back
# The deck opens read-only. PowerPoint is closed at the end only if no PowerPoint that a person started was running
# (theirs stays open, even with no presentation in it) and nothing is open in it.
# ASCII only: Windows PowerShell reads a script without a BOM in the system code page.
param([Parameter(Mandatory = $true)][string]$Deck, [string]$Presses = '', [string]$Log = '', [string]$Video = '', [string]$Meter = '',
      [int]$Width = 1296, [int]$Height = 759, [int]$First = 1, [int]$Last = 0, [string]$Encoder = 'h264_nvenc',
      [double]$Wait = 30, [switch]$FullScreen, [switch]$Front, [switch]$Yield)
$ErrorActionPreference = 'Stop'
Add-Type @'
using System; using System.Collections.Generic; using System.Diagnostics; using System.Globalization;
using System.Runtime.InteropServices; using System.Text; using System.Threading;

public static class Win {
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr a, int x, int y, int cx, int cy, uint f);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [StructLayout(LayoutKind.Sequential)] struct LastInput { public uint size; public uint time; }
  [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LastInput l);
  delegate bool Each(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(Each f, IntPtr l);
  public static double Idle() {
    LastInput l = new LastInput(); l.size = 8; GetLastInputInfo(ref l);
    return (unchecked((uint)Environment.TickCount) - l.time) / 1000.0;
  }
  public static uint Pid(IntPtr h) { uint p; GetWindowThreadProcessId(h, out p); return p; }
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, Each f, IntPtr l);
  [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr h, out Box b);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [StructLayout(LayoutKind.Sequential)] struct Box { public int l, t, r, b; }
  public static string Click(IntPtr top, double x, double y) {    // on the largest pane of the show's window
    IntPtr at = top; Box b; GetClientRect(top, out b); long best = -1;
    EnumChildWindows(top, delegate(IntPtr h, IntPtr l) {
      StringBuilder c = new StringBuilder(200); GetClassName(h, c, 200); Box k; GetClientRect(h, out k);
      if ((c.ToString() == "mdiClass" || c.ToString() == "paneClassDC") && IsWindowVisible(h) && (long)k.r * k.b > best) { best = (long)k.r * k.b; at = h; b = k; }
      return true; }, IntPtr.Zero);
    IntPtr pos = (IntPtr)(((int)(b.b * y) << 16) | (int)(b.r * x));
    PostMessage(at, 0x200, IntPtr.Zero, pos); PostMessage(at, 0x201, (IntPtr)1, pos); Thread.Sleep(40); PostMessage(at, 0x202, IntPtr.Zero, pos);
    StringBuilder n = new StringBuilder(200); GetClassName(at, n, 200); return n + " " + b.r + "x" + b.b;
  }
  public static List<string> Of(string exe) {                    // "handle|class" of every visible window of a program
    List<string> found = new List<string>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      try {
        if (IsWindowVisible(h) && Process.GetProcessById((int)Pid(h)).ProcessName.ToLower() == exe) {
          StringBuilder c = new StringBuilder(200); GetClassName(h, c, 200); found.Add(h.ToInt64() + "|" + c);
        }
      } catch {}
      return true; }, IntPtr.Zero);
    return found;
  }
}

[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IMessageFilter { [PreserveSig] int HandleInComingCall(int type, IntPtr task, int ticks, IntPtr info); [PreserveSig] int RetryRejectedCall(IntPtr task, int ticks, int why); [PreserveSig] int MessagePending(IntPtr task, int ticks, int type); }
public class Patience : IMessageFilter {                         // PowerPoint refuses calls while it loads media: ask again instead of failing
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IMessageFilter f, out IMessageFilter old);
  public static void On() { IMessageFilter old; CoRegisterMessageFilter(new Patience(), out old); }
  int IMessageFilter.HandleInComingCall(int type, IntPtr task, int ticks, IntPtr info) { return 0; }
  int IMessageFilter.RetryRejectedCall(IntPtr task, int ticks, int why) { return ticks < 60000 ? 100 : -1; }
  int IMessageFilter.MessagePending(IntPtr task, int ticks, int type) { return 2; }
}

[ComImport, Guid("BCDE0395-E52F-467C-8E3D-C4579291692E")] class DeviceEnumerator {}
[ComImport, Guid("A95664D2-9614-4F35-A746-DE8DB63617E6"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IDeviceEnumerator { [PreserveSig] int EnumAudioEndpoints(int flow, int mask, out IntPtr list); [PreserveSig] int GetDefaultAudioEndpoint(int flow, int role, out IDevice device); }
[ComImport, Guid("D666063F-1587-4E43-81F1-B948E807363F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IDevice { [PreserveSig] int Activate(ref Guid id, int context, IntPtr p, [MarshalAs(UnmanagedType.IUnknown)] out object o); }
[ComImport, Guid("77AA99A0-1BD6-484F-8BC7-2C654C9A9B6F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ISessionManager { [PreserveSig] int Control(IntPtr g, int f, out IntPtr c); [PreserveSig] int Volume(IntPtr g, int f, out IntPtr v); [PreserveSig] int GetSessionEnumerator(out ISessionList e); }
[ComImport, Guid("E2F5BB11-0570-40CA-ACDD-3AA01277DEE8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ISessionList { [PreserveSig] int GetCount(out int n); [PreserveSig] int GetSession(int i, [MarshalAs(UnmanagedType.IUnknown)] out object s); }
[ComImport, Guid("BFB7FF88-7239-4FC9-8FA2-07C950BE9C6D"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface ISession {
  [PreserveSig] int GetState(out int s); [PreserveSig] int a1(out IntPtr p); [PreserveSig] int a2(IntPtr p, IntPtr c); [PreserveSig] int a3(out IntPtr p);
  [PreserveSig] int a4(IntPtr p, IntPtr c); [PreserveSig] int a5(out Guid g); [PreserveSig] int a6(ref Guid g, IntPtr c); [PreserveSig] int a7(IntPtr n);
  [PreserveSig] int a8(IntPtr n); [PreserveSig] int a9(out IntPtr p); [PreserveSig] int a10(out IntPtr p); [PreserveSig] int GetProcessId(out uint pid);
}
[ComImport, Guid("C02216F6-8C67-4B5B-9D00-D008E73E0064"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IMeter { [PreserveSig] int GetPeakValue(out float p); }

public static class SoundMeter {                                  // the level of one program's sound, before the mixer's volume
  static Thread worker; static volatile bool on; static List<string> rows; static Stopwatch clock;
  public static void Start(uint pid, Stopwatch sw) {
    rows = new List<string>(); clock = sw; on = true;
    worker = new Thread(delegate() { Run(pid); }); worker.IsBackground = true; worker.Start();
  }
  static void Run(uint pid) {
    List<IMeter> meters = new List<IMeter>(); double looked = -1;
    while (on) {
      double t = clock.Elapsed.TotalSeconds;
      if (t - looked > (meters.Count == 0 ? 0.05 : 1.0)) { looked = t; try { meters = Find(pid); } catch {} }
      float sum = 0;
      foreach (IMeter m in meters) { float p; if (m.GetPeakValue(out p) == 0) sum += p; }
      rows.Add(t.ToString("F3", CultureInfo.InvariantCulture) + "," + sum.ToString("G6", CultureInfo.InvariantCulture));
      Thread.Sleep(8);
    }
  }
  static List<IMeter> Find(uint pid) {
    List<IMeter> found = new List<IMeter>();
    IDevice d; ((IDeviceEnumerator)new DeviceEnumerator()).GetDefaultAudioEndpoint(0, 1, out d);
    Guid g = typeof(ISessionManager).GUID; object o; d.Activate(ref g, 23, IntPtr.Zero, out o);
    ISessionList list; ((ISessionManager)o).GetSessionEnumerator(out list);
    int n; list.GetCount(out n);
    for (int i = 0; i < n; i++) {
      object s; list.GetSession(i, out s); uint p; ((ISession)s).GetProcessId(out p);
      if (p == pid) found.Add((IMeter)s);
    }
    return found;
  }
  public static string[] Stop() { on = false; worker.Join(500); return rows.ToArray(); }
}
'@
[Win]::SetProcessDPIAware() | Out-Null
[Patience]::On()
$user = [Win]::GetForegroundWindow()
if ($FullScreen -and [Win]::Idle() -lt 120) { 'somebody is using the computer: no full screen now'; exit 7 }
$bot = @(Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE'" | Where-Object { $_.CommandLine -notmatch '/automation' }).Count -eq 0
$app = New-Object -ComObject PowerPoint.Application              # a running PowerPoint is used: there is only ever one
$pres = $app.Presentations.Open($Deck, $true, $false, $false)
$rows = New-Object System.Collections.ArrayList
$rec = $null
try {
  $set = $pres.SlideShowSettings
  $set.ShowType = $(if ($FullScreen) { 1 } else { 2 })
  $set.AdvanceMode = 2                                            # as saved in the deck: by itself only where a slide says so
  $set.LoopUntilStopped = 0
  if (-not $FullScreen) { $set.ShowScrollbar = 0 }
  if ($Last -gt 0) { $set.RangeType = 2; $set.StartingSlide = $First; $set.EndingSlide = $Last }
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $null = $set.Run()
  $view = $null
  while (-not $view -or -not $view.Slide) {                       # a deck with media needs a few seconds the first time
    if ($sw.Elapsed.TotalSeconds -gt 60) { throw 'the slide show did not start' }
    Start-Sleep -Milliseconds 50
    foreach ($w in $app.SlideShowWindows) { if ($w.Presentation.FullName -eq $pres.FullName) { $view = $w.View } }
  }
  $all = @([Win]::Of('powerpnt'))
  $pick = @($all | Where-Object { $_ -match '\|(screenClass|PPTFrameClass|PodiumParent)$' })
  if (-not $pick) { $pick = $all }
  $hwnd = [IntPtr][int64](($pick[0] -split '\|')[0])
  if (-not $FullScreen) {
    [Win]::SetWindowPos($hwnd, $(if ($Front) { [IntPtr]0 } else { [IntPtr]1 }), 40, 40, $Width, $Height, 0x10) | Out-Null
    if (-not $Front) { [Win]::SetForegroundWindow($user) | Out-Null }
  }
  if ($Meter) { [SoundMeter]::Start([Win]::Pid($hwnd), $sw) }
  if ($Video) {
    Start-Sleep -Milliseconds 700
    $grab = "gfxcapture=hwnd=$($hwnd.ToInt64()):max_framerate=60:capture_cursor=0"
    $code = '-c:v h264_nvenc -preset p4 -rc constqp -qp 18 -bf 0 -delay 0'
    if ($Encoder -ne 'h264_nvenc') {
      $grab += ',hwdownload,format=bgra,scale=trunc(iw/2)*2:trunc(ih/2)*2,format=yuv420p'
      $code = '-c:v libx264 -preset ultrafast -crf 18'
    }
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = 'ffmpeg'; $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.RedirectStandardInput = $true; $psi.RedirectStandardError = $true
    $psi.Arguments = "-hide_banner -loglevel warning -y -f lavfi -i `"$grab`" -fps_mode passthrough $code -g 60 -flush_packets 1 -cluster_time_limit 100 -f matroska `"$Video`""
    $rec = [Diagnostics.Process]::Start($psi)
    [void]$rows.Add(('{0:N3} recording' -f $sw.Elapsed.TotalSeconds))
  }
  $dot = [Globalization.CultureInfo]::InvariantCulture
  $todo = @($Presses -split ';' | Where-Object { $_ } | ForEach-Object { $p = $_ -split ':', 2
    $m = [regex]::Match($p[0], '^(\d+/-?\d+)\+([\d.]+)$')
    [pscustomobject]@{ on = $m.Groups[1].Value; a = $p[1]; t = [double]::Parse($(if ($m.Success) { $m.Groups[2].Value } else { $p[0] }), $dot) } })
  $base = $sw.Elapsed.TotalSeconds                                # press times count from here
  [void]$rows.Add(('{0:N3} start' -f $base))
  $k = 0; $seen = ''; $since = $base; $pressed = $base; $gone = 0; $here = 0; $own = 0
  while ($true) {
    $t = $sw.Elapsed.TotalSeconds
    if ($Yield -and $t -gt 4 -and [Win]::Idle() -lt 2) { [void]$rows.Add(('{0:N3} somebody is back at the computer: stopped' -f $t)); break }
    $slide = 0; $click = -1
    try { $slide = $view.Slide.SlideIndex; $click = $view.GetClickIndex() } catch {}
    if ($slide) { $gone = 0 }
    else {                                                        # no slide on screen: past the last one
      if (-not $gone) { $gone = $t }
      if ($t - $gone -gt 2) { [void]$rows.Add(('{0:N3} the show is over: it went past its last slide' -f $t)); break }
      Start-Sleep -Milliseconds 20; continue
    }
    if ($slide -ne $here) { $here = $slide; $own = 0 }            # $own: the presses on this slide, counted here
    $mark = ''
    if ($click -lt 0) { $click = $own; $mark = '~' }
    if ("$slide/$click" -ne $seen) { $since = $sw.Elapsed.TotalSeconds; [void]$rows.Add(('{0:N3} slide {1} click {2}{3}' -f $since, $slide, $click, $mark)); $seen = "$slide/$click" }
    $due = $false
    if ($k -ge $todo.Count) { if ($todo.Count -eq 0 -or $t - $pressed -gt 2) { break } }
    elseif (-not $todo[$k].on) { $due = $t - $base -ge $todo[$k].t }
    elseif ($todo[$k].on -eq $seen) { $due = $t - $since -ge $todo[$k].t }
    elseif ($t - [Math]::Max($since, $pressed) -gt $Wait) { [void]$rows.Add(('{0:N3} LOST: waited for {1}, the show is at {2}' -f $t, $todo[$k].on, $seen)); break }
    if ($due) {
      $a = $todo[$k].a; $k++; $pressed = $t
      if (-not $mark) { $own = $click }                           # PowerPoint's own count, where it gives one
      [void]$rows.Add(('{0:N3} >> {1}' -f $sw.Elapsed.TotalSeconds, $a))
      if ($a -eq 'next') { $view.Next(); $own++ }
      elseif ($a -eq 'prev') { $view.Previous(); $own = [Math]::Max(0, $own - 1) }
      elseif ($a -like 'goto=*') { $view.GotoSlide([int]$a.Substring(5) - $First + 1); $own = 0 }        # it counts from the first slide of the show
      elseif ($a -like 'click=*') {
        $xy = $a.Substring(6) -split ',' | ForEach-Object { [double]::Parse($_, $dot) }
        [void]$rows.Add(('{0:N3} clicked on {1}' -f $sw.Elapsed.TotalSeconds, [Win]::Click($hwnd, $xy[0], $xy[1]))); $own++
      }
      elseif ($a -eq 'end') { break }
    }
    Start-Sleep -Milliseconds 4
  }
  if ($Meter) { ,[SoundMeter]::Stop() | ForEach-Object { [IO.File]::WriteAllLines($Meter, [string[]]$_) } }
  if ($rec) {
    if ($rec.HasExited) { "the recorder had stopped by itself, code $($rec.ExitCode)" }
    else {                                                        # it writes a picture only when the next one comes: a black screen
      Start-Sleep -Milliseconds 120                               # pushes the last ones of the show into the file
      try { $view.State = 3 } catch {}
      Start-Sleep -Milliseconds 250
      $rec.StandardInput.Write('q'); $rec.StandardInput.Close()
      if (-not $rec.WaitForExit(500)) { $rec.Kill() }             # it waits for a picture that never comes; Matroska stays readable
    }
    $e = $rec.StandardError.ReadToEnd(); if ($e) { 'ffmpeg: ' + $e.Substring(0, [Math]::Min(1200, $e.Length)) }
  }
  try { $view.Exit() } catch {}
  if ($FullScreen) { [Win]::SetForegroundWindow($user) | Out-Null }
} finally {
  if ($rec -and -not $rec.HasExited) { $rec.Kill() }
  try { $pres.Saved = -1; $pres.Close() } catch {}
  if ($bot -and $app.Presentations.Count -eq 0) { $app.Quit() }
  if ($Log) { [IO.File]::WriteAllLines($Log, [string[]]$rows) }
}
$rows
