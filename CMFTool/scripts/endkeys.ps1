# CMF Tool: tells the panel when Enter, Esc or the right mouse button is used in Illustrator while a callout is being drawn.
# Started by js/endkeys.js when adding starts, stopped when it ends. It looks at these three only, and only counts them
# while Illustrator (or its panels) has the focus. Nothing is stored or sent anywhere.
# stdout: "ready", then "enter" / "esc" / "right".  stdin: "quit" or end of input = exit
Add-Type -AssemblyName PresentationCore, WindowsBase, UIAutomationClient, UIAutomationTypes
Add-Type @'
using System;
using System.Runtime.InteropServices;
public class CmfMenu {
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] static extern short GetAsyncKeyState(int key);
  [DllImport("user32.dll")] static extern int GetSystemMetrics(int i);
  static bool pressed;
  // true once after every right click, also a very short one between two looks (buttons may be swapped)
  public static bool RightClicked() {
    int s = GetAsyncKeyState(GetSystemMetrics(23) != 0 ? 1 : 2);
    if (s != 0) pressed = true;
    if ((s & 0x8000) != 0 || !pressed) return false;
    pressed = false;
    return true;
  }
  // Tells the open context menu of that program (and no other window) to close; false = it has none
  public static bool Close(uint pid) {
    IntPtr h = IntPtr.Zero; uint p;
    while ((h = FindWindowEx(IntPtr.Zero, h, "#32768", null)) != IntPtr.Zero) {
      GetWindowThreadProcessId(h, out p);
      if (p == pid && IsWindowVisible(h)) return PostMessage(h, 0x100, (IntPtr)0x1B, (IntPtr)1);
    }
    return false;
  }
}
'@
$in = New-Object IO.StreamReader ([Console]::OpenStandardInput())
$line = $in.ReadLineAsync()
$stop = [DateTime]::Now.AddMinutes(30)

function Get-FocusApp {
  try {
    $script:focusId = [Windows.Automation.AutomationElement]::FocusedElement.Current.ProcessId
    (Get-Process -Id $script:focusId).ProcessName
  } catch { '' }
}
function Send-Line($s) { [Console]::Out.WriteLine($s); [Console]::Out.Flush() }

# Enter and Esc: the toggle state flips on every press, so even a very short tap between two looks is seen
function Get-State {
  @{
    enter = [Windows.Input.Keyboard]::IsKeyToggled('Return')
    esc   = [Windows.Input.Keyboard]::IsKeyToggled('Escape')
  }
}

$null = Get-FocusApp                                      # the first call is slow
$was = Get-State
$null = [CmfMenu]::RightClicked()                         # forget clicks from before
Send-Line 'ready'
while ([DateTime]::Now -lt $stop -and -not $line.IsCompleted) {
  $now = Get-State
  foreach ($k in 'enter', 'esc') {
    if ($now[$k] -ne $was[$k] -and (Get-FocusApp) -match '^(Illustrator|CEPHtmlEngine)$') { Send-Line $k }
  }
  # Right button: Illustrator opens its context menu on release; close it, then the line ends
  if ([CmfMenu]::RightClicked() -and (Get-FocusApp) -eq 'Illustrator') {
    for ($i = 0; $i -lt 20 -and -not [CmfMenu]::Close($focusId); $i++) { Start-Sleep -Milliseconds 40 }
    Send-Line 'right'
  }
  $was = $now
  Start-Sleep -Milliseconds 15
}
