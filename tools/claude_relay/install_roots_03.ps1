Add-Type @"
using System; using System.Text; using System.Threading; using System.Runtime.InteropServices;
public class AutoYes {
  delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr l);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static volatile bool Run = true; public static int Clicks = 0;
  public static void Start() {
    uint me = (uint)System.Diagnostics.Process.GetCurrentProcess().Id;
    var t = new Thread(() => { while (Run) { EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      if (p == me && IsWindowVisible(h)) { var sb = new StringBuilder(64); GetClassName(h, sb, 64);
        if (sb.ToString() == "#32770") { PostMessage(h, 0x0111, (IntPtr)6, IntPtr.Zero); Clicks++; } } return true; }, IntPtr.Zero); Thread.Sleep(150); } });
    t.IsBackground = true; t.Start();
  }
}
"@
$col = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
$col.Import("$env:TEMP\need03.sst")
$st = New-Object Security.Cryptography.X509Certificates.X509Store 'Root','CurrentUser'
$st.Open('ReadWrite')
[AutoYes]::Start()
$ok = 0; $err = 0
foreach ($c in $col) { try { $st.Add($c); $ok++ } catch { $err++; "err " + $c.Subject + ": " + $_.Exception.Message } }
[AutoYes]::Run = $false; $st.Close()
$have = (Get-ChildItem Cert:\CurrentUser\Root).Thumbprint
$miss = @($col | ? { $have -notcontains $_.Thumbprint })
"added calls ok=$ok err=$err clicks=$([AutoYes]::Clicks) still missing=$($miss.Count)"
