/*
***************************************************************************
Project          :  Wintermelon (modernized rebuild, .NET 8)
Original author  :  arun-goud  (https://github.com/arun-goud/Wintermelon)
                    (WIN)dows (T)en & (E)leven (R)endering of (M)irrored
                    (E)vent-triggered (L)ockscreens (O)n (N)on-main displays
Description      :  Console-style Win 10 & 11 helper that toggles the display
                    projection mode between Duplicate (Clone) and Extend.
                    Accepts a single argument:
                      save    -> record positions of open windows, then CLONE
                                 displays (so the lock screen mirrors onto all
                                 monitors).
                      restore -> EXTEND displays, then move the windows that
                                 were on non-primary monitors back to where
                                 they were before the clone.
                    Window positions are stored at
                    %LOCALAPPDATA%\Wintermelon\winpos.txt
Use case         :  Registered as two Task Scheduler tasks triggered by
                    workstation lock / unlock, this makes the Windows lock
                    screen appear on every monitor instead of just the primary.

Changes vs. the original:
  - Retargeted from .NET Core 3.1 to net8.0-windows.
  - OutputType WinExe so no console window flashes on lock/unlock.
  - Hardened the window-enumeration callback with try/catch so a single
    inaccessible (e.g. elevated) process cannot abort the whole pass.
***************************************************************************
*/

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace Wintermelon
{
    class Program
    {
        // PInvoke imports for controlling window placement
        [DllImport("user32.dll")]
        private static extern bool SetWindowPlacement(IntPtr hWnd, [In] ref WINDOWPLACEMENT lpwndpl);
        [DllImport("user32.dll")]
        private static extern bool GetWindowPlacement(IntPtr hWnd, out WINDOWPLACEMENT lpwndpl);

        // PInvoke imports to enumerate top-level windows
        public delegate bool EnumDelegate(IntPtr hWnd, int lParam);
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")]
        public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpWindowText, int nMaxCount);
        [DllImport("user32.dll")]
        public static extern bool EnumDesktopWindows(IntPtr hDesktop, EnumDelegate lpEnumCallbackFunction, IntPtr lParam);
        [DllImport("User32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("dwmapi.dll")]
        public static extern int DwmGetWindowAttribute(IntPtr hwnd, DwmWindowAttribute dwAttribute, out bool pvAttribute, int cbAttribute);

        [Flags]
        public enum DwmWindowAttribute
        {
            DWMWA_NCRENDERING_ENABLED = 1,
            DWMWA_NCRENDERING_POLICY,
            DWMWA_TRANSITIONS_FORCEDISABLED,
            DWMWA_ALLOW_NCPAINT,
            DWMWA_CAPTION_BUTTON_BOUNDS,
            DWMWA_NONCLIENT_RTL_LAYOUT,
            DWMWA_FORCE_ICONIC_REPRESENTATION,
            DWMWA_FLIP3D_POLICY,
            DWMWA_EXTENDED_FRAME_BOUNDS,
            DWMWA_HAS_ICONIC_BITMAP,
            DWMWA_DISALLOW_PEEK,
            DWMWA_EXCLUDED_FROM_PEEK,
            DWMWA_CLOAK,
            DWMWA_CLOAKED,
            DWMWA_FREEZE_REPRESENTATION,
            DWMWA_LAST
        }

        // Display projection switch
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern long SetDisplayConfig(uint numPathArrayElements,
            IntPtr pathArray, uint numModeArrayElements, IntPtr modeArray, uint flags);

        public enum SDC_FLAGS
        {
            SDC_TOPOLOGY_INTERNAL = 1,
            SDC_TOPOLOGY_CLONE = 2,
            SDC_TOPOLOGY_EXTEND = 4,
            SDC_TOPOLOGY_EXTERNAL = 8,
            SDC_APPLY = 128
        }

        // ---- CCD (Connecting and Configuring Displays) clone ----------------
        // The SDC_TOPOLOGY_CLONE shortcut just replays a clone layout stored in
        // the OS database; on recent Windows 11 builds it returns success but
        // never applies. DisplaySwitch.exe works interactively but silently
        // bails when launched from the lock (secure) desktop. So we build an
        // explicit clone with the CCD path API and apply it with
        // SetDisplayConfig — a pure kernel call that works even while locked.
        [StructLayout(LayoutKind.Sequential)] private struct LUID { public uint Low; public int High; }
        [StructLayout(LayoutKind.Sequential)] private struct CCD_SOURCE { public LUID adapterId; public uint id; public uint modeIdx; public uint statusFlags; }
        [StructLayout(LayoutKind.Sequential)] private struct CCD_RATIONAL { public uint num; public uint den; }
        [StructLayout(LayoutKind.Sequential)] private struct CCD_TARGET { public LUID adapterId; public uint id; public uint modeIdx; public uint outTech; public uint rotation; public uint scaling; public CCD_RATIONAL refresh; public uint scanline; public uint avail; public uint statusFlags; }
        [StructLayout(LayoutKind.Sequential)] private struct CCD_PATH { public CCD_SOURCE src; public CCD_TARGET tgt; public uint flags; }
        [StructLayout(LayoutKind.Sequential)] private struct CCD_MODE { public uint infoType; public uint id; public LUID adapterId; public ulong u0, u1, u2, u3, u4, u5; }

        [DllImport("user32.dll")] private static extern int GetDisplayConfigBufferSizes(uint flags, out uint nPaths, out uint nModes);
        [DllImport("user32.dll")] private static extern int QueryDisplayConfig(uint flags, ref uint nPaths, [Out] CCD_PATH[] paths, ref uint nModes, [Out] CCD_MODE[] modes, IntPtr topo);
        [DllImport("user32.dll")] private static extern int SetDisplayConfig(uint nPaths, [In] CCD_PATH[] paths, uint nModes, [In] CCD_MODE[] modes, uint flags);

        // Build a clone of the primary onto every active output. Returns true if
        // SetDisplayConfig accepted the configuration (rc == 0).
        private static bool CloneViaCCD()
        {
            const uint QDC_ONLY_ACTIVE = 2;
            const uint PATH_ACTIVE = 1;
            const uint IDX_INVALID = 0xffffffff;
            const uint SDC_APPLY = 0x80;
            const uint SDC_USE_SUPPLIED = 0x20;
            const uint SDC_ALLOW_CHANGES = 0x400;
            try
            {
                uint nP, nM;
                if (GetDisplayConfigBufferSizes(QDC_ONLY_ACTIVE, out nP, out nM) != 0) return false;
                var paths = new CCD_PATH[nP];
                var modes = new CCD_MODE[nM];
                if (QueryDisplayConfig(QDC_ONLY_ACTIVE, ref nP, paths, ref nM, modes, IntPtr.Zero) != 0) return false;

                // The primary monitor's source-mode sits at desktop position (0,0).
                // DISPLAYCONFIG_SOURCE_MODE union layout (after the 16-byte header):
                //   u1 high 32 bits = position.x, u2 low 32 bits = position.y
                LUID primAdapter = new LUID(); uint primId = 0; bool found = false;
                for (int i = 0; i < nM; i++)
                {
                    if (modes[i].infoType == 1) // DISPLAYCONFIG_MODE_INFO_TYPE_SOURCE
                    {
                        int x = (int)(modes[i].u1 >> 32);
                        int y = (int)(modes[i].u2 & 0xffffffff);
                        if (x == 0 && y == 0) { primAdapter = modes[i].adapterId; primId = modes[i].id; found = true; }
                    }
                }
                if (!found) return false;

                // Point every active path at the primary source; invalidate the mode
                // indices so the OS recomputes a valid clone arrangement.
                for (int i = 0; i < nP; i++)
                {
                    if ((paths[i].flags & PATH_ACTIVE) == 0) continue;
                    paths[i].src.adapterId = primAdapter;
                    paths[i].src.id = primId;
                    paths[i].src.modeIdx = IDX_INVALID;
                    paths[i].tgt.modeIdx = IDX_INVALID;
                }
                int rc = SetDisplayConfig(nP, paths, 0, null, SDC_APPLY | SDC_USE_SUPPLIED | SDC_ALLOW_CHANGES);
                Log("CloneViaCCD: primId=" + primId + " SetDisplayConfig rc=" + rc);
                return rc == 0;
            }
            catch (Exception ex)
            {
                Log("CloneViaCCD threw: " + ex.Message);
                return false;
            }
        }

        // Drive the projection change via Windows' built-in DisplaySwitch.exe —
        // the same mechanism the Win+P flyout uses. The legacy
        // SetDisplayConfig(SDC_TOPOLOGY_*) path stopped applying on recent
        // Windows 11 builds (the call returns success but the topology never
        // changes), so we shell out to DisplaySwitch instead and fall back to
        // SetDisplayConfig only if launching it fails.
        private static bool RunDisplaySwitch(string mode)
        {
            try
            {
                string exe = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.System), "DisplaySwitch.exe");
                var psi = new ProcessStartInfo
                {
                    FileName = exe,
                    Arguments = mode,        // "/clone" or "/extend"
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                using (var p = Process.Start(psi))
                {
                    p?.WaitForExit(5000);
                }
                return true;
            }
            catch (Exception ex)
            {
                Log("DisplaySwitch " + mode + " failed: " + ex.Message);
                return false;
            }
        }

        public static void CloneDisplays()
        {
            // CCD first — pure API, works on the locked secure desktop.
            if (CloneViaCCD()) return;
            // Fallbacks (only reachable on the interactive desktop).
            Log("CloneViaCCD did not apply; falling back to DisplaySwitch /clone");
            if (!RunDisplaySwitch("/clone"))
                SetDisplayConfig(0, IntPtr.Zero, 0, IntPtr.Zero, ((uint)SDC_FLAGS.SDC_APPLY | (uint)SDC_FLAGS.SDC_TOPOLOGY_CLONE));
        }

        public static void ExtendDisplays()
        {
            if (!RunDisplaySwitch("/extend"))
                SetDisplayConfig(0, IntPtr.Zero, 0, IntPtr.Zero, ((uint)SDC_FLAGS.SDC_APPLY | (uint)SDC_FLAGS.SDC_TOPOLOGY_EXTEND));
        }

        public static void ExternalDisplay()
        {
            SetDisplayConfig(0, IntPtr.Zero, 0, IntPtr.Zero, ((uint)SDC_FLAGS.SDC_APPLY | (uint)SDC_FLAGS.SDC_TOPOLOGY_EXTERNAL));
        }

        public static void InternalDisplay()
        {
            SetDisplayConfig(0, IntPtr.Zero, 0, IntPtr.Zero, ((uint)SDC_FLAGS.SDC_APPLY | (uint)SDC_FLAGS.SDC_TOPOLOGY_INTERNAL));
        }

        // RECT structure required by WINDOWPLACEMENT
        [Serializable]
        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
            public RECT(int left, int top, int right, int bottom)
            {
                this.Left = left;
                this.Top = top;
                this.Right = right;
                this.Bottom = bottom;
            }
            public override string ToString()
            {
                return "(" + this.Left.ToString() + "," + this.Top.ToString() + "," +
                    this.Right.ToString() + "," + this.Bottom.ToString() + ")";
            }
        }

        // POINT structure required by WINDOWPLACEMENT
        [Serializable]
        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;
            public POINT(int x, int y)
            {
                this.X = x;
                this.Y = y;
            }
            public override string ToString()
            {
                return "(" + this.X.ToString() + "," + this.Y.ToString() + ")";
            }
        }

        // WINDOWPLACEMENT stores the position, size, and state of a window
        [Serializable]
        [StructLayout(LayoutKind.Sequential)]
        private struct WINDOWPLACEMENT
        {
            public int length;
            public int flags;
            public int showCmd;
            public POINT minPosition;
            public POINT maxPosition;
            public RECT normalPosition;
            public override string ToString()
            {
                return "Length=" + length.ToString() + "\tFlags=" + flags.ToString() + "\tCmd=" + showCmd.ToString() +
                    "\tMin=" + minPosition.ToString() + "\tMax=" + maxPosition.ToString() + "\tRect=" + normalPosition.ToString();
            }
        }

        // Append a timestamped line to %LOCALAPPDATA%\Wintermelon\wintermelon.log.
        // Lets us see what happened during a real (unobservable) lock/unlock event.
        private static void Log(string message)
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wintermelon");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "wintermelon.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + "  " + message + Environment.NewLine);
            }
            catch { /* logging must never throw */ }
        }

        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Log("invoked with no argument (expected: save | restore)");
                // Usage: Wintermelon [save | restore]
                return;
            }

            Log("start: arg=" + args[0] + ", screens=" + Screen.AllScreens.Length);

            string appDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Wintermelon");
            if (!Directory.Exists(appDir))
                Directory.CreateDirectory(appDir);
            string settingsFile = Path.Combine(appDir, "winpos.txt");

            Screen[] screens = Screen.AllScreens;

            // Collect visible top-level .exe windows and their placements.
            var procSettings = new List<string>();
            var handleInfo = new List<IntPtr>();
            EnumDelegate filter = delegate (IntPtr hWnd, int lParam)
            {
                try
                {
                    StringBuilder strbTitle = new StringBuilder(255);
                    GetWindowText(hWnd, strbTitle, strbTitle.Capacity + 1);
                    string strTitle = strbTitle.ToString();

                    if (IsWindowVisible(hWnd) && string.IsNullOrEmpty(strTitle) == false)
                    {
                        WINDOWPLACEMENT wp = new WINDOWPLACEMENT();
                        wp.length = Marshal.SizeOf(wp);
                        GetWindowPlacement(hWnd, out wp);

                        uint pid = 0;
                        GetWindowThreadProcessId(hWnd, out pid);

                        // Skip cloaked windows (e.g. background WinRT/UWP apps like the Store)
                        DwmGetWindowAttribute(hWnd, DwmWindowAttribute.DWMWA_CLOAKED, out bool isCloaked, Marshal.SizeOf(typeof(bool)));
                        if (!isCloaked)
                        {
                            string exeName = Process.GetProcessById((int)pid).MainModule.FileName;
                            if (exeName.ToLower().EndsWith(".exe")) // Save only .exe-generated window positions
                            {
                                var screen = Screen.FromHandle(hWnd);
                                procSettings.Add("Title=" + strTitle + "\tPID=" + pid.ToString() + "\tID=" + hWnd.ToString() + "\tName=" + exeName +
                                    "\t" + wp.ToString() + "\tPrimary=" + screen.Primary.ToString() + "\tDisplay=" + screen.DeviceName);
                                handleInfo.Add(hWnd);
                            }
                        }
                    }
                }
                catch
                {
                    // Inaccessible process (e.g. elevated/protected) — skip this window and continue.
                }
                return true;
            };

            // Enumerate visible windows using the filter defined above
            if (!EnumDesktopWindows(IntPtr.Zero, filter, IntPtr.Zero))
            {
                int nErrorCode = Marshal.GetLastWin32Error();
                string strErrMsg = String.Format("EnumDesktopWindows failed with code {0}.", nErrorCode);
                throw new Exception(strErrMsg);
            }

            // 'save' --> save window positions, then clone displays
            if (string.Equals(args[0], "save", StringComparison.OrdinalIgnoreCase))
            {
                File.WriteAllText(settingsFile, "");
                foreach (var item in procSettings)
                {
                    File.AppendAllText(settingsFile, item + "\n");
                }

                Log("save: stored " + procSettings.Count + " windows; cloning primary onto all monitors");
                CloneDisplays();
                System.Threading.Thread.Sleep(600); // topology change applies asynchronously
                Log("save: clone applied, screens now=" + Screen.AllScreens.Length);
            }
            // 'restore' --> extend displays, then restore windows
            else if (string.Equals(args[0], "restore", StringComparison.OrdinalIgnoreCase))
            {
                Log("restore: extending displays via DisplaySwitch /extend");
                ExtendDisplays();

                if (!File.Exists(settingsFile))
                    return;

                // Read settings file into a dictionary keyed by pid_id_title
                var processInfo = new Dictionary<string, WINDOWPLACEMENT>();
                using (System.IO.StreamReader infile = new System.IO.StreamReader(@settingsFile))
                {
                    string line;
                    while ((line = infile.ReadLine()) != null)
                    {
                        if (string.IsNullOrWhiteSpace(line))
                            continue;

                        var dict = line.Split('\t').Select(x => x.Split('=')).ToDictionary(x => x[0], x => x[1]);
                        string pid = dict["PID"];
                        string id = dict["ID"];
                        string ptitle = dict["Title"];
                        bool isPrimary = string.Equals(dict["Primary"], "True", StringComparison.OrdinalIgnoreCase);

                        // Only windows that were NOT on the primary screen need repositioning
                        if (!isPrimary)
                        {
                            WINDOWPLACEMENT wp = new WINDOWPLACEMENT();
                            wp.length = Marshal.SizeOf(wp);
                            wp.flags = int.Parse(dict["Flags"]);
                            wp.showCmd = int.Parse(dict["Cmd"]);
                            var minxy = dict["Min"].Replace("(", "").Replace(")", "").Split(",");
                            wp.minPosition = new POINT(int.Parse(minxy[0]), int.Parse(minxy[1]));
                            var maxxy = dict["Max"].Replace("(", "").Replace(")", "").Split(",");
                            wp.maxPosition = new POINT(int.Parse(maxxy[0]), int.Parse(maxxy[1]));
                            var pqrs = dict["Rect"].Replace("(", "").Replace(")", "").Split(",");
                            wp.normalPosition = new RECT(int.Parse(pqrs[0]), int.Parse(pqrs[1]), int.Parse(pqrs[2]), int.Parse(pqrs[3]));

                            processInfo.Add(pid + "_" + id + "_" + ptitle, wp);
                        }
                    }
                }

                foreach (var handle in handleInfo)
                {
                    StringBuilder strbTitle = new StringBuilder(255);
                    GetWindowText(handle, strbTitle, strbTitle.Capacity + 1);
                    string ptitle = strbTitle.ToString();
                    uint procid = 0;
                    GetWindowThreadProcessId(handle, out procid);

                    string pid = procid.ToString();
                    string id = handle.ToString();
                    string key = pid + "_" + id + "_" + ptitle;

                    if (processInfo.ContainsKey(key))
                    {
                        // First restore as a normal (non-maximized) window...
                        WINDOWPLACEMENT wp = processInfo[key];
                        wp.length = Marshal.SizeOf(wp);
                        wp.showCmd = 1;
                        SetWindowPlacement(handle, ref wp);

                        // ...then apply the saved state (handles maximized windows correctly)
                        WINDOWPLACEMENT wp2 = processInfo[key];
                        wp2.length = Marshal.SizeOf(wp2);
                        SetWindowPlacement(handle, ref wp2);
                    }
                }
            }
            else
            {
                // Usage: Wintermelon [save | restore]
                return;
            }
        }
    }
}
