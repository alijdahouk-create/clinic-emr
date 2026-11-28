"""Sets Clinic EMR up for this Windows user (no admin needed):
  - Startup shortcut: the background scanner starts by itself at every logon
  - Desktop shortcut 'Clinic EMR' that opens the chart window
Then starts the background part now. Run again any time; 'python install.py remove' undoes it.
"""
import os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
APP = os.path.join(HERE, "clinic_emr.py")
ICON = os.path.join(os.path.dirname(HERE), "dialysis-emr", "logo.ico")
PYW = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
STARTUP = os.path.join(os.environ["APPDATA"], r"Microsoft\Windows\Start Menu\Programs\Startup", "Clinic EMR service.lnk")
DESKTOP = os.path.join(os.path.expanduser("~"), "Desktop", "Clinic EMR.lnk")
ONEDRIVE_DESKTOP = os.path.join(os.environ.get("OneDrive", ""), "Desktop", "Clinic EMR.lnk")


EXE = os.path.join(HERE, "Clinic EMR.exe")  # the desktop program (build_exe.bat); the shortcut prefers it


def shortcut(path, args, desc, target=None):
    ps = (f"$s=(New-Object -ComObject WScript.Shell).CreateShortcut('{path}');$s.TargetPath='{target or PYW}';"
          f"$s.Arguments='{args}';$s.WorkingDirectory='{HERE}';$s.Description='{desc}';"
          + (f"$s.IconLocation='{ICON}';" if os.path.exists(ICON) else "") + "$s.WindowStyle=7;$s.Save()")
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)


if __name__ == "__main__":
    if sys.argv[1:] == ["remove"]:
        for p in (STARTUP, DESKTOP, ONEDRIVE_DESKTOP):
            if os.path.exists(p):
                os.remove(p)
                print("removed", p)
        sys.exit()
    shortcut(STARTUP, f'"{APP}" --service', "Clinic EMR background scanner")
    print("Startup shortcut:", STARTUP)
    desk = ONEDRIVE_DESKTOP if os.path.isdir(os.path.dirname(ONEDRIVE_DESKTOP)) and os.environ.get("OneDrive") else DESKTOP
    if os.path.exists(EXE):
        shortcut(desk, "", "Open Clinic EMR", target=EXE)
    else:
        shortcut(desk, f'"{APP}"', "Open Clinic EMR")
    print("Desktop shortcut:", desk)
    subprocess.Popen([PYW, APP, "--service"], cwd=HERE, creationflags=subprocess.DETACHED_PROCESS)
    print("Background scanner started.")
