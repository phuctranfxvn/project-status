#!/usr/bin/env python3
"""Cài icon ứng dụng "Tiến độ dự án" để bấm là chạy (app.py chạy nền + icon trên taskbar + mở trình duyệt).

    python3 install.py              # cài
    python3 install.py --uninstall  # gỡ

macOS : tạo ~/Applications/Tiến độ dự án.app (không hiện trên Dock, chỉ có icon trên menu bar).
Ubuntu: tạo ~/.local/share/applications/project-status.desktop (tìm trong Activities / app grid).
Cần có uv (https://docs.astral.sh/uv/): lần chạy đầu uv tự tải thư viện cần thiết.
Chuyển thư mục công cụ đi nơi khác thì chạy lại install.py.
"""
import os
import plistlib
import shutil
import stat
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
APP_NAME = "Tiến độ dự án"
APP_ID = "project-status"
ICON_PNG = os.path.join(os.path.expanduser("~"), ".project-status", "icon.png")


def find_uv():
    cands = [shutil.which("uv"), os.path.expanduser("~/.local/bin/uv"), os.path.expanduser("~/.cargo/bin/uv"),
             "/opt/homebrew/bin/uv", "/usr/local/bin/uv"]
    for c in cands:
        if c and os.path.isfile(c) and os.access(c, os.X_OK):
            return os.path.realpath(c)
    sys.exit("Không tìm thấy uv. Cài uv trước: curl -LsSf https://astral.sh/uv/install.sh | sh")


def make_icon(uv):
    os.makedirs(os.path.dirname(ICON_PNG), exist_ok=True)
    subprocess.run([uv, "run", "--quiet", os.path.join(HERE, "app.py"), "--make-icon", ICON_PNG], check=True)


def launcher_script(uv):
    # ứng dụng mở từ Finder / menu không có PATH của shell: dùng đường dẫn tuyệt đối
    return f"""#!/bin/sh
cd "{HERE}" || exit 1
exec "{uv}" run --quiet "{HERE}/app.py" >> "$HOME/.project-status/launcher.log" 2>&1
"""


def install_macos(uv):
    app = os.path.expanduser(f"~/Applications/{APP_NAME}.app")
    shutil.rmtree(app, ignore_errors=True)
    os.makedirs(os.path.join(app, "Contents", "MacOS"))
    os.makedirs(os.path.join(app, "Contents", "Resources"))
    exe = os.path.join(app, "Contents", "MacOS", APP_ID)
    with open(exe, "w") as f:
        f.write(launcher_script(uv))
    os.chmod(exe, os.stat(exe).st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
    # icon .icns từ PNG (sips + iconutil có sẵn trên macOS)
    with tempfile.TemporaryDirectory() as tmp:
        iconset = os.path.join(tmp, "icon.iconset")
        os.makedirs(iconset)
        for size in (16, 32, 128, 256):
            for scale in (1, 2):
                px = size * scale
                name = f"icon_{size}x{size}{'@2x' if scale == 2 else ''}.png"
                subprocess.run(["sips", "-z", str(px), str(px), ICON_PNG, "--out", os.path.join(iconset, name)],
                               check=True, capture_output=True)
        subprocess.run(["iconutil", "-c", "icns", iconset, "-o", os.path.join(app, "Contents", "Resources", "icon.icns")], check=True)
    with open(os.path.join(app, "Contents", "Info.plist"), "wb") as f:
        plistlib.dump({
            "CFBundleName": APP_NAME, "CFBundleDisplayName": APP_NAME, "CFBundleIdentifier": f"local.{APP_ID}",
            "CFBundleExecutable": APP_ID, "CFBundleIconFile": "icon", "CFBundlePackageType": "APPL",
            "CFBundleVersion": "1.0", "LSUIElement": True,  # không hiện trên Dock, chỉ có icon trên menu bar
        }, f)
    subprocess.run(["touch", app])
    print(f"Đã cài: {app}\nMở Finder > Applications (thư mục của bạn) hoặc Spotlight gõ \"{APP_NAME}\". Có thể kéo vào Dock.")


def install_linux(uv):
    bindir = os.path.expanduser("~/.local/bin")
    os.makedirs(bindir, exist_ok=True)
    exe = os.path.join(bindir, APP_ID)
    with open(exe, "w") as f:
        f.write(launcher_script(uv))
    os.chmod(exe, 0o755)
    apps = os.path.expanduser("~/.local/share/applications")
    os.makedirs(apps, exist_ok=True)
    desktop = os.path.join(apps, f"{APP_ID}.desktop")
    with open(desktop, "w") as f:
        f.write(f"""[Desktop Entry]
Type=Application
Name={APP_NAME}
Comment=Báo cáo tiến độ dự án Forge (chạy trên máy)
Exec={exe}
Icon={ICON_PNG}
Terminal=false
Categories=Office;
StartupNotify=false
""")
    os.chmod(desktop, 0o755)
    subprocess.run(["update-desktop-database", apps], capture_output=True)
    print(f"Đã cài: {desktop}\nMở Activities, gõ \"{APP_NAME}\" (có thể Add to Favorites để ghim lên dock).\n"
          "Icon trên thanh trên cùng cần extension AppIndicator (Ubuntu có sẵn \"Ubuntu AppIndicators\").")


def uninstall():
    paths = [os.path.expanduser(f"~/Applications/{APP_NAME}.app"), os.path.expanduser(f"~/.local/bin/{APP_ID}"),
             os.path.expanduser(f"~/.local/share/applications/{APP_ID}.desktop")]
    for p in paths:
        if os.path.isdir(p):
            shutil.rmtree(p)
            print("Đã xóa", p)
        elif os.path.exists(p):
            os.remove(p)
            print("Đã xóa", p)


def main():
    if "--uninstall" in sys.argv:
        return uninstall()
    uv = find_uv()
    print("Chuẩn bị thư viện và icon (lần đầu có thể mất một lúc)…")
    os.makedirs(os.path.expanduser("~/.project-status"), exist_ok=True)
    make_icon(uv)
    if sys.platform == "darwin":
        install_macos(uv)
    elif sys.platform.startswith("linux"):
        install_linux(uv)
    else:
        sys.exit("Chỉ hỗ trợ macOS và Linux (Ubuntu)")


if __name__ == "__main__":
    main()
