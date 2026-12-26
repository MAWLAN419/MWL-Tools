# -*- coding: utf-8 -*-
"""Entry point for MLTools-WPS.exe (the portable installer).

Three modes, all in one windowless exe so the portable package only needs
two executables:

    MLTools-WPS.exe               install the 「MWL工具」 ribbon in WPS 演示
    MLTools-WPS.exe --uninstall   remove it again
    MLTools-WPS.exe --serve       run the local bridge (used by the
                                    installer and by the log-on shortcut)

Everything the installer would have printed goes into a message box instead,
because this build has no console.
"""
from __future__ import annotations

import contextlib
import io
import sys

import install_addin


def _msg(text: str, title: str) -> None:
    import ctypes
    ctypes.windll.user32.MessageBoxW(
        None, ctypes.c_wchar_p(text), ctypes.c_wchar_p(title), 0x40)


def _run_captured(fn, *a, **kw):
    buf = io.StringIO()
    code = 1
    try:
        with contextlib.redirect_stdout(buf):
            code = fn(*a, **kw) or 0
    except Exception as exc:            # never die silently in a windowless exe
        buf.write("\n出错了：%r\n%s" % (exc, __import__("traceback").format_exc()))
        code = 1
    return code, buf.getvalue()


def main() -> int:
    args = set(sys.argv[1:])

    if "--serve" in args:
        import wps_bridge
        return wps_bridge.main()

    if "--uninstall" in args:
        code, out = _run_captured(install_addin.uninstall)
        _msg(out, "Photo Wall - 卸载 WPS 插件")
        return code

    code, out = _run_captured(install_addin.install, True)
    tail = "\n\n安装成功，重启 WPS 后功能区长出「MWL工具」选项卡。" if code == 0 \
        else "\n\n有一步没成功，请把上面的提示发给作者。"
    _msg(out + tail, "Photo Wall - 安装 WPS 插件")
    return code


if __name__ == "__main__":
    sys.exit(main())
