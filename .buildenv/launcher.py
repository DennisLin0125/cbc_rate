import ctypes
import os
import sys
from pathlib import Path

from cbc_rates import main


def show(message, icon):
    ctypes.windll.user32.MessageBoxW(None, message, "匯率更新", icon)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        main()
    else:
        import contextlib
        import io
        folder = Path(sys.executable).parent
        log = io.StringIO()
        try:
            os.chdir(folder)
            with contextlib.redirect_stdout(log), contextlib.redirect_stderr(log):
                main()
        except (Exception, SystemExit) as error:
            show((log.getvalue() or str(error)) + "\n請確認網路連線，並關閉 Excel 中的 cbc_rates.xlsx 後重試。", 16)
            sys.exit(1)
        show(log.getvalue() + "\n" + str(folder / "cbc_rates.xlsx"), 64)
