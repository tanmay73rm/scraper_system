# Scrapers package

# ── Silence the harmless "Exception ignored in Chrome.__del__" noise on Windows ──
# Chrome.__del__ calls self.quit() during garbage collection, which calls
# time.sleep(0.1), which fails with WinError 6 because OS handles are already
# gone. Python prints the traceback even though it's ignoring the exception,
# which just clutters the terminal. We replace __del__ with a swallowing version
# so the noise stops. This does not affect the actual cleanup, because the
# real driver.quit() inside the scraper's finally block has already run.
import undetected_chromedriver as _uc

def _silent_chrome_del(self):
    try:
        self.quit()
    except Exception:
        pass

_uc.Chrome.__del__ = _silent_chrome_del

# ── Module imports ──────────────────────────────────────────────────────────
from . import jcpenney
from . import nordstrom
from . import target
from . import walmart
from . import kohls
from . import bloomingdales

__all__ = ["jcpenney", "nordstrom", "target", "walmart", "kohls", "bloomingdales"]