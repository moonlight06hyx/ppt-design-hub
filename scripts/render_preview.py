from pathlib import Path; import sys
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from ppt_design_hub import render_preview as _module
if __name__ == "__main__": raise SystemExit(_module.main())
sys.modules[__name__] = _module
