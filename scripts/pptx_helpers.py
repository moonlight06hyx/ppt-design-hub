from pathlib import Path; import sys
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from ppt_design_hub import pptx_helpers as _module
sys.modules[__name__] = _module
