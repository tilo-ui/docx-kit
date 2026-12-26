"""conftest — sdks/tilo-export/tests/ 测试配置

职责：
  - 将 sdks/tilo-export/src 置于 sys.path[0]，确保优先加载纯净的 docx_kit SDK
  - 可选追加 backend 路径，支持集成用例中的上下文与管线测试
"""

import sys
from pathlib import Path

SDK_ROOT = Path(__file__).resolve().parent.parent
SRC_ROOT = SDK_ROOT / "src"
if str(SRC_ROOT) not in sys.path:
    sys.path.insert(0, str(SRC_ROOT))

# 可选追加宿主 backend 路径以支持集成测试中的辅助依赖
BACKEND_ROOT = SDK_ROOT.parent.parent / "tilo-backend-app" / "backend"
if BACKEND_ROOT.is_dir() and str(BACKEND_ROOT) not in sys.path:
    sys.path.append(str(BACKEND_ROOT))
