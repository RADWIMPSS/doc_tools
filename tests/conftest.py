import sys
from pathlib import Path

# 把项目根目录加入导入路径，这样无论从何处运行测试，``import doc_utils`` 和
# ``examples`` 辅助包都能被解析到。
ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
