"""已废弃 —— 保留仅作历史记录。运行它会直接打印替代做法并以退出码 2 结束。

历史版本把源码路径与安装目标写死到【另一个工程】：

    C:\\Users\\C\\AppData\\Roaming\\reasonix\\global-workspace\\.reasonix\\skills\\alphacam-bridge\\

本仓库中不存在该目录，脚本在这里永远无法工作。更麻烦的是它会把模块注入 AlphaCAM 的
``ActiveVBProject`` —— 那通常是 **CDM 生产工程**，等于往正在使用的插件里塞代码。

所以本文件不再执行任何安装动作（也不再 import win32com），只做说明并返回非零退出码。

正确的安装方式：

* ``CCC功能/*.bas``（modTrim / modOffset / modSort / modMirror / modRamp / modTest …）
      ``python install_ccc.py``

* ``CDM功能/*.bas``（Make / modAutoImportNest / frmAutoNest / Events …）
  必须走部署闭环，见 ``tools/README.md``：

      python tools/running_snapshot.py <tag> CDM <组件>
      python tools/component_deploy.py audit  <组件> "<仓库路径>" "<基线 glob>" CDM
      python tools/component_deploy.py deploy <组件> "<仓库路径>" "<基线 glob>" CDM
      python tools/deploy_probe.py
"""

from __future__ import annotations

import sys

_MESSAGE = """\
install_vba.py 已废弃，未执行任何操作。

原因: 旧版本把源码路径硬编码到另一个工程（reasonix global-workspace 的 skill 目录），
      在本仓库永远找不到文件；而且它会写入 AlphaCAM 的 ActiveVBProject，
      通常就是 CDM 生产工程 —— 属于对在用插件的意外改动。

请改用:
  CCC功能/*.bas  ->  python install_ccc.py
  CDM功能/*.bas  ->  部署闭环，见 tools/README.md
                     (running_snapshot -> component_deploy audit/deploy -> deploy_probe)
"""


def main() -> int:
    print(_MESSAGE, file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
