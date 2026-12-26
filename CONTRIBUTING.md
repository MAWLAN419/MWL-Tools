# 参与贡献

感谢愿意改进 MWL工具！这是一个 Windows + WPS 演示的本地加载项，测试时需要真实的 WPS 窗口和 COM 环境。

## 提交 Issue

请尽量写清楚：

- MWL工具版本、WPS 版本、Windows 版本（Win+R → `winver`）
- 哪个按钮 / 什么操作、期望结果、实际结果
- 复现步骤，以及是否在**副本文件**上可以复现
- 相关截图或短录屏；请先打码/去掉私人文档内容
- 如可能，附上 `%LOCALAPPDATA%\MLTools\wps_bridge.log` 最后几十行（注意不要附带个人路径）

> 请勿在 Issue 里粘贴隐私文档内容。安全漏洞请通过仓库的 Security Advisories 私下报告，不要公开细节。

## 提交 Pull Request

1. Fork 本仓库，从 `main` 新建分支：`fix/xxx`、`feat/xxx` 或 `docs/xxx`。
2. 仅修改与问题相关的文件；不要提交 `out/`、`导出/`、`build_pkg/`、`release/`、日志或个人 `config.json` 路径。
3. 修改 Python 后至少执行：

   ```powershell
   python -m compileall -q .
   ```

4. 涉及 WPS 行为的改动，请在真实 WPS 演示上回归并在 PR 中写明验证结果。不要把无法在 WPS 上验证的行为写成“已通过”。
5. 新增第三方代码或素材时，请说明来源和许可证，确保与 MIT 兼容。

## 开发提示

- 先完全退出 WPS（含托盘），再启动 `python install_addin.py --start` 调试桥；改 `wps_addin/` 后重新安装或刷新 WPS 加载项。
- 所有操作请在**副本演示稿**上进行；原文件、正在汇报的文档不要作为实验对象。
- 写操作接口会检查本机 `Origin`；用浏览器直接调本地接口时注意跨站校验。
- 详细使用说明在 [README.md](README.md)，更新日志见 [CHANGELOG.md](CHANGELOG.md)。

## 许可证

贡献的代码、文档和素材默认以 [MIT License](LICENSE) 授权。
