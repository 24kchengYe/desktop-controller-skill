---
name: desktop-controller
description: 用于 Windows 原生应用的专门 Win32 操作、窗口定位及故障排查。优先可用的专用连接器和当前桌面控制工具。
---

# Windows 桌面操作

先检查当前可见应用、窗口标题及进程归属，确认目标窗口与接收对象。焦点变化、窗口移动和缩放调整后重新定位。仅在现有工具不能完成目标时考虑 `scripts/desktop_control.py` 或 `scripts/app_registry.py`。

需要时查 [Win32 示例](references/win32-patterns.md)。尽量使用可访问性元素和 Unicode 输入。确需剪贴板时保护原有内容，避免记录其文本。操作后复查可见结果。对发送、发布或覆盖操作先检查授权，结果未明时不要重复提交。

浏览器任务不假设 Chrome 调试端口、用户目录或登录状态。仅在确有对应会话时用 `scripts/playwright_control.py`。连接失败先核实端点，不强关、重启用户的浏览器或改写启动参数。
