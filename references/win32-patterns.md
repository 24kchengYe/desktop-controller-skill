# 可选示例

以下为旧版实现片段，仅供定位特定 API 或参数。以当前入口的权限、任务范围和现场版本为准。不要把示例视为授权、自动安装软件、删除文件、发布或发送材料。

### Pattern 2: Visual Feedback Loop

```
while not task_complete:
    1. Execute action (click, type, etc.)
    2. Take screenshot
    3. Analyze screenshot (Codex vision)
    4. Determine if action succeeded
    5. If failed → adjust and retry
    6. If succeeded → next action
```

### Pattern 3: Unicode Text Handling

For Chinese/CJK text, always use Unicode code points to avoid encoding issues:

```python
def text_to_char_codes(text):
    return ",".join(str(ord(c)) for c in text)

# In PowerShell, reconstruct from codes:
# [string]::new([char[]]@(20320,22909))  → "你好"
```

### Pattern 4: Clipboard Safety

```powershell
function Set-ClipboardSafe($text) {
    for ($i = 0; $i -lt 5; $i++) {
        try {
            [System.Windows.Forms.Clipboard]::Clear()
            Start-Sleep -Milliseconds 100
            [System.Windows.Forms.Clipboard]::SetText($text)
            return $true
        } catch {
            Start-Sleep -Milliseconds 300
        }
    }
    return $false
}
```

### Pattern 5: Window Position Calculation

Click coordinates are calculated relative to the app window:

```powershell
# Get window rect
$rect = New-Object Win32.RECT
GetWindowRect($hwnd, [ref]$rect)
$winW = $rect.Right - $rect.Left
$winH = $rect.Bottom - $rect.Top

# Chat app input area is typically at bottom-center
$inputX = $rect.Left + [int]($winW * 0.65)
$inputY = $rect.Bottom - [int]($winH * 0.12)
```

## Timing Guidelines

| Operation | Recommended Delay |
|-----------|------------------|
| After ShowWindow/SetForeground | 1000ms |
| After opening search | 600ms |
| After pasting search text | 2000ms |
| After selecting contact (Enter) | 2500ms |
| After clicking input area | 1000ms |
| After pasting message | 800ms |
| Between clipboard Clear and Set | 100ms |
