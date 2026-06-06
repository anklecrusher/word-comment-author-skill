# Word Comment Author Skill

这是一个 Codex skill，用来设置、检查和回退 Microsoft Word 的批注/修订作者名。

它适合处理这种情况：Word 右上角 Microsoft 365 账号名可能会被云端同步覆盖，但你只想控制新建批注、修订记录、文档作者信息里显示的名字。

## 包含内容

- `SKILL.md`：Codex skill 说明。
- `agents/openai.yaml`：Codex UI 元数据。
- `scripts/set-word-comment-author.vbs`：通过 Word COM 接口设置作者名的脚本。

## 设置批注作者名

默认示例是把新批注作者设为 `Guo Ning`，缩写设为 `GN`：

```powershell
cscript //nologo "scripts\set-word-comment-author.vbs" "Guo Ning" "GN"
```

脚本会做这些事：

- 设置 Word 的 `UserName`。
- 设置 Word 的 `UserInitials`。
- 打开 `UseLocalUserInfo=True`，也就是 Word 里的“无论是否登录 Office，始终使用这些值”。
- 同步写入常见 Office/Word 注册表位置，提升持久性。

如果 Word 已经打开，脚本会连接当前 Word 实例，不会关闭你的文档。如果 Word 没打开，脚本会后台启动 Word，写入设置后退出。

## 检查当前设置

```powershell
cscript //nologo "scripts\set-word-comment-author.vbs" --check
```

你会看到类似：

```text
UserName=Guo Ning
UserInitials=GN
UseLocalUserInfo=True
```

## 回退方法

### 1. 只是不再强制本地作者名

```powershell
cscript //nologo "scripts\set-word-comment-author.vbs" --follow-signin
```

注意：这个命令只会把 `UseLocalUserInfo` 设为 `False`，让 Word 后续跟随登录账号。它不会清除本地 `UserName` 字段里之前写入的自定义名字。

### 2. 完全恢复到账户名，并清掉本地自定义名残留

如果你不希望本机再保留之前的自定义名，使用这个模式：

```powershell
cscript //nologo "scripts\set-word-comment-author.vbs" --restore-account "账户显示名" "缩写"
```

例如：

```powershell
cscript //nologo "scripts\set-word-comment-author.vbs" --restore-account "靖轩 巩" "靖轩"
```

这个模式会：

- 把 Word 本地 `UserName` 改回账户显示名。
- 把 Word 本地 `UserInitials` 改回指定缩写。
- 设置 `UseLocalUserInfo=False`。
- 同步更新常见 Office/Word 注册表位置。
- 删除策略级 `uselocal` 覆盖项（如果存在）。

回退后建议检查：

```powershell
cscript //nologo "scripts\set-word-comment-author.vbs" --check
reg query "HKCU\Software\Microsoft\Office" /f "旧自定义名" /s
```

如果第二条命令返回 0 个匹配，就说明 Office 注册表里已经找不到旧自定义名。

## 注意事项

- 这个 skill 影响的是新建批注和新修订。已经写进 `.docx` 文件里的旧批注作者名不会自动改变。
- 如果要批量改已有批注作者，需要单独处理 `.docx` 文件内部的评论 XML 和文档属性。
- Word 右上角账号名和批注作者名不是同一个东西。右上角账号名可能来自 Microsoft 365 云端资料；本 skill 主要控制 Word 本地批注/修订作者名。
- 在 PowerShell 受限语言模式下，直接用 PowerShell 创建 Word COM 对象可能失败，所以这里使用 VBS 脚本执行。
