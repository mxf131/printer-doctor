# 打印机诊断助手 (Printer Doctor)

> Windows 打印机"连上了却不打印"？按固定排查链路一键诊断并修复。

一个单文件 Python 小工具：把 Windows 打印故障的排查流程（**队列 → 端口网络 → 设备状态 → 纸张配置 → 事件日志 → 修复动作**）固化成本地 Web 界面 + 命令行报告。只依赖 Windows 自带 PowerShell，**无需安装任何第三方 Python 库**。

## 功能

### 7 项自动诊断

| 检查项 | 排查内容 |
|---|---|
| 打印后台服务 | Print Spooler 是否运行、启动类型 |
| 目标打印机 | 名称 / 驱动 / 端口 / 状态 / 是否默认 |
| 打印队列 | 识别卡死任务（`Paused` / `Retained` / `Error` / 0 字节 0 页） |
| 端口与网络 | 端口类型、ping、9100/80/443/515/631 连通性、Web 识别设备 |
| 设备状态 | 读取 HP 状态页 `DevMgmt/ProductStatusDyn.xml`，翻译 `ready` / `processing` / `mediaPrompt` / 碳粉极低 等 |
| 纸张配置一致性 | 驱动默认纸张 vs 用户级 DevMode vs 系统默认 DevMode，专抓 **Letter 与 A4 打架** |
| 历史打印错误 | 近 14 天 `PrintService/Admin` 日志，解读 14007、错误 2 等常见错误码 |

### 修复动作（需手动点击触发）

- **清空队列**：删除卡死/滞留的打印任务
- **默认纸张改 A4**：修正 `PrintConfiguration` + 用户级 `DevModePerUser`（原值自动备份到 `backups/`）
- **打印测试页**：发送纯文本测试页并回报队列/设备状态
- **打印指定文档**：调用 Word COM 将 `.doc/.docx` 打开并打印到目标打印机
- **重启 Spooler**（需管理员权限）

### 其他

- 诊断结果可一键导出 Markdown 报告
- 提供命令行模式，适合脚本化/远程排查

## 环境要求

- Windows 10 / 11
- Python 3.8+（仅标准库）
- Windows PowerShell 5.1（系统自带）
- 可选：Microsoft Word（仅「打印指定文档」功能需要）
- HP 打印机可获得最完整的设备状态信息（LEDM 接口）；其他品牌会自动降级为端口/队列/纸张/日志检查

## 使用方法

### 1. 启动 Web 界面

```bash
python printer_doctor.py
```

默认在 `http://127.0.0.1:8765/` 启动并自动打开浏览器。自定义端口：

```bash
python printer_doctor.py --port 9000
```

### 2. 命令行诊断

```bash
python printer_doctor.py --cli
python printer_doctor.py --cli --printer "HP LaserJet MFP M227fdn"
```

### 3. 参数

| 参数 | 说明 |
|---|---|
| `--cli` | 命令行诊断模式（不启动 Web） |
| `--printer NAME` | 指定打印机名称，默认取系统默认打印机 |
| `--port N` | Web 服务端口，默认 8765 |
| `--no-browser` | 启动 Web 时不要自动打开浏览器 |

## 典型排查案例

以 **HP LaserJet MFP M227fdn** 为例，一次真实的"连上了但不打印"排查过程：

1. **队列**：发现任务卡在 `Paused, Printing, Retained`、大小 0 字节 → 清空队列
2. **端口网络**：ping 通、9100/80/443/515/631 全开，但 Web 状态页无响应
3. **设备状态**：`mediaPrompt` —— 面板提示"将介质装入纸盒 1：普通纸 **Letter**，或按 [OK] 使用可用介质"
4. **纸张配置**：驱动默认纸张已是 A4，但 **用户级 DevMode (`HKCU\Printers\DevModePerUser`) 里的纸张代码仍是 Letter(1)**，Word 打印时按旧 DevMode 请求 Letter，而纸盒里是 A4 → 触发面板等待提示
5. **修复**：把用户级 DevMode 纸张代码改为 A4(9) 并修正宽高（2970×2100），打印机面板按【OK】解除提示，文档正常打出
6. **补充**：HP 面板等待提示无法通过远程协议（EWS/IPP/PJL/LPD/SNMP）代替按键，需人工在打印机面板按【OK】或【取消】

## 工作原理

- 所有查询通过 `powershell.exe -NoProfile -NonInteractive -Command` 执行，输出 UTF-8 JSON
- 网络探测使用 Python `socket` / `urllib`，不依赖外部命令（ping 除外）
- DEVMODE 纸张代码位于二进制偏移：`dmOrientation=76`、`dmPaperSize=78`、`dmPaperLength=80`、`dmPaperWidth=82`（单位 0.1mm）
- 修改用户级 DevMode 前会把原始二进制备份到 `backups/devmode_<时间戳>.bin`

## 安全说明

- 诊断流程**只读**，不会修改系统或打印机配置
- 修复动作必须由用户在界面手动点击触发
- 修改 `DevModePerUser` 注册表值前自动备份原值
- 「重启 Spooler」需要管理员权限，普通权限下会返回明确提示
- 工具仅监听 `127.0.0.1`，不对外网开放

## 文件结构

```
printer_doctor.py    # 全部代码（单文件，含 Web 前端）
backups/             # 修改 DevMode 时自动生成的原值备份（已 gitignore）
README.md
LICENSE
.gitignore
```

## License

[MIT](LICENSE)
