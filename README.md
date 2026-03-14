# AnyrouterLogin - 自动化登录与签到工具

AnyrouterLogin 是一个基于 Python 和 Playwright 开发的自动化脚本，旨在简化 `anyrouter.top` 平台的多账号登录、活跃度维护及签到流程。该工具通过 Excel 文件管理账号信息，并实时更新任务执行状态。

## 🌟 功能特性

- **多账号支持**：通过 `accounts.xlsx` 文件批量管理账号，支持无限扩展。
- **智能模拟登录**：自动处理系统公告弹窗，支持邮箱/用户名登录切换。
- **状态实时追踪**：执行完成后自动在 Excel 中更新状态并进行颜色标记（绿色表示成功，红色表示失败/封号）。
- **异常处理机制**：内置超时检测和异常捕获，确保脚本在个别账号失败时仍能继续运行。
- **安全模拟**：通过 `slow_mo` 延迟和随机等待时间模拟人类操作，降低被检测风险。

## 🛠️ 技术栈

- **Python 3.12+**
- **Playwright**: 核心自动化引擎，用于网页交互。
- **OpenPyXL**: 用于读取和写入 Excel 账号数据。

## 🚀 快速开始

### 1. 环境准备

确保您的系统中已安装 Python 3.12 或更高版本。

### 2. 安装依赖

克隆仓库后，安装所需的 Python 库：

```bash
pip install playwright openpyxl
```

安装 Playwright 所需的浏览器内核：

```bash
playwright install chromium
```

### 3. 配置账号

您可以手动创建一个名为 `accounts.xlsx` 的 Excel 文件，或者直接运行脚本，它将自动为您生成一个模板。

Excel 表格结构如下：

| Username (A列) | Password (B列) | Status (C列) |
| :--- | :--- | :--- |
| your_email@example.com | your_password | 待执行 |

### 4. 运行脚本

在终端中运行以下命令启动自动化流程：

```bash
python login.py
```

## 📂 项目结构

- `login.py`: 核心自动化逻辑实现。
- `accounts.xlsx`: 账号数据源及执行结果记录（自动生成/手动配置）。
- `login.html` / `console.html`: 网页结构参考快照（仅供开发参考）。

## ⚠️ 注意事项

- 本工具仅供学习和研究计算机视觉与自动化技术使用。
- 请遵守 `anyrouter.top` 的用户协议，合理使用自动化工具。
- 建议定期备份您的 `accounts.xlsx` 文件。

## 🤝 贡献与反馈

如果您在使用过程中遇到任何问题或有改进建议，欢迎提交 Issue 或 Pull Request。

## 📬 联系方式

- **GitHub**: [bestxiangest](https://github.com/bestxiangest)
- **Email**: [zzningg@qq.com](mailto:zzningg@qq.com)

---

*由 [bestxiangest](https://github.com/bestxiangest) 开发与维护*
