# GitLab 提交记录导出器

从 `.env` 读取 Token、仓库、分支和时间范围，一条命令导出经过排版的 Excel 提交记录：

```powershell
.\export.cmd
```

输出文件默认位于 `export_file/YYYY-MM-DD.xlsx`，日期为执行导出的当天日期。同一天重复执行会更新同名文件。

## 环境要求

需要 Node.js 18 或更高版本。`export.cmd` 会自动查找 Node，并在依赖缺失时通过 pnpm 完成首次安装。

也可以使用标准包管理器命令：

```powershell
pnpm export
```

如果使用 npm，则先执行 `npm install`，之后使用 `npm run export`。

## 配置

复制 `.env.example` 的字段到 `.env`，填写自己的值：

```dotenv
GIT_LAB_TOKEN=glpat-your-token
GIT_LAB_URL=https://gitlab.example.com/group/project.git
GIT_BRANCH=main
START_DATE=2026-08-01
END_DATE=2026-08-20
```

字段说明：

| 字段 | 是否必填 | 说明 |
| --- | --- | --- |
| `GIT_LAB_TOKEN` | 私有仓库必填 | 建议使用只具备 `read_api` 权限的访问令牌 |
| `GIT_LAB_URL` | 是 | 项目页、HTTPS/SSH 克隆地址均可 |
| `GIT_BRANCH` | 否 | 分支、标签或提交 SHA；不填则使用项目默认分支 |
| `START_DATE` | 是 | 开始日期或 ISO 8601 时间 |
| `END_DATE` | 是 | 结束日期或 ISO 8601 时间 |
| `WITH_STATS` | 否 | 是否导出新增、删除和总变更行数，默认 `true` |
| `GIT_LAB_API_URL` | 否 | GitLab 部署在子路径时可显式指定 API 地址 |
| `EXPORT_DIRECTORY` | 否 | 输出目录，默认 `export_file` |

日期值按本机时区解释。`START_DATE=2026-08-01` 从当天 `00:00:00` 开始，`END_DATE=2026-08-20` 包含当天直至 `23:59:59.999`。

## Excel 输出

脚本使用 ExcelJS 生成 `.xlsx`，包含：

- 仓库、分支、时间范围、提交数量和代码变更汇总
- 筛选按钮与冻结表头
- 可点击的 GitLab 提交链接
- 日期、数字、列宽、交替行色和打印布局
- UTF-8 中文内容，无需手工转换编码

## 临时覆盖配置

`.env` 是默认配置源，命令行参数优先级更高。例如临时导出另一个分支：

```powershell
.\export.cmd --ref develop
```

也可继续导出 CSV 或 Markdown：

```powershell
.\export.cmd --format csv
.\export.cmd --format markdown
```

运行 `.\export.cmd --help` 查看完整参数。

## 安全与容错

- `.env` 已被 `.gitignore` 排除，不会进入版本库。
- Token 只通过 `PRIVATE-TOKEN` 请求头发送，不写入导出文件或日志。
- 自动处理 GitLab API 分页、限流和临时服务错误；默认最多重试 3 次。
- 同源重定向才会继续请求，避免 Token 被发送到其他站点。

运行测试：

```powershell
pnpm test
```
