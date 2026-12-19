# 发现与决策

## 需求
用户要求：拆分风险四色等级与一般/重大隐患等级；明确重大隐患须按法定判定标准人工确认；补齐 `待整改 → 待验收 → 已闭环` 和 `驳回重改`；增加整改说明、整改后照片、验收人/意见；导出带前后缩略图的 Excel 或标准整改通知单；接入可由用户添加的本地法规知识库；视觉提取后检索本地标准，未命中回退人工复核；支持单图多隐患拆单；新增类别占比、区域排行、逾期数、平均闭环时长看板。

## 研究发现
- 现有应用为单文件 `app.py`，SQLite 文件固定为 `hazards.sqlite3`。
- 原字段：`risk_level` 混放一般/重大和红橙黄蓝；状态只有 `待整改`、`已闭环`；只有上报照片 `photo`。
- 原 `change_record` 直接把待整改改为已闭环；原 `excel_file` 只输出文字列，不取照片。
- `parse_result`、`identify`、`insert_record`、`load_records`、`record_card`、`ledger_tab` 是主要共享调用点，不能只改 UI。
- 依赖仅有 Streamlit/OpenAI/pandas/openpyxl/Pillow，可用标准库 `sqlite3/json/zipfile` 和已有 Office 能力，不需新增依赖。

## 技术决策
| 决策 | 理由 |
|------|------|
| 新增风险四色字段 `risk_color`、隐患法定等级字段 `hazard_level`，旧值按值映射回填 | 保留现有数据库和老导出可读性 |
| 迁移使用 `PRAGMA table_info` + `ALTER TABLE ADD COLUMN` | 增量、幂等、不会删除旧记录/照片 |
| 整改前后照片用 `photo` / `rectified_photo`，均压缩到可导出大小 | 避免原图进入数据库和 Excel，仍能形成证据链 |
| Excel 用 openpyxl 图片对象插入缩略图；新增通知单为 docx 生成，PDF 转换失败时仍能下载 Word | 用户至少得到标准可编辑文档，避免引入新依赖 |
| 法规 JSON 采用候选记录结构：`id,title,issuer,year,scope,keywords,article_hint,text,source_url` | 用户可直接补充，搜索结果可追溯，条号不确定时不编造 |

## 资源
- 现有源码：`E:\DSHwork\app.py`
- 依赖：`E:\AIAudio\requirements.txt`

## 未决/风险
- 具体法规条号在不同版本、专业场景下可能变化；知识库必须把“条款提示”与“法定认定结论”分开，并在 UI 中持续提示人工确认。
- Streamlit 版本/运行环境未在本地启动；先做 `py_compile` 和纯函数临时数据测试，界面交互用代码路径检查。
