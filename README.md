# 教育学 268 本 SSCI 期刊：多维指标监测与智能选刊系统

**Education 268 SSCI Journals: Multi-Metric Monitor & Journal Selector**

🌐 **在线访问 / Live Website**: https://wcledutech.github.io/education-ssci-journals/

---

## 项目简介 / Overview

本项目汇总并核验了 Clarivate JCR **Education & Educational Research** 学科全部 **268 本 SSCI 期刊** 的多维投稿指标，提供纯前端交互式分析面板与每季度一键 Excel 同步工具链。

This project provides an interactive, offline-capable bibliometrics dashboard and smart journal selector covering all **268 SSCI journals** in Clarivate JCR *Education & Educational Research*, designed for effortless quarterly updates from Excel.

### 核心功能 / Key Features

- **多维指标覆盖 / Comprehensive Metrics**：2025 JIF & JCI、JCR 分区（Q1–Q4）、14 大研究方向与 47 个细分标签、2022–2025 年及 2026 至今（OpenAlex）发文趋势、初审/外审/录用周期、官方录用率、完整字数限制与投稿系统。
- **五大交互视图 / 5 Interactive Tabs**：
  1. 生态四象限与散点图（Quadrant & Scatter：JIF vs 初审速度 / 录用率 / 发文扩刊率 / JCI）
  2. 268 刊完整证据总表（支持多条件组合筛选、稿件字数自动适配、多刊横向对比、收藏与个人投稿笔记）
  3. 智能选刊与 5 维权重模拟器（Weighted Journal Selector）
  4. 14 大子领域全景对比与一键钻取（14 Subfields Overview）
  5. 季度更新与版本中心（支持拖拽新版 `.xlsx` 离线解析更新、导出最新 Excel 与快照回滚）
- **官网指标全量复核 / Official-Site Re-check (2026-12-14)**：逐刊比对 268 本期刊的出版社官网（Sage / T&F / Elsevier / Wiley / Springer / OUP / Emerald / Cambridge 等），覆盖 JIF、审稿周期、录用率、字数限制、投稿系统与 ISSN；每项修改均经独立智能体二次复核后才写入，完整证据（来源 URL 与官网原文摘录）见 Excel《官网指标复核日志》与《官网指标复核汇总》。
- **一键中/英文双语切换 / One-Click Bilingual Toggle**：右上角 `[A|文]` 按钮支持中文界面（期刊名保持英文）与纯英文界面无缝切换，并支持深色/浅色双主题。

---

## 目录结构 / Repository Structure

| 文件 / 目录 | 说明 / Description |
| :--- | :--- |
| `index.html` | 交互式主网页（纯静态离线架构，支持直接双击打开或 GitHub Pages 部署） |
| `journals_data.js` | 结构化 268 刊数据文件（由 Excel 自动同步生成） |
| `Education_JCR_latest_refresh_2026-06-26.xlsx` | 经核验的 268 刊主数据表（含 2026 至今 OpenAlex 发文量与核验日志） |
| `sync_excel_to_web.py` / `一键从Excel更新网页数据.bat` | 季度 Excel 一键同步重建 `journals_data.js` 工具 |
| `vendor/` | 离线版 SheetJS (`xlsx.full.min.js`) 与字数限制英文映射表 (`wl_en_map.json`) |
| `README_季度维护与使用指南.md` | 详细的每季度数据更新与离线使用手册 |

---

## 季度维护与本地更新 / Quarterly Updates

详见 [README_季度维护与使用指南.md](./README_季度维护与使用指南.md)。在本地运行 `一键从Excel更新网页数据.bat` 更新完 `journals_data.js` 后，执行以下命令即可同步到 GitHub 与在线网站：

```bash
git add -A
git commit -m "Quarterly update"
git push
```
