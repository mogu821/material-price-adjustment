# Contributing

感谢关注！欢迎提 Issue 或 PR。

## 适合贡献的方向

- 补充其他城市/省份的信息价来源与抓取说明（尤其是钢材期次、税率变化）。
- 增加不同省份的清单/人材机导出格式适配。
- 改进强度归并、钢筋规格分组、泵送/自卸价差处理。
- 增加测试用例、校验规则、Excel 模板与截图。
- 改进文档与中英文翻译。

## 提交前

1. 不提交真实项目的合同、清单、对账单等敏感文件；示例请用虚构数据或公开信息价。
2. 运行 `python scripts/build_workbook.py --project examples/demo/project.json` 和 `python scripts/validate.py --project examples/demo/project.json`，确保通过。
3. 说明变更内容、影响范围和测试方式。

## 许可

贡献即表示同意以 MIT 协议发布。
