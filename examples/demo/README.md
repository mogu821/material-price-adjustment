# 示例说明

- `data/`：虚构的清单量、浇筑记录；公开的延安信息价。
- `project.json`：示例配置（基准价（除税）＝清单价）。
- `contract.md` / `assumptions.md`：示例合同条款与假设。
- `expected/`：参考输出（由 `scripts/build_workbook.py` 生成）。
- `output/`：运行生成目录（已在 `.gitignore` 中忽略）。

重新生成：

```bash
python scripts/make_demo.py
python scripts/build_workbook.py --project examples/demo/project.json
python scripts/validate.py --project examples/demo/project.json
```
