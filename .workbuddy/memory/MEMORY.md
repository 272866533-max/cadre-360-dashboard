# WorkBuddy 项目长期记忆

## 技术经验

### 大 Excel 文件处理方案
**场景**：处理超过 10000 行或单 sheet 超过 5MB 的 xlsx 文件时，openpyxl 容易内存溢出（OOM）

**解决方案**：直接操作 OOXML XML（zipfile + lxml）
- 预加载源文件所有 zip entries 到内存，避免重复 IO
- 按业务组合批量处理 sheet XML，减少解析次数
- 行删除后必须更新：
  - `<row>` 元素的 `r` 属性（行号）
  - `<c>` 元素的 `r` 属性（单元格引用，如 A1、B2）
  - `<dimension>` 的 `ref` 属性（数据范围，如 A1:D100）
  - `<autoFilter>` 的 `ref` 属性（筛选范围）
- 优势：内存占用降低 80%+，处理速度提升 3-5 倍

**参考实现**：`/Users/mac/WorkBuddy/2026-07-24-09-07-07/split_by_dept.py`

## 项目记录

### 组织能力评估表拆分（2026-07-24）
- **源文件**：`/Users/mac/Downloads/组织能力评估表-课程脱敏数据.xlsx`
- **输出目录**：`/Users/mac/WorkBuddy/2026-07-24-09-07-07/组织能力评估表-拆分结果/`
- **规模**：126 个表（18 部门组合 × 7 sheet）
- **关键逻辑**：
  - 数据表按部门列过滤行
  - 辅助表仅清除 O/P 列
  - 孤儿行（有二级无三级）保留在二级表
- **验证**：所有行数校验通过 ✓
- **脚本位置**：`/Users/mac/WorkBuddy/2026-07-24-09-07-07/split_by_dept.py`
