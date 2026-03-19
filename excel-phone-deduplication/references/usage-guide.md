# 使用指南

## 目录
- [快速开始](#快速开始)
- [参数说明](#参数说明)
- [常见场景](#常见场景)
- [注意事项](#注意事项)

## 概览
本指南详细说明 `deduplicate_phone.py` 脚本的使用方法，包括参数说明、常见使用场景和注意事项。

## 核心内容

### 快速开始

**基本用法**：
```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./input.xlsx \
  --output_file ./output.xlsx \
  --column_name "客户真实号码"
```

这条命令会：
1. 读取 `input.xlsx` 文件
2. 对"客户真实号码"列进行去重，保留第一条记录
3. 将结果保存到 `output.xlsx`
4. 显示去重统计信息

### 参数说明

| 参数 | 必需 | 说明 | 可选值 | 默认值 |
|------|------|------|--------|--------|
| `--input_file` | 是 | 输入 Excel 文件路径 | 有效的文件路径 | - |
| `--output_file` | 是 | 输出 Excel 文件路径 | 有效的文件路径 | - |
| `--column_name` | 是 | 需要去重的列名 | Excel 表格中存在的列名 | - |
| `--keep` | 否 | 保留策略 | `first`（保留第一条），`last`（保留最后一条） | `first` |

### 常见场景

#### 场景 1：通话记录去重
**需求**：去除通话记录表中重复的客户电话号码

**命令**：
```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./通话记录.xlsx \
  --output_file ./通话记录_去重.xlsx \
  --column_name "客户真实号码"
```

**输出示例**：
```
正在读取文件: ./通话记录.xlsx
原始数据行数: 100
去重列: 客户真实号码
保留策略: first
去重后行数: 80
删除重复记录数: 20
重复率: 20.00%
正在保存到: ./通话记录_去重.xlsx
去重完成！
```

#### 场景 2：客户列表去重（保留最新记录）
**需求**：去除客户列表中重复的客户ID，保留最后一条记录（最新信息）

**命令**：
```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./客户列表.xlsx \
  --output_file ./客户列表_去重.xlsx \
  --column_name "客户ID" \
  --keep last
```

**说明**：使用 `--keep last` 参数会保留每个ID的最后一条记录，通常对应最新更新的信息。

#### 场景 3：订单列表去重
**需求**：去除订单列表中重复的订单号

**命令**：
```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./订单列表.xlsx \
  --output_file ./订单列表_去重.xlsx \
  --column_name "订单号"
```

#### 场景 4：处理带空格的列名
**需求**：列名包含特殊字符或空格

**命令**：
```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./data.xlsx \
  --output_file ./data_去重.xlsx \
  --column_name "Customer Phone Number"
```

**注意**：列名需要用引号括起来，确保空格被正确识别。

### 注意事项

#### 文件格式
- 输入文件必须是 `.xlsx` 或 `.xls` 格式的 Excel 文件
- 确保文件未被其他程序占用（如 Excel 打开）

#### 列名要求
- 列名必须与 Excel 文件中的列名完全一致（包括大小写）
- 如果列名错误，脚本会提示可用的列名列表

#### 保留策略
- `first`（默认）：保留每个重复值的第一条记录
- `last`：保留每个重复值的最后一条记录
- 如果数据按时间排序，`last` 通常对应最新的记录

#### 数据备份
- **重要**：去重操作会生成新文件，不会修改原文件
- 建议在执行前备份原始文件
- 输出文件路径不要与输入文件相同，避免数据丢失

#### 性能考虑
- 对于大型文件（超过10万行），处理可能需要较长时间
- 脚本使用 pandas 和 openpyxl，对内存有一定要求

## 示例

### 示例 1：基本去重
**输入文件**：`phone_data.xlsx`
**输出文件**：`phone_data_clean.xlsx`
**去重列**：客户真实号码

```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./phone_data.xlsx \
  --output_file ./phone_data_clean.xlsx \
  --column_name "客户真实号码"
```

**结果**：
```
==================================================
去重摘要
==================================================
原始记录数: 28
去重后记录数: 25
删除记录数: 3
==================================================
```

### 示例 2：保留最新记录
**输入文件**：`customers.xlsx`
**输出文件**：`customers_latest.xlsx`
**去重列**：客户ID
**保留策略**：last

```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
  --input_file ./customers.xlsx \
  --output_file ./customers_latest.xlsx \
  --column_name "客户ID" \
  --keep last
```

### 示例 3：查看帮助信息
```bash
python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py --help
```

## 错误处理

### 常见错误

**错误 1：文件不存在**
```
错误: 输入文件不存在: ./data.xlsx
```
**解决**：检查文件路径是否正确，确保文件存在于指定位置

**错误 2：列名不存在**
```
错误: 列 '客户号' 不存在于文件中。
可用的列名: 客户ID, 客户姓名, 客户电话, ...
```
**解决**：检查列名是否正确，使用提示中的可用列名

**错误 3：文件被占用**
```
错误: 处理文件时发生错误: Permission denied
```
**解决**：关闭可能打开该文件的程序（如 Excel），然后重试

## 约束与注意事项

1. **数据完整性**：去重会删除重复记录，请确保在执行前备份数据
2. **列名匹配**：列名必须完全匹配，区分大小写
3. **内存要求**：处理大文件时需要足够的内存
4. **文件权限**：确保有读取输入文件和写入输出文件的权限
