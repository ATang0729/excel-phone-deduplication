---
name: excel-phone-deduplication
description: 对Excel文件中的指定列进行去重，保留首条或末条记录；当用户需要去除重复的电话号码、客户ID或其他唯一标识时使用
dependency:
  python:
    - pandas>=2.0.0
    - openpyxl>=3.1.0
---

# Excel 电话号码去重

## 任务目标
- 本 Skill 用于：对 Excel 文件中的指定列进行去重处理，每个值仅保留一条记录
- 能力包含：按列去重、选择保留策略（首条/末条）、显示去重统计、处理 Excel 文件
- 触发条件：用户需要去除 Excel 中的重复电话号码、客户ID或其他唯一标识

## 前置准备
- 依赖说明：scripts 脚本所需的依赖包及版本
  ```
  pandas>=2.0.0
  openpyxl>=3.1.0
  ```

## 操作步骤
- 标准流程：
  1. **准备输入文件**
     - 确认输入的 Excel 文件路径正确
     - 确认需要去重的列名
  2. **执行去重操作**
     - 调用 `scripts/deduplicate_phone.py` 处理 Excel 文件
     - 指定输入文件、输出文件、去重列名和保留策略
  3. **验证结果**
     - 检查输出的 Excel 文件
     - 查看去重统计信息，确认符合预期

- 可选分支：
  - 当需要保留最新记录时：设置 keep 参数为 'last'
  - 当需要保留最早记录时：设置 keep 参数为 'first'（默认）

## 资源索引
- 必要脚本：见 [scripts/deduplicate_phone.py](scripts/deduplicate_phone.py)（用途与参数：Excel 文件去重处理，支持指定列和保留策略）
- 领域参考：见 [references/usage-guide.md](references/usage-guide.md)（何时读取：需要了解详细使用方法和示例时）

## 注意事项
- 仅在需要时读取参考，保持上下文简洁。
- 去重操作是文件级操作，建议先备份原文件。
- 脚本会自动检查输入文件和列名的有效性。
- 去重统计信息包括：原始行数、去重后行数、删除的重复记录数。

## 使用示例

### 示例 1：对通话记录中的客户真实号码去重
- **功能说明**：去除通话记录表中重复的客户电话号码，每个号码保留一条记录
- **执行方式**：调用脚本执行
- **关键参数**：
  - input_file: ./通话记录表.xlsx
  - output_file: ./通话记录表_去重.xlsx
  - column_name: 客户真实号码
  - keep: first（默认）
- **示例代码**：
  ```bash
  python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
    --input_file ./通话记录表.xlsx \
    --output_file ./通话记录表_去重.xlsx \
    --column_name "客户真实号码" \
    --keep first
  ```

### 示例 2：对客户列表中的ID去重，保留最新记录
- **功能说明**：去除客户列表中重复的客户ID，保留最后一条记录（最新信息）
- **执行方式**：调用脚本执行
- **关键参数**：
  - input_file: ./客户列表.xlsx
  - output_file: ./客户列表_去重.xlsx
  - column_name: 客户ID
  - keep: last
- **示例代码**：
  ```bash
  python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
    --input_file ./客户列表.xlsx \
    --output_file ./客户列表_去重.xlsx \
    --column_name "客户ID" \
    --keep last
  ```

### 示例 3：对订单列表中的订单号去重
- **功能说明**：去除订单列表中重复的订单号，每个订单号保留一条记录
- **执行方式**：调用脚本执行
- **关键参数**：
  - input_file: ./订单列表.xlsx
  - output_file: ./订单列表_去重.xlsx
  - column_name: 订单号
  - keep: first（默认）
- **示例代码**：
  ```bash
  python3 /workspace/projects/excel-phone-deduplication/scripts/deduplicate_phone.py \
    --input_file ./订单列表.xlsx \
    --output_file ./订单列表_去重.xlsx \
    --column_name "订单号"
  ```
