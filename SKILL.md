---
name: doris-nebula-etl
description: Doris 到 NebulaGraph 图库数据导入 ETL 脚本生成器。当用户需要：(1)根据 Excel 配置表生成 Python ETL 脚本 (2)将 Doris 库表数据转换为 Nebula 图库导入脚本 (3)处理 cm_device 等图库标签的数据转换 (4)按指定标签名筛选生成单独脚本 (5)生成 Doris 导入 Nebula 的 handler 脚本 时触发。触发词：生成ETL脚本、图库导入、doris转nebula、hanler_xxx.py、检查标签数据、数据检查报告、标签有值报告、运行ETL、执行导入、一键导入。
---

# Doris → NebulaGraph ETL 脚本生成器

## 数据源

配置文件固定存储于 `data/图库配置文件.xlsx`，脚本默认读取该文件

## Excel 列映射

| 列号 | 字段 | 说明 |
|------|------|------|
| G (7) | 图库标签 | 目标 Nebula TAG 名称 |
| H (8) | 对应3.0表 | Doris 源表名（如 CM_DEVICE） |
| L (12) | SPEC_ID | 必填条件 |
| M (13) | NETWORK_ROLE_ID | 可选条件 |
| N (14) | DEVICE_TYPE_ID | 可选条件 |
| O (15) | APPLY_NET_ID | 可选条件 |
| P (16) | OWNER_NET_ID | 可选条件 |
| Q (17) | USE_TYPE_ID | 可选条件 |
| R (18) | VIRTUAL_REAL_ID | 可选条件 |
| S (19) | POOL_TYPE_ID | 可选条件 |

数据从第4行开始（1=说明, 2=主表头, 3=条件字段子表头）。含中文的单元格自动提取数字。

## 使用流程

### 1. 运行生成脚本

```bash
# Node.js 版（推荐）
node ~/.qclaw/skills/doris-nebula-etl/scripts/generate_etl.js [选项]

# Python 版（需 openpyxl）
python ~/.qclaw/skills/doris-nebula-etl/scripts/generate_etl.py [选项]
```

两个脚本都**默认读取同目录下的 `图库配置文件.xlsx`**，也可手动指定路径。

### 2. 选项

| 选项 | 说明 |
|------|------|
| `<excel_path>` | 指定 Excel 路径（默认同目录 图库配置文件.xlsx） |
| `--source, -s` | 筛选数据源（默认 CM_DEVICE） |
| `--tag, -t` | 指定单个标签，仅生成该标签脚本 |
| `--list, -l` | 列出所有标签（不生成文件） |
| `-o` | 自定义输出路径 |

### 3. 常用命令示例

```bash
# 生成全部 CM_DEVICE 标签
node generate_etl.js

# 只生成某个标签
node generate_etl.js --tag TAG_CM_DEVICE_5GNRF_HNRF -o hanler_5gnrf_hnrf.py

# 查看所有可用标签
node generate_etl.js --list

# 换一个 Excel 文件
node generate_etl.js /path/to/other.xlsx --source CM_DEVICE
```

## 输出格式

与原始 `hanler_cm_device.py` 格式完全一致：

```python
#!/usr/bin/env python3
# --*-- conding:utf-8 --*--
from doris_to_nebula import *

model_vertex_cm_device=[
    {"name": "TAG_XXX", "spec_id": 1024600001},
    {"name": "TAG_YYY", "spec_id": 1024600001, "network_role_id": 102282},
]

if __name__ == "__main__":
    init_nebula_pool()
    for dataDict in model_vertex_cm_device:
        baseSql = f'''select ... from CM_DEVICE where spec_id = {dataDict['spec_id']} '''
        if dataDict.get('network_role_id',''):
            baseSql = baseSql + f''' and network_role_id={dataDict['network_role_id']} '''
        # ... 其他条件字段动态拼接
        insertSql = f'''insert vertex {dataDict['name']} (...) VALUES '''
        insertSqlValue = ''' ... '''
        handler_data(dataDict['name'], baseSql, insertSqlValue, insertSql)
```

## 功能二：标签数据检查报告

生成 Python 脚本，逐个检查每个标签在 Doris 库中是否有数据，输出有值/无值报告。

### 使用方式

```bash
node ~/.qclaw/skills/doris-nebula-etl/scripts/generate_check_report.js [选项]
```

### 选项

与 `generate_etl.js` 选项一致：`--source`、`--tag`、`-o`、`--list`

### 常用命令

```bash
# 生成全部标签的检查脚本
node generate_check_report.js -o check_report_cm_device.py

# 只检查某个标签
node generate_check_report.js --tag TAG_CM_DEVICE_HOST_SERVER -o check_host_server.py

# 查看所有标签
node generate_check_report.js --list
```

### 输出格式

```python
#!/usr/bin/env python3
from doris_to_nebula import *

check_tags_cm_device=[
    {"name": "TAG_XXX", "spec_id": 1024600001, "network_role_id": 102282},
]

def check_tags():
    init_doris_pool()
    # 对每个标签执行 COUNT(*) 查询
    # 输出表格：序号 | 标签名 | 条件数 | 记录数 | 状态
    # 汇总：有数据/无数据/异常
    # 列出所有无数据标签
```

### 运行效果示例

```
🔍 开始检查 160 个标签在 Doris 库中的数据情况...

--------------------------------------------------------------------------------
序号  标签名                                         条件数      记录数  状态
--------------------------------------------------------------------------------
   1  TAG_CM_DEVICE_5GNRF_HNRF                          2        128  ✅ 有数据
   2  TAG_CM_DEVICE_5GSCP_HSCP                          2          0  ❌ 无数据
   ...
--------------------------------------------------------------------------------

📊 汇总: 共 160 个标签, 有数据 120 个, 无数据 35 个, 异常 5 个

❌ 以下标签在 Doris 中无数据:
   - TAG_CM_DEVICE_5GSCP_HSCP
   ...
```

---

## 功能三：一键生成并执行

自动生成 Python 脚本并直接运行，无需手动操作。

### 前置条件

生成的 Python 脚本依赖 `doris_to_nebula.py` 模块和数据库连接，需要：

1. **运行时目录**：包含 `doris_to_nebula.py` 的目录（含 Doris/Nebula 连接配置）
2. **Python 依赖**：`pymysql`, `pandas`, `nebula3-python` 等
3. **网络**：能访问 Doris 和 Nebula Graph 数据库

设置运行时目录（二选一）：
```bash
# 方式1：环境变量
set DORIS_ETL_RUNTIME=D:\产品材料\...\doris-to-nebula

# 方式2：命令行参数
node run_etl.js etl TAG_XXX --runtime D:\产品材料\...\doris-to-nebula
```

### 使用方式

```bash
node ~/.qclaw/skills/doris-nebula-etl/scripts/run_etl.js <command> [选项]
```

### 命令

| 命令 | 说明 |
|------|------|
| `etl <tag>` | 生成并运行指定标签的 ETL 导入脚本 |
| `check [tag]` | 生成并运行数据检查报告（可选指定标签） |
| `list` | 列出所有可用标签 |

### 选项

| 选项 | 说明 |
|------|------|
| `--runtime <path>` | 指定 Python 运行时目录 |
| `--dry-run` | 只生成脚本，不执行 |
| `--source <name>` | 数据源表名（默认 CM_DEVICE） |

### 常用命令

```bash
# 列出所有标签
node run_etl.js list

# 生成并运行单个标签的 ETL
node run_etl.js etl TAG_CM_DEVICE_ROUTER_PE

# 生成并运行全量检查报告
node run_etl.js check

# 只生成不执行（dry-run）
node run_etl.js etl TAG_CM_DEVICE_ROUTER_PE --dry-run

# 指定运行时目录
node run_etl.js check --runtime D:\doris-to-nebula
```

### 执行流程

```
run_etl.js etl TAG_XXX
  ↓
1. 调用 generate_etl.js 生成 Python 脚本
  ↓
2. 自动查找 doris_to_nebula.py 运行时目录
  ↓
3. 复制脚本到运行时目录
  ↓
4. 执行 Python 脚本
  ↓
5. 清理临时文件，输出结果
```

---

## 注意事项

- 依赖 `doris_to_nebula.py` 模块（`init_nebula_pool()` + `handler_data()`）
- 条件字段为数值型，SQL 不加引号
- `spec_id` 固定在 WHERE 基础条件，其余条件字段按需动态拼接
