# EasySheetTemplate

Excel 模板填充工具，支持 AI 智能字段映射。

## 功能特性

- **模板解析**: 解析 Excel 模板，提取结构、公式和格式
- **智能映射**: AI 驱动的字段映射，自动匹配数据源和模板字段
- **格式保留**: 生成的 Excel 保留模板的样式、公式和格式
- **多数据源**: 支持多个数据源合并追加
- **双模式**: 支持 CLI 命令行和 Python API 两种使用方式

## 安装

```bash
# 基础安装
pip install easy-sheet-template

# 安装 AI 映射支持
pip install easy-sheet-template[ai]
```

## AI 功能配置

AI 功能使用 [Anthropic Claude API](https://www.anthropic.com/) 实现智能字段映射。

### 1. 获取 API Key

1. 访问 [Anthropic Console](https://console.anthropic.com/)
2. 注册/登录账号
3. 在 **API Keys** 页面创建新的 API Key

### 2. 配置 API Key

**方式一：环境变量（推荐）**

```bash
# macOS/Linux - 添加到 ~/.zshrc 或 ~/.bashrc
export ANTHROPIC_API_KEY="sk-ant-api03-xxxxx"

# Windows PowerShell
$env:ANTHROPIC_API_KEY="sk-ant-api03-xxxxx"

# Windows CMD
set ANTHROPIC_API_KEY=sk-ant-api03-xxxxx
```

**方式二：CLI 参数**

```bash
easy-sheet-template fill template.xlsx data.xlsx --api-key "sk-ant-api03-xxxxx"
```

**方式三：Python 代码**

```python
from easy_sheet_template import EasySheetTemplate

est = EasySheetTemplate(api_key="sk-ant-api03-xxxxx")
```

### 3. 验证配置

```bash
# 安装AI依赖
pip install anthropic

# 测试配置
python -c "
import os
key = os.environ.get('ANTHROPIC_API_KEY', '')
print(f'API Key 已配置: {bool(key)}')
"
```

### 4. 无 AI 模式

如果不配置 API Key，程序会自动使用**规则匹配**进行字段映射：

```bash
# 不配置API Key，使用规则匹配
easy-sheet-template fill template.xlsx data.xlsx --no-ai
```

## 快速开始

### CLI 使用

```bash
# 基本用法
easy-sheet-template fill template.xlsx data.xlsx -o output.xlsx

# 多数据源
easy-sheet-template fill template.xlsx data1.xlsx data2.xlsx -o output.xlsx

# 查看映射建议
easy-sheet-template fill template.xlsx data.xlsx --show-mapping

# 使用 AI 映射
export ANTHROPIC_API_KEY=your-key
easy-sheet-template fill template.xlsx data.xlsx -o output.xlsx

# 查看文件信息
easy-sheet-template info template.xlsx
```

### Python API 使用

```python
from easy_sheet_template import EasySheetTemplate

# 创建实例
est = EasySheetTemplate(api_key="your-api-key")  # api_key 可选

# 解析模板和数据
est.parse("template.xlsx")
est.parse_data("data.xlsx")

# 获取字段映射建议
mappings = est.suggest_mapping()

# 手动调整映射（可选）
est.adjust_mapping({"模板字段": "数据字段"})

# 生成新 Excel
est.generate(output_path="output.xlsx")

# 关闭资源
est.close()
```

### 一步完成

```python
from easy_sheet_template import EasySheetTemplate

est = EasySheetTemplate()
est.run(
    template_path="template.xlsx",
    data_paths=["data1.xlsx", "data2.xlsx"],
    output_path="output.xlsx",
)
est.close()
```

## 核心概念

### 字段映射

EasySheetTemplate 会自动分析模板和数据源的字段，并建议映射关系：

| 模板字段 | 数据源字段 | 置信度 |
|---------|-----------|--------|
| 姓名 | name | 0.95 |
| 年龄 | age | 0.90 |
| 城市 | city | 0.85 |

你可以：
- 使用 AI（需要 API key）获得更智能的映射
- 手动调整映射关系
- 保存和加载映射配置

### 格式保留

生成的 Excel 文件会保留：
- 单元格样式（字体、颜色、边框）
- 公式（自动调整引用）
- 列宽和行高
- 合并单元格

## API 参考

### EasySheetTemplate

主要的 API 类：

```python
class EasySheetTemplate:
    def __init__(self, api_key=None, model="claude-sonnet-4-6-20250514", verbose=True):
        """初始化"""

    def parse(self, file_path) -> TemplateInfo:
        """解析模板文件"""

    def parse_data(self, file_path) -> DataSourceInfo:
        """解析数据源文件"""

    def parse_multiple(self, file_paths) -> list[DataSourceInfo]:
        """解析多个数据源"""

    def suggest_mapping(self, use_ai=True) -> list[FieldMapping]:
        """获取字段映射建议"""

    def adjust_mapping(self, overrides: dict) -> list[FieldMapping]:
        """手动调整映射"""

    def generate(self, output_path, mappings=None, sheet_name=None) -> str:
        """生成输出文件"""

    def run(self, template_path, data_paths, output_path, **kwargs) -> str:
        """一步完成整个流程"""

    def close(self):
        """关闭资源"""
```

## 开发

```bash
# 克隆仓库
git clone https://github.com/lzzd555/easySheetTemplate.git
cd easySheetTemplate

# 安装开发依赖
pip install -e ".[dev,ai]"

# 运行测试
pytest

# 运行示例
python examples/demo.py
```

## 许可证

MIT License
