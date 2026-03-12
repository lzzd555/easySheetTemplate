#!/usr/bin/env python3
"""测试AI配置是否正确"""

import os
import sys

# 添加项目路径
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from easy_sheet_template.mapper.field_mapper import FieldMapper


def test_ai_config():
    """测试AI配置"""
    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    
    print("=" * 50)
    print("EasySheetTemplate AI 配置测试")
    print("=" * 50)
    
    if not api_key:
        print("\n❌ 未配置 ANTHROPIC_API_KEY 环境变量")
        print("\n配置方法:")
        print('  export ANTHROPIC_API_KEY="your-key-here"')
        print("\n获取 API Key:")
        print("  1. 访问 https://console.anthropic.com/")
        print("  2. 注册/登录账号")
        print("  3. 在 API Keys 页面创建新的 API Key")
        return False
    
    print(f"\n✓ 检测到 API Key: {api_key[:10]}...{api_key[-4:]}")
    
    # 测试AI映射
    print("\n正在测试 AI 字段映射...")
    try:
        mapper = FieldMapper(api_key=api_key)
        mappings = mapper.ai_mapping(
            template_headers=["姓名", "年龄", "城市", "手机号"],
            data_headers=["name", "age", "city", "phone_number"]
        )
        print("\n✓ AI 映射测试成功!")
        print("\n映射结果:")
        for m in mappings:
            print(f"  {m.template_field} -> {m.source_field} (置信度: {m.confidence:.2f})")
        return True
    except ImportError as e:
        print(f"\n❌ 缺少依赖: {e}")
        print("请安装: pip install anthropic")
        return False
    except Exception as e:
        print(f"\n❌ AI 调用失败: {e}")
        return False


if __name__ == "__main__":
    success = test_ai_config()
    print("\n" + "=" * 50)
    sys.exit(0 if success else 1)
