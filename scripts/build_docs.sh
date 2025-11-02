#!/bin/bash
# Symphra Excel 文档构建脚本

set -e  # 遇到错误立即退出

echo "======================================"
echo "  Symphra Excel 文档构建脚本"
echo "======================================"
echo ""

# 检查Python版本
echo "1. 检查Python环境..."
python --version
echo ""

# 安装/更新文档依赖
echo "2. 安装文档依赖..."
pip install -e ".[docs]" -q
echo "✓ 文档依赖安装完成"
echo ""

# 清理旧构建
echo "3. 清理旧构建..."
if [ -d "site" ]; then
    rm -rf site/
    echo "✓ 清理完成"
else
    echo "✓ 无需清理"
fi
echo ""

# 构建文档
echo "4. 构建文档..."
mkdocs build
echo "✓ 文档构建完成"
echo ""

# 显示结果
echo "======================================"
echo "  构建完成!"
echo "======================================"
echo ""
echo "文档输出目录: $(pwd)/site/"
echo ""
echo "查看文档："
echo "  - 本地预览: mkdocs serve"
echo "  - 访问地址: http://127.0.0.1:8000"
echo "  - 部署到GitHub Pages: mkdocs gh-deploy"
echo ""
echo "提示："
echo "  - 运行 'mkdocs serve' 启动开发服务器"
echo "  - 运行 'mkdocs build' 重新构建"
echo "  - 运行 'mkdocs gh-deploy' 部署到GitHub Pages"
echo ""
