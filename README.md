# Excel to PDF Converter

一个使用 Python 和 Windows COM 自动化将 Excel 文件转换为 PDF 的工具。

## 功能特点

✨ **主要功能：**
- 📊 从指定的网络共享目录读取 Excel 文件
- 📄 提取特定工作表（In-Process、InProcess、In_Process、FAI）
- 📑 自动设置页面布局（横向一页，纵向自适应）
- 📥 导出为 PDF 格式
- 🔧 支持自定义源目录和输出目录

## 技术栈

- **语言**: Python 3.x
- **平台**: Windows
- **依赖**: 
  - `pywin32` - Windows COM 自动化
  - Microsoft Excel（必须安装）

## 系统要求

- Windows 操作系统
- Microsoft Excel 已安装
- Python 3.6 或更高版本
- 对源目录和输出目录的访问权限

## 安装

### 1. 克隆仓库

```bash
git clone https://github.com/Jason8PANG/Excel_To_PDF.git
cd Excel_To_PDF
```

### 2. 安装依赖

```bash
pip install pywin32
```

## 配置

编辑 `excel_to_pdf.py` 文件，修改以下配置：

```python
# 源目录 - Excel 文件所在位置
source_dir = r"\\suzvfile01\shared\QMS\QMS documents\PCP&Inspect Process Form&FAI"

# 输出目录 - PDF 文件保存位置
output_dir = r"\\suzvfile01\shared\QMS\QMS documents\PCP&Inspect Process Form&FAI\Ouput"

# 需要导出的工作表名
sheet_names = ["In-Process", "InProcess", "In_Process", "FAI"]
```

## 使用方法

### 基本使用

```bash
python excel_to_pdf.py
```

### 工作流程

1. 脚本扫描源目录中的所有 `.xlsx` 文件
2. 打开每个 Excel 文件
3. 筛选出指定的工作表
4. 创建临时工作簿并复制目标工作表
5. 设置页面布局（横向一页）
6. 导出为 PDF
7. 清理临时文件

## 输出示例

```
测试完成，仅处理一个文件！
```

PDF 文件将保存到输出目录，文件名与源 Excel 文件相同。

## 页面设置说明

脚本会自动为每个目标工作表应用以下设置：

- **FitToPagesWide**: 1（横向限制为一页）
- **FitToPagesTall**: False（纵向不限制页数）
- **Zoom**: False（自动缩放以适应设置）

## 注意事项

⚠️ **重要提示：**

1. **Windows 专用**: 此脚本依赖 Windows COM，只能在 Windows 上运行
2. **Excel 必须安装**: 需要安装 Microsoft Excel
3. **网络路径**: 确保有权限访问网络共享目录
4. **单文件测试**: 当前版本仅处理第一个文件用于测试

## 扩展功能

如需处理所有文件，可以修改主循环：

```python
# 修改这部分代码
for file in files:  # 移除 "if files:" 条件限制
    file_path = os.path.join(source_dir, file)
    # ... 处理逻辑
```

## 故障排除

### 常见问题

**Q: 提示 "No module named win32com"**
```bash
pip install pywin32
```

**Q: 无法访问网络路径**
- 检查网络连接
- 确认有访问权限
- 尝试映射网络驱动器

**Q: Excel 进程未退出**
- 检查代码中是否调用了 `excel.Quit()`
- 手动结束 Excel 进程

## 安全建议

- 不要将包含敏感路径信息的代码上传到公共仓库
- 使用环境变量或配置文件存储路径
- 考虑添加 `.env` 文件支持

## 许可证

ISC

## 作者

Jason8PANG

## 更新日志

- **v1.0** - 初始版本
  - 支持 Excel 到 PDF 转换
  - 自动页面设置
  - 网络共享支持
