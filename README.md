# Coze文档处理插件使用指南

## 插件概述

该插件封装了`document_processor_fixed.py`的功能，使Coze智能体能够自动处理上传的文件（如文档、PDF等），并将处理后的内容写入指定的知识库。插件支持文档格式转换、标题优化、关键词提取、内容摘要生成等功能。

## 准备工作

1. 确保已安装Python 3.7+环境
2. 安装必要的依赖包：
   ```bash
   pip install python-docx PyPDF2 beautifulsoup4 jieba
   ```
3. 注册并登录Coze平台账号
4. 在Coze平台创建一个知识库，记录其KB ID
5. 在Coze平台创建一个智能体

## 插件部署步骤

### 本地开发测试

1. 克隆或下载本项目到本地
2. 安装必要的依赖包：
   ```bash
   pip install -r requirements.txt
   ```
3. 运行测试脚本验证插件功能：
   ```bash
   python coze_document_processor_plugin.py
   ```
   如果看到"Coze文档处理插件已初始化成功！"的提示，则说明插件基本功能正常

### 部署Python后端服务

1. 确保已安装Flask框架：
   ```bash
   pip install flask
   ```
2. 创建一个简单的Flask服务文件`app.py`，内容如下：
   ```python
   from flask import Flask, request, jsonify
   from coze_document_processor_plugin import CozeDocumentProcessorPlugin
   import uuid

   app = Flask(__name__)
   plugin = CozeDocumentProcessorPlugin()

   @app.route('/api/process-file', methods=['POST'])
   def process_file():
       data = request.json
       file_id = data.get('file_id')
       kb_id = data.get('kb_id')
       enable_keyword_optimization = data.get('enable_keyword_optimization', True)
       enable_content_summarization = data.get('enable_content_summarization', True)

       # 模拟Coze文件对象
       class MockFile:
           def __init__(self, file_id):
               self.file_id = file_id
               self.file_name = f"document_{file_id}.docx"
               self.content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
               self.size = 1024
               self.local_path = None

           def download(self, save_path):
               # 实际应用中，这里应该从Coze平台下载文件
               # 这里只是模拟，假设文件已经存在于本地
               self.local_path = save_path
               return save_path

       file = MockFile(file_id)
       response = plugin.process_file_and_add_to_kb(
           file=file,
           kb_id=kb_id,
           enable_keyword_optimization=enable_keyword_optimization,
           enable_content_summarization=enable_content_summarization
       )

       return jsonify({
           'success': response.success,
           'message': response.message,
           'data': response.data
       })

   if __name__ == '__main__':
       app.run(host='0.0.0.0', port=5000)
   ```
3. 启动Flask服务：
   ```bash
   python app.py
   ```
   服务将运行在 http://localhost:5000

### 在Coze平台部署

1. 登录Coze平台，进入"开发者中心"
2. 点击"创建插件"，填写插件基本信息：
   - 插件名称：CozeDocumentProcessor
   - 插件描述：文档处理插件，用于将上传的文件处理后写入Coze知识库
   - 版本号：1.0.0
3. 选择"API插件"类型
4. 上传`coze_plugin_openapi.json`文件
5. 配置API参数：
   - 服务器URL：填写你的后端服务地址（本地测试时可以使用ngrok等工具进行内网穿透）
   - 认证方式：根据你的需求选择（可以选择无认证进行测试）
6. 点击"保存"并等待插件审核通过

## 插件使用步骤

### 在智能体中集成插件

1. 进入Coze平台智能体编辑页面
2. 在"功能配置"中点击"添加插件"
3. 搜索并选择"CozeDocumentProcessor"插件
4. 点击"确定"完成集成

### 使用智能体处理文件并写入知识库

1. 向智能体发送消息："请帮我处理这个文件并添加到知识库"
2. 上传需要处理的文件（支持doc、docx、pdf、txt等格式）
3. 智能体将自动调用插件处理文件
4. 处理完成后，智能体将返回处理结果，包括文档ID和标题

### 调用插件API（开发者方式）

```python
# 导入Coze SDK
from coze import CozeClient

# 初始化客户端
client = CozeClient(api_key="your_api_key")

# 上传文件
file = client.upload_file("path/to/your/file.docx")

# 调用插件处理文件
response = client.call_plugin(
    plugin_name="CozeDocumentProcessor",
    function_name="process_file_and_add_to_kb",
    params={
        "file_id": file.file_id,
        "kb_id": "your_knowledge_base_id",
        "enable_keyword_optimization": True,
        "enable_content_summarization": True
    }
)

# 处理响应
if response.success:
    print(f"文件处理成功，文档ID: {response.data['document_id']}")
else:
    print(f"文件处理失败: {response.message}")
```

## 插件功能参数说明

`process_file_and_add_to_kb`函数参数:
- `file`: 上传的文件对象（由Coze平台自动传入）
- `kb_id`: 知识库ID（必填）
- `enable_keyword_optimization`: 是否启用关键词优化（可选，默认为True）
- `enable_content_summarization`: 是否启用内容摘要生成（可选，默认为True）

## 注意事项

1. 插件目前支持处理的文件格式：doc、docx、pdf、txt
2. 对于大文件（>10MB），处理时间可能较长，请耐心等待
3. 确保知识库ID正确，否则文件无法成功写入
4. 处理后的文件会自动转换为Markdown格式并添加到知识库
5. 如有问题，请查看插件日志或联系技术支持

## 常见问题

**Q: 插件处理文件失败怎么办？**
A: 检查文件格式是否支持，网络连接是否正常，知识库ID是否正确。如问题仍然存在，请查看错误日志获取详细信息。

**Q: 处理后的文档在哪里可以查看？**
A: 处理后的文档会自动添加到指定的知识库中，您可以在Coze平台的知识库管理页面查看。

**Q: 可以同时处理多个文件吗？**
A: 目前插件一次只能处理一个文件，如需处理多个文件，请分批上传。

## 更新日志

- v1.0.0: 初始版本，支持基本文件处理和知识库写入功能