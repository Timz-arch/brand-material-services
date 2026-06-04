# DEGSON 品牌物料服务平台

用于内部批量生成品牌物料 PDF。目前包含：

- 会议桌卡生成
- 授权证书生成（中文 / 英文）

## 启动

```powershell
cd "F:\AI TEST\26.5 Brand Services\Brand Services\namecard_platform"
.\.venv\Scripts\python.exe app.py
```

访问：

```text
http://127.0.0.1:5000
http://127.0.0.1:5000/certificate
```

## 目录

```text
Brand Services/
├─ namecard_platform/       # Flask 程序与页面代码
└─ 模板资料/
   ├─ 桌卡资料/             # 桌卡 PDF 模板、Excel 模板、预览与样例
   ├─ 授权证书/             # 授权证书 PDF 模板、Excel 模板、预览图
   ├─ fonts/                # 生成 PDF 用字体
   └─ brand-assets/         # 品牌零散素材归档
```

## 说明

- 页面左上角不再显示 logo。
- 授权证书替换文字会绘制为矢量曲线，不保留为可编辑字体文本。
- 桌卡和证书引用的模板资源均从 `模板资料` 读取，运行目录保持简洁。
