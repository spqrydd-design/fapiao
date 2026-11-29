# 使用的开源项目

| 项目 | 用途 | 许可证 | 位置 |
|---|---|---|---|
| pdf.js (pdfjs-dist) | 读取 PDF 文字、把 PDF 画成图片 | Apache-2.0 | vendor/pdfjs/ |
| ONNX Runtime Web (onnxruntime-web) | 在浏览器里运行认字模型 | MIT，Copyright (c) Microsoft Corporation | vendor/ort/ |
| eSearch-OCR (esearch-ocr) | PaddleOCR 模型的找字、认字流程 | Apache-2.0 | vendor/esearch/ |
| PaddleOCR 模型（PP-OCRv6 tiny / small，经 eSearch-OCR 转换为 ONNX） | 认字模型 | Apache-2.0 | models/ |
| zxing-wasm | 读取发票二维码 | MIT | vendor/zxing/ |
| fflate | 生成 Excel / Word 文件的压缩包 | MIT | vendor/fflate/ |

各项目的许可证全文见对应目录下的 LICENSE 文件，或项目主页。
