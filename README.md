# 超星学习通作业/考试导出脚本 (Chaoxing Export to Word)

## 简介
这是一个油猴脚本 (UserScript)，用于自动化抓取学习通 (Chaoxing) 的作业或考试页面内容，并将其格式化导出为 Word 文档 (.docx)，方便打印复习。

## 功能特点
- 🚀 **一键导出**：在作业/考试页面自动添加“导出为 Word”按钮。
- 🖼️ **支持图片**：能够保留题目中的图片内容。
- 📝 **格式整理**：自动保留正确答案和解析，排版整齐。

## 使用方法
1. 安装浏览器插件 [ScriptCat](https://scriptcat.org/zh-CN/script-show-page/5242)
2. 将 `main.user.js` 代码复制到新脚本中保存。
3. 打开学习通作业页面，点击右上角的导出按钮即可。

## 技术栈
- JavaScript
- docx.js (用于生成 Word 文档)
- FileSaver.js (用于保存文件)

## 免责声明
本项目仅供编程学习交流，请勿用于任何违规用途。