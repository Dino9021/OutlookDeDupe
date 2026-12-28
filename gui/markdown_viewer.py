"""
markdown_viewer.py
Markdown 文件檢視視窗，支援基本的 markdown 渲染和配色。
"""

import re
from pathlib import Path
from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QTextBrowser,
    QVBoxLayout,
)


class MarkdownViewerDialog(QDialog):
    """Markdown 文件檢視對話方塊。"""

    def __init__(
        self,
        title: str = "說明",
        markdown_path: Optional[str] = None,
        parent=None,
    ):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumSize(900, 640)
        self.setModal(True)
        
        # 只顯示放大、還原、關閉按鈕，不顯示最小化
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowCloseButtonHint
        )

        layout = QVBoxLayout(self)

        self._browser = QTextBrowser()
        self._browser.setStyleSheet("""
            QTextBrowser {
                background-color: #ffffff;
                color: #333333;
                font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
                font-size: 10pt;
                padding: 10px;
            }
            QScrollBar:vertical {
                background-color: #f0f0f0;
                width: 12px;
            }
            QScrollBar::handle:vertical {
                background-color: #cccccc;
                border-radius: 6px;
                min-height: 20px;
            }
            QScrollBar::handle:vertical:hover {
                background-color: #999999;
            }
        """)
        layout.addWidget(self._browser)
        self.setLayout(layout)

        if markdown_path:
            self.load_markdown(markdown_path)

    def load_markdown(self, path: str) -> None:
        """載入並渲染 Markdown 檔案。"""
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            html = self._markdown_to_html(content)
            self._browser.setHtml(html)
        except Exception as e:
            self._browser.setText(f"無法載入文件: {e}")

    @staticmethod
    def _markdown_to_html(markdown: str) -> str:
        """簡單的 Markdown 到 HTML 轉換。"""
        html = markdown
        
        # HTML 轉義
        html = html.replace("&", "&amp;")
        html = html.replace("<", "&lt;")
        html = html.replace(">", "&gt;")
        
        # 程式碼塊（``` ... ```）
        html = re.sub(
            r"```(\w+)?\n(.*?)\n```",
            lambda m: f'<pre style="background-color: #f5f5f5; padding: 10px; border-radius: 4px; border-left: 4px solid #0078d4; overflow-x: auto; font-family: Consolas, monospace; font-size: 9pt;"><code>{m.group(2)}</code></pre>',
            html,
            flags=re.DOTALL,
        )
        
        # 行內程式碼（`...`）
        html = re.sub(
            r"`([^`]+)`",
            r'<code style="background-color: #f0f0f0; padding: 2px 4px; border-radius: 3px; font-family: Consolas, monospace; font-size: 9pt;">\1</code>',
            html,
        )
        
        # 標題（# ## ### 等）
        html = re.sub(
            r"^### (.*?)$",
            r'<h3 style="color: #0078d4; font-size: 14pt; margin-top: 12px; margin-bottom: 8px; font-weight: bold;">\1</h3>',
            html,
            flags=re.MULTILINE,
        )
        html = re.sub(
            r"^## (.*?)$",
            r'<h2 style="color: #0078d4; font-size: 16pt; margin-top: 16px; margin-bottom: 8px; font-weight: bold;">\1</h2>',
            html,
            flags=re.MULTILINE,
        )
        html = re.sub(
            r"^# (.*?)$",
            r'<h1 style="color: #0078d4; font-size: 20pt; margin-top: 20px; margin-bottom: 12px; font-weight: bold;">\1</h1>',
            html,
            flags=re.MULTILINE,
        )
        
        # 加粗（**...**）
        html = re.sub(
            r"\*\*(.*?)\*\*",
            r'<strong style="color: #333333; font-weight: bold;">\1</strong>',
            html,
        )
        
        # 斜體（*...*）
        html = re.sub(
            r"\*(.*?)\*",
            r'<em style="font-style: italic; color: #666666;">\1</em>',
            html,
        )
        
        # 連結（[text](url)）、只渲染 text
        html = re.sub(
            r"\[(.*?)\]\((.*?)\)",
            r'<a href="\2" style="color: #0078d4; text-decoration: underline;">\1</a>',
            html,
        )
        
        # 表格（基礎支援）
        # 將 markdown 表格轉換為 HTML table
        lines = html.split("\n")
        result = []
        i = 0
        while i < len(lines):
            line = lines[i]
            if i + 1 < len(lines) and "|" in line and "|" in lines[i + 1]:
                # 檢測是否是表格行
                if "-" in lines[i + 1] and "|" in lines[i + 1]:
                    # 收集表頭和資料行
                    table_lines = [line]
                    i += 2  # 跳過分隔符行
                    while i < len(lines) and "|" in lines[i]:
                        table_lines.append(lines[i])
                        i += 1
                    # 生成 HTML 表格
                    table_html = MarkdownViewerDialog._generate_table(table_lines)
                    result.append(table_html)
                    continue
            result.append(line)
            i += 1
        html = "\n".join(result)
        
        # 有序列表（1. 2. 3.）
        html = re.sub(
            r"^\d+\. (.*?)$",
            r'<li style="margin-left: 20px; margin-bottom: 4px;">\1</li>',
            html,
            flags=re.MULTILINE,
        )
        
        # 無序列表（- 或 *）
        html = re.sub(
            r"^[-*] (.*?)$",
            r'<li style="margin-left: 20px; margin-bottom: 4px; list-style-type: disc;">\1</li>',
            html,
            flags=re.MULTILINE,
        )
        
        # 分隔線（---）
        html = re.sub(
            r"^---$",
            r'<hr style="border: none; border-top: 1px solid #cccccc; margin: 16px 0;">',
            html,
            flags=re.MULTILINE,
        )
        
        # 段落處理
        paragraphs = html.split("\n\n")
        html_parts = []
        for para in paragraphs:
            if para.strip().startswith("<"):
                html_parts.append(para)
            else:
                html_parts.append(f"<p style='margin: 8px 0; line-height: 1.6;'>{para}</p>")
        html = "\n".join(html_parts)
        
        # 包裝成完整 HTML
        return f"""
        <html>
        <head>
            <meta charset="utf-8">
            <style>
                body {{
                    font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif;
                    color: #333333;
                    line-height: 1.6;
                    margin: 0;
                    padding: 0;
                }}
                table {{
                    border-collapse: collapse;
                    width: 100%;
                    margin: 12px 0;
                }}
                th, td {{
                    border: 1px solid #dddddd;
                    padding: 8px;
                    text-align: left;
                }}
                th {{
                    background-color: #f0f0f0;
                    font-weight: bold;
                }}
                blockquote {{
                    border-left: 4px solid #0078d4;
                    padding-left: 12px;
                    margin-left: 0;
                    color: #666666;
                }}
            </style>
        </head>
        <body>
        {html}
        </body>
        </html>
        """

    @staticmethod
    def _generate_table(table_lines: list) -> str:
        """從 Markdown 表格行生成 HTML 表格。"""
        if not table_lines:
            return ""
        
        rows = []
        for line in table_lines:
            cells = [cell.strip() for cell in line.split("|") if cell.strip()]
            rows.append(cells)
        
        if not rows:
            return ""
        
        html = '<table style="border-collapse: collapse; width: 100%; margin: 12px 0;">'
        # 表頭
        html += "<thead><tr>"
        for cell in rows[0]:
            html += f'<th style="border: 1px solid #dddddd; padding: 8px; background-color: #f0f0f0; font-weight: bold;">{cell}</th>'
        html += "</tr></thead>"
        # 資料行
        html += "<tbody>"
        for row in rows[1:]:
            html += "<tr>"
            for cell in row:
                html += f'<td style="border: 1px solid #dddddd; padding: 8px;">{cell}</td>'
            html += "</tr>"
        html += "</tbody></table>"
        return html
