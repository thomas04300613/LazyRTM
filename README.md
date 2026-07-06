# LazyRTM

EN50126/EN50128 專案追溯矩陣自動產生工具。

上傳專案文件（.docx）與追溯表（.xlsx），自動解析並產出雙向追溯矩陣（.xlsx），包含 master sheet 與各文件配對 sheet。

## 文件類型

| 代號 | 文件名稱 | 格式 |
|------|---------|------|
| SYR | 系統需求規範 (SYS-001) | .docx |
| SAD | 系統架構規範 (SYS-005) | .docx |
| SWR | 軟體需求規範 (SW-001) | .docx |
| SWAD | 軟體架構規範 (SW-003) | .docx |
| SYRT | 系統需求測試規範 (SYS-002) | .xlsx |
| SWC | 軟體元件設計需求追溯表 | .xlsx |

## 追溯鏈

```
SYRT ─→ SYR ─→ SAD ─→ SWR ─→ SWAD ─→ SWC
```

## 安裝

```bash
pip install python-docx openpyxl fastapi uvicorn pyyaml jinja2 python-multipart
```

或

```bash
pip install -r requirements.txt
```

## 使用

```bash
python -m lazyrtm.main
```

開啟瀏覽器前往 http://localhost:8000，上傳文件後點擊「產生追溯矩陣」。

## 專案結構

```
lazyrtm/
├── config.yaml          # 文件類型與追溯規則設定
├── models.py            # RequirementItem, TraceLink 資料模型
├── main.py              # FastAPI 伺服器
├── parser/
│   ├── base.py          # 解析器基底類別
│   ├── docx_parser.py   # .docx 解析器 (Standard / SWAD)
│   ├── xlsx_parser.py   # .xlsx 解析器 (SYRT / SWC)
│   └── registry.py      # 解析器註冊
├── linker/
│   └── tracer.py        # 追溯鏈建立 + 缺口分析
├── exporter/
│   └── xlsx_exporter.py # 輸出 .xlsx 追溯矩陣
└── templates/
    └── index.html       # Web UI
```

## License

MIT
