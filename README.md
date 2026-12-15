# Contract Studio (Python + ONLYOFFICE)

基于 **FastAPI + `docxtpl` + `openpyxl` + ONLYOFFICE Docs 社区版** 的合同/报表模板高保真在线编辑与动态数据生成工作台。

## 核心特性

- **100% 像素级高保真在线编辑与预览**：集成 ONLYOFFICE Docs 社区版（免费支持 20 并发连接），原生支持 `.docx` 与 `.xlsx`，完整保留中文多级序号、自动目录、页眉 Logo、复杂合并表格与分页。
- **内置免费 ONLYOFFICE「合同变量库」插件**：无需商业版 Automation API，直接在编辑器顶部 **「插件 → 合同变量库」** 点击即可在光标处插入变量：
  - 🔵 **主表字段（单值）**：如 `${contract_code}`、`${client_name}`、`${@pins_sign}`（高清签名图片注入）
  - 🟢 **子表循环字段**：如 `${sales_tasks.hospital_name}`、`${items.name}`（零 `for` 循环代码，自动识别模板行克隆展开）
  - 🟣 **安全公式引擎**：基于 Python `ast` 沙箱，支持行内计算（`${=sales_tasks.q1 + sales_tasks.q2}`）、整列汇总（`${=SUM(sales_tasks.q1)}`、`${=COUNT(sales_tasks)}`）及人民币大写转换（`${=RMB_UPPER(...)}`）
- **合同排版深度优化（可勾选配置）**：
  - **Word 中文文档网格（DocGrid）行距自动校准** + **误设浮动环绕表格自动修复**
  - **自动吸收下方空行**：数据未填满原表预留空行时自动裁剪多余空行，绝不挤压下方内容跨页
  - **跨页自动重复表头 & 防孤儿落款**：数据超页自动重复完整表头；数据恰好填满前页导致落款单独落在末页时，末页顶部自动补齐闭合标题表头框
  - **末页落款原子锁定吸底**：自动将落款区块合并锁定为不可切割整体，并锚定在最后一页最底部
- **无感实时同步 & 一键导出 PDF**：点击生成或同步变量时自动触发 ONLYOFFICE `forcesave`，无需手动按 `Ctrl/Cmd + S`；支持模板态与成品态一键导出所见即所得的高保真 PDF。

---

## 快速启动

### 1. 启动 ONLYOFFICE Docs 容器

```bash
docker compose up -d
```

> **可选（推荐生产环境配置中文字体）**：将 `Simsun.ttc`（宋体）、`SimHei.ttf`（黑体）、`Deng.ttf`（等线）、`Fangsong.ttf`（仿宋）、`Kaiti.ttf`（楷体）、`msyh.ttc`（微软雅黑）放入 `./fonts/` 目录，然后执行一次：
> ```bash
> docker exec contract-onlyoffice /usr/bin/documentserver-generate-allfonts.sh
> ```

### 2. 安装 Python 依赖并启动后端

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn main:app --host 0.0.0.0 --port 8000
```

### 3. 打开工作台

浏览器访问：http://localhost:8000

---

## 目录结构

```text
contract-studio-py/
├── main.py                        # FastAPI 接口、ONLYOFFICE 回调/forcesave/PDF 转换与分页闭环校验
├── engine.py                      # Word/Excel 变量扫描、AST 公式引擎、表格循环、排版校准与吸底落款
├── docker-compose.yml             # ONLYOFFICE Docs 社区版一键编排（自动挂载变量插件与字体目录）
├── requirements.txt               # Python 依赖清单
├── samples/                       # 内置测试合同、销售任务表循环公式示例与 Excel 报价单模板
└── static/
    ├── index.html                 # 工作台前端页面
    ├── styles.css                 # 工作台样式
    ├── app.js                     # ONLYOFFICE 挂载、动态表单、子表编辑器与手写签字画板
    └── onlyoffice-plugin/         # 内置「合同变量库」ONLYOFFICE 插件
```
