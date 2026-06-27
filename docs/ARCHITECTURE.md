# AI Report Agent 系統架構

這份文件用一張架構圖說明 `AI_Report_Agent` 的主要模組、資料流與 AI Agent 如何和報告產出引擎協作。

## 一張圖看懂系統

```mermaid
flowchart LR
    User[使用者<br/>瀏覽器 / 本機操作] --> Frontend[React + Vite + Tailwind<br/>單頁前端 UI]

    subgraph LocalApp[本機單機服務]
        Frontend -->|REST API| API[FastAPI 後端<br/>backend/server.py]
        Frontend <-->|WebSocket<br/>/api/agent/ws| Agent[AI Agent 對話層<br/>AgentOrchestrator]
        Frontend -->|SSE<br/>/api/generate/stream| Generator[批次報告產出流程]
        API --> Static[backend/static<br/>已 build 前端靜態檔]
        API --> Picker[原生檔案選取<br/>native_dialog]
        API --> Context[HeadlessContext<br/>共用狀態與操作入口]
        Agent --> Registry[Tool Registry<br/>build_default_registry]
        Registry --> Context
        Generator --> Context
    end

    subgraph CoreEngine[核心處理引擎 app/]
        Context --> Settings[settings<br/>~/.auto_report/settings.json]
        Context --> TemplateEngine[範本處理<br/>Word / Excel / PPTX tags]
        Context --> ExcelEngine[Excel 資料處理<br/>pandas / openpyxl]
        Context --> ImageEngine[圖片對應與填圖<br/>image_mapper]
        Context --> TransferEngine[Excel 搬移流程]
        Context --> RenderEngine[文件渲染 / 預覽 / 審查]
    end

    subgraph AIProviders[AI 模型層]
        Context --> Planner[Planner 模型<br/>標籤建議 / Agent 規劃]
        Context --> Reviewer[Reviewer / Vision 模型<br/>視覺配圖 / AI 審查]
        Planner --> Gemini[Google Gemini]
        Planner --> Ollama[本機 Ollama]
        Reviewer --> Gemini
        Reviewer --> Ollama
    end

    subgraph LocalDeps[本機與外部依賴]
        RenderEngine --> OfficeCOM[本機 Office COM<br/>Word / PowerPoint，選用]
        TemplateEngine --> Files[本機範本與資料<br/>.docx / .xlsx / .pptx / 圖片資料夾]
        ExcelEngine --> Files
        ImageEngine --> Files
    end

    Context --> Output[輸出結果<br/>批次 Word / Excel / PPTX 報告]
```

## 核心資料流

```mermaid
sequenceDiagram
    participant U as 使用者
    participant F as React 前端
    participant B as FastAPI 後端
    participant C as HeadlessContext
    participant A as Agent / Tool Registry
    participant E as 報告引擎
    participant L as LLM / Vision Model
    participant O as 輸出檔案

    U->>F: 選範本、Excel、圖片資料夾，或用中文交辦
    F->>B: REST API 讀取欄位、模板標籤、設定
    B->>C: 更新共用狀態與設定

    alt 手動操作
        F->>B: 驗證與產出請求
        B->>E: 依目前設定產生報告
    else Agent 操作
        F->>A: WebSocket 傳送中文需求
        A->>L: 請 Planner 模型規劃下一步
        A->>C: 呼叫工具讀設定、補資料、驗證、產出
        C->>E: 執行對應報告流程
    end

    E->>O: 批次產出 Word / Excel / PPTX
    E-->>F: SSE 回傳產出進度
    F-->>U: 顯示完成、錯誤或審查結果
```

## 模組責任

| 模組 | 主要責任 |
|---|---|
| `frontend/` | 提供報告精靈、圖片對應、Excel 搬移、AI 助手、AI 引擎與設定頁面。 |
| `backend/server.py` | FastAPI 入口，提供 REST API、SSE 產出進度、WebSocket Agent 對話，以及靜態前端服務。 |
| `backend/headless_context.py` | 把原桌面版核心能力包成無 UI 的共用操作入口，供 API 與 Agent 共用。 |
| `backend/app/` | 報告產生、Excel 範本、PPTX 範本、圖片對應、Agent tools、設定、審查等核心邏輯。 |
| `backend/static/` | 前端 build 後的靜態檔，由 FastAPI 同源供應。 |
| `launch.bat` | 一鍵啟動本機服務並開啟瀏覽器。 |

## 設計重點

1. **本機優先**：檔案、範本、輸出與設定都在使用者本機處理，適合企業內部報告自動化場景。
2. **手動與 Agent 共用同一套引擎**：使用者可以自己點 UI，也可以用中文交辦 AI Agent；兩者底層共用 `HeadlessContext`。
3. **單一後端服務**：正式啟動時由 FastAPI 同時提供 API、WebSocket、SSE 與已 build 的前端靜態頁面。
4. **AI 可插拔**：Planner / Reviewer 可使用 Gemini，也可改用本機 Ollama，降低資料外流風險。
5. **Office 進階能力選用**：Word / PowerPoint COM 主要用在渲染預覽、視覺審查與進階填圖；核心報告產出仍可依格式使用 Python 套件處理。
