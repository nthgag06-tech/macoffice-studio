import { WordDocumentState, WordPageSetup } from '../../types/office';

export const DEFAULT_WORD_PAGE_SETUP: WordPageSetup = {
  size: 'A4',
  orientation: 'portrait',
  margins: {
    top: 25.4,
    right: 25.4,
    bottom: 25.4,
    left: 25.4,
  },
  headerText: '',
  footerText: '',
  showPageNumbers: true,
};

export function createWordTemplate(templateId: string): {
  title: string;
  data: WordDocumentState;
} {
  if (templateId === 'word-proposal') {
    return {
      title: '2026 年度產品升級商業企劃書.docx',
      data: {
        pageSetup: {
          ...DEFAULT_WORD_PAGE_SETUP,
          headerText: '商業機密 — 產品策略規劃書',
          footerText: 'MacOffice Studio 企劃範本',
        },
        html: `
          <h1>2026 年度旗艦產品升級商業企劃書</h1>
          <p><span style="color: #605e5c; font-size: 11pt;">提案部門：產品與研發策略中心 ｜ 日期：2026 年 12 月</span></p>
          <hr />
          <h2>一、執行摘要</h2>
          <p>本企劃旨在針對 macOS 專業商務與創作者市場，推出新一代高相容性原生體驗辦公套裝，徹底解決跨平台開啟 <strong>.docx</strong>、<strong>.xlsx</strong> 與 <strong>.pptx</strong> 時常見的字型替換、表格位移與公式失效問題。</p>
          <blockquote>核心目標：在第一季達成 98% 以上 OOXML 商業文件版面零跑版相容率，並將整體啟動速度提升 40%。</blockquote>
          <h2>二、關鍵里程碑與資源規劃</h2>
          <table>
            <thead>
              <tr>
                <th>階段</th>
                <th>核心交付項目</th>
                <th>負責單位</th>
                <th>預計完成</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td>Phase 1</td>
                <td>Word / Excel / PowerPoint 核心讀寫引擎建置</td>
                <td>架構研發部</td>
                <td>2027 Q1</td>
              </tr>
              <tr>
                <td>Phase 2</td>
                <td>macOS 原生介面與深色模式 Fluent Ribbon 優化</td>
                <td>UI/UX 設計團隊</td>
                <td>2027 Q2</td>
              </tr>
              <tr>
                <td>Phase 3</td>
                <td>企業版千份真實檔案回歸測試與正式發行</td>
                <td>品保與發行部</td>
                <td>2027 Q3</td>
              </tr>
            </tbody>
          </table>
          <h2>三、預期效益與 KPI</h2>
          <ul>
            <li><strong>成本節省：</strong>協助中大型企業每年降低 60% 以上辦公軟體授權費用。</li>
            <li><strong>零學習曲線：</strong>完整對應 Microsoft Office for Mac 功能區配置與快捷鍵。</li>
            <li><strong>資料安全：</strong>支援 100% 離線本機儲存，機密合約與財報無需上傳雲端。</li>
          </ul>
        `,
      },
    };
  }

  if (templateId === 'word-resume') {
    return {
      title: '專業履歷表.docx',
      data: {
        pageSetup: {
          ...DEFAULT_WORD_PAGE_SETUP,
          margins: { top: 18, right: 20, bottom: 18, left: 20 },
          headerText: '',
          footerText: '個人履歷 — 歡迎聯繫面試',
          showPageNumbers: false,
        },
        html: `
          <h1 style="text-align: center;">林宇軒 (Alex Lin)</h1>
          <p style="text-align: center;"><span style="color: #4b5563;">資深全端與桌面應用架構師 ｜ alex.lin@example.com ｜ +886 912-345-678 ｜ 台北, 台灣</span></p>
          <hr />
          <h2>專業簡介</h2>
          <p>擁有 8 年以上跨平台桌面應用（Electron / macOS Swift）與高效能 Web 前端開發經驗，專精於複雜文件編輯器、試算表計算引擎與企業級設計系統建置。</p>
          <h2>工作經歷</h2>
          <h3>資深前端架構師 — 雲端科技股份有限公司（2023.03 – 至今）</h3>
          <ul>
            <li>主導企業協作辦公平台前端重構，將大型試算表捲動效能提升 3.5 倍。</li>
            <li>設計並實作 OOXML 檔案解析層，支援無縫匯入匯出 Word 與 Excel 報表。</li>
          </ul>
          <h3>資深軟體工程師 — 創新數位互動有限公司（2020.05 – 2023.02）</h3>
          <ul>
            <li>負責 macOS 桌面客戶端開發與自動更新機制，穩定服務超過 12 萬名月活躍用戶。</li>
          </ul>
          <h2>核心技能</h2>
          <table>
            <thead>
              <tr>
                <th>技術領域</th>
                <th>熟悉工具與框架</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td>前端與桌面</td>
                <td>TypeScript, React, Electron, SwiftUI, ProseMirror / TipTap</td>
              </tr>
              <tr>
                <td>文件與資料</td>
                <td>OOXML (.docx/.xlsx/.pptx), ExcelJS, Canvas/SVG, SQLite</td>
              </tr>
            </tbody>
          </table>
        `,
      },
    };
  }

  if (templateId === 'word-minutes') {
    return {
      title: '專案週會會議紀錄.docx',
      data: {
        pageSetup: {
          ...DEFAULT_WORD_PAGE_SETUP,
          headerText: '每週專案同步會議紀錄',
          footerText: '內部文件',
        },
        html: `
          <h1>每週專案同步會議紀錄</h1>
          <table>
            <tbody>
              <tr>
                <td><strong>會議時間</strong></td>
                <td>2026/12/28 (一) 10:00 – 11:00</td>
                <td><strong>地點</strong></td>
                <td>台北總部 8F 會議室 / 線上</td>
              </tr>
              <tr>
                <td><strong>主持人</strong></td>
                <td>陳怡君 (PM)</td>
                <td><strong>記錄人</strong></td>
                <td>王志明</td>
              </tr>
            </tbody>
          </table>
          <h2>一、本次討論決議</h2>
          <ol>
            <li>確認 macOS 版本將於下週啟動 DMG 安裝封裝測試（支援 Apple Silicon M 系列與 Intel 晶片）。</li>
            <li>Excel 模組新增即時選取區平均值、計數與加總狀態列顯示，並保留所有公式於匯出之 <code>.xlsx</code> 檔案。</li>
            <li>PowerPoint 模組完成 16:9 座標精準對齊引擎，確保匯出至 Microsoft PowerPoint 開啟零位移。</li>
          </ol>
          <h2>二、後續待辦事項 (Action Items)</h2>
          <table>
            <thead>
              <tr>
                <th>編號</th>
                <th>待辦項目</th>
                <th>負責人</th>
                <th>期限</th>
                <th>狀態</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td>AI-01</td>
                <td>完成 20 份客戶實務 .docx 合約排版驗證</td>
                <td>品保組</td>
                <td>2027/01/04</td>
                <td>進行中</td>
              </tr>
              <tr>
                <td>AI-02</td>
                <td>準備 macOS 簽章與公證憑證設定</td>
                <td>維運組</td>
                <td>2027/01/08</td>
                <td>待啟動</td>
              </tr>
            </tbody>
          </table>
        `,
      },
    };
  }

  return {
    title: '文件 1.docx',
    data: {
      pageSetup: { ...DEFAULT_WORD_PAGE_SETUP },
      html: '<p></p>',
    },
  };
}
