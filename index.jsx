import React, { useState, useEffect } from 'react';
import { Settings, FileText, CheckCircle, AlertTriangle, Info } from 'lucide-react';

/**
 * 换算常量
 * 1 厘米 = 28.346 磅
 */
const CM_TO_PT = 28.346;

const App = () => {
  const [status, setStatus] = useState('ready'); // ready, processing, success, error
  const [log, setLog] = useState([]);

  // 初始化 Office
  useEffect(() => {
    if (window.Office) {
      window.Office.onReady((info) => {
        if (info.host === window.Office.HostType.Word) {
          addLog("Word 环境已就绪");
        }
      });
    }
  }, []);

  const addLog = (msg) => {
    setLog(prev => [msg, ...prev].slice(0, 5));
  };

  /**
   * 执行格式化核心逻辑
   */
  const formatDocument = async () => {
    if (!window.Word) return;
    setStatus('processing');
    
    try {
      await window.Word.run(async (context) => {
        const body = context.document.body;
        const paragraphs = body.paragraphs;
        paragraphs.load("text,font,lineSpacing");
        
        const sections = context.document.sections;
        sections.load("pageSetup");

        await context.sync();

        // 1. 设置页面布局 (GB/T 9704 标准)
        addLog("正在设置页面边距...");
        const pageSetup = sections.getFirst().pageSetup;
        pageSetup.topMargin = 3.7 * CM_TO_PT;    // 上 3.7cm
        pageSetup.bottomMargin = 3.5 * CM_TO_PT; // 下 3.5cm
        pageSetup.leftMargin = 2.8 * CM_TO_PT;   // 左 2.8cm
        pageSetup.rightMargin = 2.6 * CM_TO_PT;  // 右 2.6cm

        // 2. 遍历段落应用样式
        addLog("正在识别层级并应用字体...");
        for (let i = 0; i < paragraphs.items.length; i++) {
          const para = paragraphs.items[i];
          const text = para.text.trim();

          if (i === 0) {
            // 假设第一行为标题
            para.font.name = "方正小标宋简体";
            para.font.size = 22; // 二号
            para.alignment = "Centered";
            para.lineSpacing = 35; // 标题行距稍大
          } else if (/^[一二三四五六七八九十]+、/.test(text)) {
            // 一级标题
            para.font.name = "黑体";
            para.font.size = 16; // 三号
            para.lineSpacing = 28;
          } else if (/^（[一二三四五六七八九十]+）/.test(text)) {
            // 二级标题
            para.font.name = "楷体_GB2312";
            para.font.size = 16; // 三号
            // 根据某些单位习惯可增加加粗：para.font.bold = true;
            para.lineSpacing = 28;
          } else if (/^[0-9]+\./.test(text)) {
            // 三级标题
            para.font.name = "仿宋_GB2312";
            para.font.bold = true; // 常用规范：三级标题仿宋加粗
            para.font.size = 16;
            para.lineSpacing = 28;
          } else {
            // 普通正文
            para.font.name = "仿宋_GB2312";
            para.font.size = 16; // 三号
            para.lineSpacing = 28; // 固定值 28 磅
          }
        }

        await context.sync();
        setStatus('success');
        addLog("格式化完成");
      });
    } catch (error) {
      console.error(error);
      setStatus('error');
      addLog("错误: " + error.message);
    }
  };

  return (
    <div className="flex flex-col h-screen bg-gray-50 p-4 font-sans text-gray-800">
      <header className="mb-6">
        <h1 className="text-xl font-bold flex items-center gap-2 text-red-700">
          <FileText size={24} />
          公文助手 (GB/T 9704)
        </h1>
        <p className="text-xs text-gray-500 mt-1">符合国家标准党政机关公文排版</p>
      </header>

      <main className="flex-1 space-y-4">
        <div className="bg-white p-4 rounded-xl shadow-sm border border-gray-200">
          <h2 className="text-sm font-semibold mb-3 flex items-center gap-1">
            <Settings size={16} /> 快捷操作
          </h2>
          <button
            onClick={formatDocument}
            disabled={status === 'processing'}
            className={`w-full py-3 rounded-lg font-medium transition-all flex items-center justify-center gap-2 ${
              status === 'processing' 
                ? 'bg-gray-200 text-gray-400 cursor-not-allowed'
                : 'bg-red-600 text-white hover:bg-red-700 active:scale-95 shadow-md'
            }`}
          >
            {status === 'processing' ? '正在排版...' : '一键标准格式化'}
          </button>
        </div>

        {/* 状态指示 */}
        <div className="bg-white p-4 rounded-xl shadow-sm border border-gray-200">
          <h2 className="text-sm font-semibold mb-2">执行状态</h2>
          <div className="space-y-2">
            {status === 'success' && (
              <div className="flex items-center gap-2 text-green-600 text-sm">
                <CheckCircle size={16} /> 排版成功！请检查页码及附件。
              </div>
            )}
            {status === 'error' && (
              <div className="flex items-center gap-2 text-red-600 text-sm">
                <AlertTriangle size={16} /> 执行失败，请检查字体安装。
              </div>
            )}
            <div className="text-xs text-gray-400 font-mono space-y-1">
              {log.map((item, idx) => (
                <div key={idx}>&gt; {item}</div>
              ))}
            </div>
          </div>
        </div>

        {/* 规范提示 */}
        <div className="bg-blue-50 p-4 rounded-xl border border-blue-100">
          <h3 className="text-blue-800 text-xs font-bold flex items-center gap-1 mb-2">
            <Info size={14} /> 技术要点
          </h3>
          <ul className="text-[10px] text-blue-700 space-y-1 list-disc pl-4">
            <li>自动设置 22 行 x 28 字预览版心。</li>
            <li>必须安装“仿宋_GB2312”与“方正小标宋”。</li>
            <li>页边距：上3.7/下3.5/左2.8/右2.6。</li>
          </ul>
        </div>
      </main>

      <footer className="mt-auto pt-4 text-center text-[10px] text-gray-400 border-t">
        符合 GB/T 9704-2012 国家标准
      </footer>
    </div>
  );
};

export default App;