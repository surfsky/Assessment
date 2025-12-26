import { useState } from 'react'
import { processAssessmentFile } from './utils/excelProcessor'

function App() {
  const [isProcessing, setIsProcessing] = useState(false)
  const [log, setLog] = useState<string[]>([])

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      const file = e.target.files[0]
      setLog([`已选择文件: ${file.name}`])
      
      try {
        setIsProcessing(true)
        await processAssessmentFile(file, (msg) => setLog(prev => [...prev, msg]))
        setLog(prev => [...prev, '处理完成！'])
      } catch (error) {
        console.error(error)
        setLog(prev => [...prev, `错误: ${error instanceof Error ? error.message : '未知错误'}`])
      } finally {
        setIsProcessing(false)
        // Reset file input value to allow re-uploading the same file if needed
        e.target.value = ''
      }
    }
  }

  return (
    <div className="min-h-screen bg-gray-100 p-8">
      <div className="max-w-2xl mx-auto bg-white rounded-lg shadow-md p-6 relative">
        <h1 className="text-2xl font-bold mb-6 text-gray-800">考核评分表生成工具</h1>
        
        <a 
          href="考核模版.xlsx" 
          download 
          className="absolute top-6 right-6 px-3 py-1 bg-blue-50 text-blue-600 text-sm font-medium rounded hover:bg-blue-100 transition-colors"
        >
          ⬇ 下载模版
        </a>
        
        <div className="mb-6">
          <input
            type="file"
            accept=".xlsx"
            onChange={handleFileChange}
            disabled={isProcessing}
            className="block w-full text-sm text-gray-500
              file:mr-4 file:py-2 file:px-4
              file:rounded-md file:border-0
              file:text-sm file:font-semibold
              file:bg-blue-50 text-blue-700
              hover:file:bg-blue-100
              cursor-pointer"
          />
        </div>

        <div className="bg-gray-50 rounded p-4 h-64 overflow-y-auto border border-gray-200 font-mono text-sm">
          {log.map((entry, i) => (
            <div key={i} className="text-gray-600 mb-1">{entry}</div>
          ))}
          {log.length === 0 && <div className="text-gray-400">请上传文件以开始处理...</div>}
        </div>
        
        <div className="mt-4 text-xs text-gray-500">
          <p>说明：</p>
          <ul className="list-disc pl-5 mt-1 space-y-1">
            <li>请上传包含“人员情况表”和“指标余留”Sheet的Excel文件。</li>
            <li>程序将自动解析评分范围，并计算A/B档指标。</li>
            <li>结果将打包为ZIP下载，包含所有评分表及“本次指标余留表”。</li>
          </ul>
        </div>
      </div>
      
      <div className="mt-8 text-center text-sm text-gray-500">
        <p>© {new Date().getFullYear()} 考核评分表生成工具 <span className="text-red-500 font-bold">v1.1</span></p>
        <p className="mt-1">联系方式 (微信)：surfsky</p>
      </div>
    </div>
  )
}

export default App
