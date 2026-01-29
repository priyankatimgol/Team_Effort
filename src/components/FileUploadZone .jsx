
import { Upload, FileSpreadsheet, X, Download, Plus, ChevronDown } from 'lucide-react';

// 1. File Upload Zone Component
const FileUploadZone = ({ isDragging, handleDragOver, handleDragLeave, handleDrop, handleFileInput }) => (
  <div
    onDragOver={handleDragOver}
    onDragLeave={handleDragLeave}
    onDrop={handleDrop}
    className={`p-12 text-center border-2 border-dashed rounded-lg transition-all ${
      isDragging ? 'border-blue-500 bg-blue-50' : 'border-gray-300 bg-white'
    }`}
  >
    <FileSpreadsheet className="w-16 h-16 mx-auto mb-4 text-blue-500" />
    <h3 className="text-xl font-semibold mb-2">
      {isDragging ? 'Drop your file here' : 'Drag & Drop Excel File'}
    </h3>
    <p className="text-gray-600 mb-4">or</p>
    <label className="inline-flex items-center gap-2 px-4 py-2 bg-blue-500 text-white rounded-lg cursor-pointer hover:bg-blue-600">
      <Upload size={20} />
      Browse Files
      <input
        type="file"
        className="hidden"
        accept=".xlsx,.xls"
        onChange={handleFileInput}
      />
    </label>
    <p className="text-sm text-gray-500 mt-4">Supported formats: .xlsx, .xls</p>
  </div>
);
export default FileUploadZone;