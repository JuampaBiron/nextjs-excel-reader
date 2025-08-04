'use client';

import { useState, useRef, useCallback, useEffect } from 'react';
import * as XLSX from 'xlsx';

// Configuración del servidor B2S simulado
const SERVER_LIMITS = {
  MAX_MEMORY_MB: 3072, // 3GB disponibles para la app (de 4GB total)
  MAX_FILE_SIZE_MB: 50, // Límite seguro para archivos Excel
  MAX_STORAGE_GB: 5, // 5 GiB Premium SSD
  CPU_CORES: 2, // 2 vCores
  THROTTLE_DELAY_MS: 100, // Simular latencia de servidor
  MAX_CONCURRENT_OPERATIONS: 1, // Burstable tier limitation
};

// Interfaces
interface FileInfo {
  name: string;
  size: number;
  type: string;
  lastModified: number;
  amountColumn: string;
}

interface ProcessedResults {
  headers: string[];
  data: Record<string, any>[];
  totalAmount: number;
  validRows: number;
  totalRows: number;
  amountColumn: string;
  averageAmount: number;
}

interface PerformanceData {
  totalTime: number;
  readTime: number;
  parseTime: number;
  conversionTime: number;
  processingTime: number;
  fileSize: number;
  fileName: string;
  throughput: number;
  cpuCores: number | string;
  memoryUsed: number;
  serverLoad: number;
  throttleDelay: number;
}

interface SystemLimits {
  memoryUsage: number;
  cpuUsage: number;
  storageUsed: number;
  networkLatency: number;
}

const ExcelReader: React.FC = () => {
  // Estados con tipos específicos
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);
  const [results, setResults] = useState<ProcessedResults | null>(null);
  const [fileInfo, setFileInfo] = useState<FileInfo | null>(null);
  const [performanceData, setPerformanceData] = useState<PerformanceData | null>(null);
  const [isDragOver, setIsDragOver] = useState<boolean>(false);
  const [systemLimits, setSystemLimits] = useState<SystemLimits>({
    memoryUsage: 0,
    cpuUsage: 0,
    storageUsed: 0,
    networkLatency: 0
  });

  const fileInputRef = useRef<HTMLInputElement>(null);
  const [isProcessing, setIsProcessing] = useState<boolean>(false);

  // Simular carga del sistema cada 5 segundos
  useEffect(() => {
    const interval = setInterval(() => {
      setSystemLimits(prev => ({
        memoryUsage: Math.min(100, prev.memoryUsage + Math.random() * 10 - 5),
        cpuUsage: Math.min(100, prev.cpuUsage + Math.random() * 15 - 7),
        storageUsed: Math.min(100, prev.storageUsed + Math.random() * 2),
        networkLatency: 50 + Math.random() * 100
      }));
    }, 5000);

    return () => clearInterval(interval);
  }, []);

  // Función para simular throttling del servidor
  const serverThrottle = useCallback(async (operation: string): Promise<void> => {
    const baseDelay = SERVER_LIMITS.THROTTLE_DELAY_MS;
    const cpuLoad = systemLimits.cpuUsage / 100;
    const memoryLoad = systemLimits.memoryUsage / 100;
    
    // Aumentar delay basado en la carga del sistema
    const adjustedDelay = baseDelay * (1 + cpuLoad + memoryLoad);
    
    await new Promise(resolve => setTimeout(resolve, adjustedDelay));
  }, [systemLimits]);

  // Función para formatear moneda
  const formatCurrency = useCallback((amount: number): string => {
    return new Intl.NumberFormat('es-CL', {
      style: 'currency',
      currency: 'CLP',
      minimumFractionDigits: 0
    }).format(amount);
  }, []);

  // Función para formatear bytes
  const formatBytes = useCallback((bytes: number): string => {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
  }, []);

  // Validar límites del servidor antes de procesar
  const validateServerLimits = useCallback((file: File): string | null => {
    const fileSizeMB = file.size / (1024 * 1024);
    
    // Verificar tamaño máximo de archivo
    if (fileSizeMB > SERVER_LIMITS.MAX_FILE_SIZE_MB) {
      return `Archivo demasiado grande (${fileSizeMB.toFixed(1)}MB). Máximo permitido: ${SERVER_LIMITS.MAX_FILE_SIZE_MB}MB`;
    }

    // Verificar memoria disponible
    const estimatedMemoryUsage = fileSizeMB * 3; // Excel usa ~3x el tamaño en memoria
    const availableMemoryMB = SERVER_LIMITS.MAX_MEMORY_MB * (1 - systemLimits.memoryUsage / 100);
    
    if (estimatedMemoryUsage > availableMemoryMB) {
      return `Memoria insuficiente. Necesario: ${estimatedMemoryUsage.toFixed(1)}MB, Disponible: ${availableMemoryMB.toFixed(1)}MB`;
    }

    // Verificar almacenamiento
    const storageUsedGB = (SERVER_LIMITS.MAX_STORAGE_GB * systemLimits.storageUsed) / 100;
    if (storageUsedGB > SERVER_LIMITS.MAX_STORAGE_GB * 0.9) {
      return `Almacenamiento casi lleno (${storageUsedGB.toFixed(1)}GB/${SERVER_LIMITS.MAX_STORAGE_GB}GB)`;
    }

    // Verificar si ya hay operaciones en proceso
    if (isProcessing) {
      return `Servidor ocupado. Máximo ${SERVER_LIMITS.MAX_CONCURRENT_OPERATIONS} operación concurrente permitida`;
    }

    return null;
  }, [systemLimits, isProcessing]);

  // Manejar archivo con limitaciones de servidor
  const handleFile = useCallback(async (file: File): Promise<void> => {
    const startTime = performance.now();
    
    // Validar tipo de archivo
    const validTypes = [
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'application/vnd.ms-excel'
    ];
    
    if (!validTypes.includes(file.type) && !file.name.match(/\.(xlsx|xls)$/i)) {
      setError('Por favor selecciona un archivo Excel válido (.xlsx o .xls)');
      return;
    }

    // Validar límites del servidor
    const limitError = validateServerLimits(file);
    if (limitError) {
      setError(limitError);
      return;
    }

    setIsLoading(true);
    setIsProcessing(true);
    setError(null);
    
    try {
      // Simular aumento de carga del servidor
      setSystemLimits(prev => ({
        ...prev,
        cpuUsage: Math.min(100, prev.cpuUsage + 30),
        memoryUsage: Math.min(100, prev.memoryUsage + 25)
      }));

      // Throttling inicial
      await serverThrottle('file-read');
      
      // Leer archivo
      const arrayBuffer = await file.arrayBuffer();
      const readTime = performance.now();
      
      // Throttling para parsing
      await serverThrottle('excel-parse');
      
      // Parsear Excel
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const parseTime = performance.now();
      
      // Throttling para conversión
      await serverThrottle('json-conversion');
      
      // Convertir a JSON
      const jsonData: any[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
      const conversionTime = performance.now();
      
      if (jsonData.length === 0) {
        throw new Error('El archivo Excel está vacío');
      }

      // Throttling para procesamiento
      await serverThrottle('data-processing');
      
      // Procesar datos
      const processedResults = await processExcelDataWithLimits(jsonData);
      const processingTime = performance.now();
      
      // Calcular métricas de rendimiento del servidor
      const totalTime = processingTime - startTime;
      const memoryUsedMB = (file.size / (1024 * 1024)) * 3; // Estimación
      
      const performanceMetrics: PerformanceData = {
        totalTime,
        readTime: readTime - startTime,
        parseTime: parseTime - readTime,
        conversionTime: conversionTime - parseTime,
        processingTime: processingTime - conversionTime,
        fileSize: file.size,
        fileName: file.name,
        throughput: (file.size / totalTime * 1000 / 1024 / 1024), // MB/s (reducido por throttling)
        cpuCores: SERVER_LIMITS.CPU_CORES,
        memoryUsed: memoryUsedMB,
        serverLoad: systemLimits.cpuUsage,
        throttleDelay: SERVER_LIMITS.THROTTLE_DELAY_MS
      };

      // Actualizar estados
      setResults(processedResults);
      setFileInfo({
        name: file.name,
        size: file.size,
        type: file.type,
        lastModified: file.lastModified,
        amountColumn: processedResults.amountColumn
      });
      setPerformanceData(performanceMetrics);
      
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : 'Error desconocido';
      setError(`Error del servidor: ${errorMessage}`);
    } finally {
      setIsLoading(false);
      setIsProcessing(false);
      
      // Reducir carga del servidor gradualmente
      setTimeout(() => {
        setSystemLimits(prev => ({
          ...prev,
          cpuUsage: Math.max(10, prev.cpuUsage - 20),
          memoryUsage: Math.max(15, prev.memoryUsage - 15)
        }));
      }, 2000);
    }
  }, [validateServerLimits, serverThrottle, systemLimits]);

  // Procesar datos con limitaciones de servidor
  const processExcelDataWithLimits = useCallback(async (jsonData: any[][]): Promise<ProcessedResults> => {
    const headers: string[] = jsonData[0];
    
    // Buscar columna Amount
    let amountColumnIndex = -1;
    const possibleAmountColumns = [
      'amount', 'Amount', 'AMOUNT', 
      'total', 'Total', 'TOTAL', 
      'valor', 'Valor', 'VALOR',
      'monto', 'Monto', 'MONTO'
    ];
    
    for (let i = 0; i < headers.length; i++) {
      if (possibleAmountColumns.includes(headers[i])) {
        amountColumnIndex = i;
        break;
      }
    }

    if (amountColumnIndex === -1) {
      throw new Error('No se encontró una columna llamada "Amount" (o variaciones como Total, Valor, Monto, etc.)');
    }

    // Procesar filas de datos con throttling para archivos grandes
    const dataRows = jsonData.slice(1);
    let totalAmount = 0;
    let validRows = 0;
    const processedData: Record<string, any>[] = [];

    // Procesar en lotes para evitar bloquear el servidor
    const batchSize = 1000;
    for (let i = 0; i < dataRows.length; i += batchSize) {
      if (i > 0) {
        // Throttling entre lotes
        await new Promise(resolve => setTimeout(resolve, 10));
      }
      
      const batch = dataRows.slice(i, i + batchSize);
      batch.forEach((row: any[]) => {
        const rowData: Record<string, any> = {};
        headers.forEach((header: string, idx: number) => {
          rowData[header] = row[idx] || '';
        });
        
        // Procesar columna amount
        if (row[amountColumnIndex] != null && row[amountColumnIndex] !== '') {
          const amount = parseFloat(row[amountColumnIndex]);
          if (!isNaN(amount)) {
            totalAmount += amount;
            validRows++;
          }
        }
        
        processedData.push(rowData);
      });
    }

    return {
      headers,
      data: processedData,
      totalAmount,
      validRows,
      totalRows: dataRows.length,
      amountColumn: headers[amountColumnIndex],
      averageAmount: validRows > 0 ? totalAmount / validRows : 0
    };
  }, []);

  // Eventos de drag and drop
  const handleDragOver = useCallback((e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    setIsDragOver(true);
  }, []);

  const handleDragLeave = useCallback((): void => {
    setIsDragOver(false);
  }, []);

  const handleDrop = useCallback((e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    setIsDragOver(false);
    const files = e.dataTransfer.files;
    if (files.length > 0) {
      handleFile(files[0]);
    }
  }, [handleFile]);

  // Manejar cambio de input
  const handleFileInputChange = useCallback((e: React.ChangeEvent<HTMLInputElement>): void => {
    if (e.target.files && e.target.files.length > 0) {
      handleFile(e.target.files[0]);
    }
  }, [handleFile]);

  // Reset aplicación
  const resetApp = useCallback((): void => {
    setResults(null);
    setFileInfo(null);
    setPerformanceData(null);
    setError(null);
    setIsLoading(false);
    setIsProcessing(false);
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  }, []);

  // Verificar si una columna es de tipo amount
  const isAmountColumn = useCallback((header: string): boolean => {
    return header.toLowerCase().includes('amount') || 
           header.toLowerCase().includes('total') || 
           header.toLowerCase().includes('valor') ||
           header.toLowerCase().includes('monto');
  }, []);

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-500 via-purple-600 to-purple-800 p-4">
      <div className="max-w-6xl mx-auto">
        {/* Server Status Bar */}
        <div className="bg-gray-800 text-white p-4 rounded-t-xl">
          <div className="flex flex-wrap items-center justify-between gap-4 text-sm">
            <div className="flex items-center gap-2">
              <span className="w-3 h-3 bg-green-400 rounded-full animate-pulse"></span>
              <span className="font-semibold">Azure B2S Server</span>
              <span className="text-gray-300">2 vCores | 4GB RAM | 5GB SSD</span>
            </div>
            <div className="flex gap-4 text-xs">
              <span>CPU: {systemLimits.cpuUsage.toFixed(0)}%</span>
              <span>RAM: {systemLimits.memoryUsage.toFixed(0)}%</span>
              <span>Storage: {systemLimits.storageUsed.toFixed(1)}%</span>
              <span>Latency: {systemLimits.networkLatency.toFixed(0)}ms</span>
            </div>
          </div>
          
          {/* Resource Bars */}
          <div className="mt-2 grid grid-cols-3 gap-4">
            <div>
              <div className="flex justify-between text-xs mb-1">
                <span>CPU</span>
                <span>{systemLimits.cpuUsage.toFixed(0)}%</span>
              </div>
              <div className="w-full bg-gray-700 rounded-full h-2">
                <div 
                  className={`h-2 rounded-full transition-all duration-500 ${
                    systemLimits.cpuUsage > 80 ? 'bg-red-500' : 
                    systemLimits.cpuUsage > 60 ? 'bg-yellow-500' : 'bg-green-500'
                  }`}
                  style={{ width: `${Math.min(100, systemLimits.cpuUsage)}%` }}
                ></div>
              </div>
            </div>
            <div>
              <div className="flex justify-between text-xs mb-1">
                <span>Memory</span>
                <span>{systemLimits.memoryUsage.toFixed(0)}%</span>
              </div>
              <div className="w-full bg-gray-700 rounded-full h-2">
                <div 
                  className={`h-2 rounded-full transition-all duration-500 ${
                    systemLimits.memoryUsage > 80 ? 'bg-red-500' : 
                    systemLimits.memoryUsage > 60 ? 'bg-yellow-500' : 'bg-green-500'
                  }`}
                  style={{ width: `${Math.min(100, systemLimits.memoryUsage)}%` }}
                ></div>
              </div>
            </div>
            <div>
              <div className="flex justify-between text-xs mb-1">
                <span>Storage</span>
                <span>{systemLimits.storageUsed.toFixed(1)}%</span>
              </div>
              <div className="w-full bg-gray-700 rounded-full h-2">
                <div 
                  className={`h-2 rounded-full transition-all duration-500 ${
                    systemLimits.storageUsed > 80 ? 'bg-red-500' : 
                    systemLimits.storageUsed > 60 ? 'bg-yellow-500' : 'bg-green-500'
                  }`}
                  style={{ width: `${Math.min(100, systemLimits.storageUsed)}%` }}
                ></div>
              </div>
            </div>
          </div>
        </div>

        {/* Container principal */}
        <div className="bg-white rounded-b-xl shadow-2xl overflow-hidden">
          {/* Header */}
          <div className="bg-gradient-to-r from-gray-700 to-gray-900 text-white p-8 text-center">
            <h1 className="text-3xl font-bold mb-2">📊 Excel Reader - Azure B2S Limited</h1>
            <p className="text-lg opacity-90">Simulando recursos limitados de servidor Azure B2S</p>
            <div className="mt-2 text-sm opacity-75">
              Límites: {SERVER_LIMITS.MAX_FILE_SIZE_MB}MB máx | {SERVER_LIMITS.MAX_MEMORY_MB}MB RAM | {SERVER_LIMITS.CPU_CORES} vCores
            </div>
          </div>

          <div className="p-8">
            {/* Upload Section */}
            {!results && (
              <div 
                className={`
                  bg-gray-50 border-2 border-dashed rounded-xl p-8 text-center transition-all duration-300 cursor-pointer
                  ${isDragOver 
                    ? 'border-blue-500 bg-blue-50 scale-105' 
                    : 'border-gray-300 hover:border-blue-400 hover:bg-blue-50'
                  }
                  ${isProcessing ? 'opacity-50 pointer-events-none' : ''}
                `}
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                onDrop={handleDrop}
              >
                <div className="text-6xl mb-4">📁</div>
                <h3 className="text-xl font-semibold text-gray-800 mb-2">
                  Selecciona o arrastra tu archivo Excel
                </h3>
                <p className="text-gray-600 mb-2">
                  Formatos soportados: .xlsx, .xls
                </p>
                <p className="text-sm text-orange-600 mb-6">
                  ⚠️ Límite del servidor: {SERVER_LIMITS.MAX_FILE_SIZE_MB}MB máximo
                </p>
                
                <div className="relative inline-block">
                  <input
                    ref={fileInputRef}
                    type="file"
                    className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                    accept=".xlsx,.xls"
                    onChange={handleFileInputChange}
                    disabled={isProcessing}
                  />
                  <button 
                    className={`
                      bg-gradient-to-r from-blue-500 to-purple-600 text-white px-8 py-3 rounded-lg font-semibold 
                      hover:from-blue-600 hover:to-purple-700 transform hover:-translate-y-1 transition-all duration-200 shadow-lg
                      ${isProcessing ? 'opacity-50 cursor-not-allowed' : ''}
                    `}
                    disabled={isProcessing}
                  >
                    {isProcessing ? 'Servidor Ocupado...' : 'Seleccionar Archivo'}
                  </button>
                </div>
              </div>
            )}

            {/* Loading Section */}
            {isLoading && (
              <div className="text-center py-12">
                <div className="inline-block w-12 h-12 border-4 border-blue-500 border-t-transparent rounded-full animate-spin mb-4"></div>
                <p className="text-lg text-gray-600">Procesando archivo en servidor limitado...</p>
                <p className="text-sm text-gray-500 mt-2">
                  CPU: {systemLimits.cpuUsage.toFixed(0)}% | RAM: {systemLimits.memoryUsage.toFixed(0)}%
                </p>
              </div>
            )}

            {/* Error Section */}
            {error && (
              <div className="bg-red-50 border border-red-200 rounded-lg p-6 mb-6">
                <h4 className="text-red-800 font-semibold mb-2">❌ Error del servidor Azure B2S</h4>
                <p className="text-red-700 mb-4">{error}</p>
                <button 
                  onClick={() => setError(null)}
                  className="bg-red-600 text-white px-4 py-2 rounded-md hover:bg-red-700 transition-colors"
                >
                  Reintentar
                </button>
              </div>
            )}

            {/* File Info */}
            {fileInfo && (
              <div className="bg-blue-50 border-l-4 border-blue-400 p-6 mb-6">
                <h4 className="text-blue-800 font-semibold mb-3">📄 Información del Archivo</h4>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-2 text-sm">
                  <p><span className="font-medium">Nombre:</span> {fileInfo.name}</p>
                  <p><span className="font-medium">Tamaño:</span> {formatBytes(fileInfo.size)}</p>
                  <p><span className="font-medium">Tipo:</span> {fileInfo.type}</p>
                  <p><span className="font-medium">Columna Amount:</span> {fileInfo.amountColumn}</p>
                  <p className="md:col-span-2">
                    <span className="font-medium">Última modificación:</span> {new Date(fileInfo.lastModified).toLocaleString()}
                  </p>
                </div>
              </div>
            )}

            {/* Results Section */}
            {results && (
              <div className="bg-green-50 rounded-xl p-6 mb-6 border border-green-200">
                <div className="flex flex-col sm:flex-row justify-between items-start sm:items-center mb-6 gap-4">
                  <h3 className="text-green-800 font-bold text-xl">✅ Resultados del Procesamiento</h3>
                  <button 
                    onClick={resetApp}
                    className="bg-red-500 text-white px-4 py-2 rounded-md hover:bg-red-600 transition-colors"
                  >
                    Nuevo Archivo
                  </button>
                </div>

                {/* Summary Cards */}
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 mb-6">
                  <div className="bg-white p-6 rounded-lg shadow-md text-center">
                    <h3 className="text-3xl font-bold text-green-600 mb-2">
                      {results.totalRows.toLocaleString()}
                    </h3>
                    <p className="text-gray-600">Filas Procesadas</p>
                  </div>
                  <div className="bg-white p-6 rounded-lg shadow-md text-center">
                    <h3 className="text-3xl font-bold text-green-600 mb-2">
                      {formatCurrency(results.totalAmount)}
                    </h3>
                    <p className="text-gray-600">Suma Total Amount</p>
                  </div>
                  <div className="bg-white p-6 rounded-lg shadow-md text-center">
                    <h3 className="text-3xl font-bold text-green-600 mb-2">
                      {results.validRows.toLocaleString()}
                    </h3>
                    <p className="text-gray-600">Filas Válidas</p>
                  </div>
                  <div className="bg-white p-6 rounded-lg shadow-md text-center">
                    <h3 className="text-3xl font-bold text-green-600 mb-2">
                      {formatCurrency(results.averageAmount)}
                    </h3>
                    <p className="text-gray-600">Promedio Amount</p>
                  </div>
                </div>

                {/* Data Table */}
                <div className="bg-white rounded-lg shadow-md overflow-hidden">
                  <div className="bg-green-500 text-white p-4 font-semibold">
                    📋 Datos Extraídos del Excel ({results.data.length.toLocaleString()} filas)
                  </div>
                  <div className="overflow-x-auto max-h-96">
                    <table className="w-full">
                      <thead className="bg-green-500 text-white sticky top-0">
                        <tr>
                          {results.headers.map((header: string, index: number) => (
                            <th key={index} className="px-4 py-3 text-left font-medium">
                              {header}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {results.data.slice(0, 100).map((row: Record<string, any>, rowIndex: number) => (
                          <tr key={rowIndex} className={rowIndex % 2 === 0 ? 'bg-gray-50' : 'bg-white'}>
                            {results.headers.map((header: string, colIndex: number) => {
                              const cellValue = row[header];
                              const isAmount = isAmountColumn(header);
                              
                              return (
                                <td 
                                  key={colIndex} 
                                  className={`px-4 py-3 text-sm ${isAmount ? 'font-semibold text-green-600' : 'text-gray-700'}`}
                                >
                                  {isAmount && !isNaN(parseFloat(cellValue)) 
                                    ? formatCurrency(parseFloat(cellValue)) 
                                    : String(cellValue || '')}
                                </td>
                              );
                            })}
                          </tr>
                        ))}
                        {results.data.length > 100 && (
                          <tr>
                            <td 
                              colSpan={results.headers.length} 
                              className="px-4 py-3 text-center text-gray-500 italic bg-gray-100"
                            >
                              ... y {(results.data.length - 100).toLocaleString()} filas más (mostrando primeras 100)
                            </td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>
              </div>
            )}

            {/* Performance Info */}
            {performanceData && (
              <div className="bg-orange-50 border-l-4 border-orange-400 p-6">
                <h4 className="text-orange-800 font-semibold mb-4">⚡ Métricas de Rendimiento - Servidor B2S</h4>
                <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-4">
                  <div className="bg-white p-4 rounded-lg text-center shadow-sm">
                    <div className="text-2xl font-bold text-orange-600">
                      {performanceData.totalTime.toFixed(0)}ms
                    </div>
                    <div className="text-xs text-gray-600">Tiempo Total</div>
                  </div>
                  <div className="bg-white p-4 rounded-lg text-center shadow-sm">
                    <div className="text-2xl font-bold text-orange-600">
                      {performanceData.memoryUsed.toFixed(1)}MB
                    </div>
                    <div className="text-xs text-gray-600">Memoria Usada</div>
                  </div>
                  <div className="bg-white p-4 rounded-lg text-center shadow-sm">
                    <div className="text-2xl font-bold text-orange-600">
                      {performanceData.serverLoad.toFixed(0)}%
                    </div>
                    <div className="text-xs text-gray-600">Carga Servidor</div>
                  </div>
                  <div className="bg-white p-4 rounded-lg text-center shadow-sm">
                    <div className="text-2xl font-bold text-orange-600">
                      {performanceData.throughput.toFixed(2)}MB/s
                    </div>
                    <div className="text-xs text-gray-600">Velocidad</div>
                  </div>
                  <div className="bg-white p-4 rounded-lg text-center shadow-sm">
                    <div className="text-2xl font-bold text-orange-600">
                      {performanceData.throttleDelay}ms
                    </div>
                    <div className="text-xs text-gray-600">Throttle Delay</div>
                  </div>
                  <div className="bg-white p-4 rounded-lg text-center shadow-sm">
                    <div className="text-2xl font-bold text-orange-600">
                      {performanceData.cpuCores}
                    </div>
                    <div className="text-xs text-gray-600">vCores</div>
                  </div>
                </div>
                
                <div className="mt-4 p-4 bg-yellow-100 rounded-lg text-sm">
                  <h5 className="font-semibold text-yellow-800 mb-2">📊 Análisis de Recursos:</h5>
                  <ul className="text-yellow-700 space-y-1">
                    <li>• Memoria estimada: {performanceData.memoryUsed.toFixed(1)}MB de {SERVER_LIMITS.MAX_MEMORY_MB}MB disponibles</li>
                    <li>• Tiempo aumentado por throttling del servidor ({performanceData.throttleDelay}ms por operación)</li>
                    <li>• Velocidad reducida vs cliente local debido a limitaciones de B2S tier</li>
                    <li>• {SERVER_LIMITS.MAX_CONCURRENT_OPERATIONS} operación concurrente máxima en Burstable tier</li>
                  </ul>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

export default ExcelReader;