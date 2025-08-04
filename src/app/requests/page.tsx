// src/app/requests/page.tsx (o app/requests/page.tsx si no tienes src/)
'use client';

import { useState, useEffect, useCallback } from 'react';
import * as XLSX from 'xlsx';
import Link from 'next/link';

// Interfaces
interface Request {
  id: string;
  requestNumber: string;
  customerName: string;
  amount: number;
  status: 'approved' | 'rejected' | 'pending';
  submittedDate: string;
  reviewedDate?: string;
  reviewer?: string;
  comments?: string;
  priority: 'high' | 'medium' | 'low';
  department: string;
}

interface RequestStats {
  total: number;
  approved: number;
  rejected: number;
  pending: number;
  totalAmount: number;
  approvedAmount: number;
}

// Simular limitaciones del servidor B2S
const SERVER_LIMITS = {
  MAX_MEMORY_MB: 3072,
  CPU_CORES: 2,
  THROTTLE_DELAY_MS: 100,
  MAX_EXPORT_ROWS: 10000, // Límite para exportación
};

interface SystemLimits {
  memoryUsage: number;
  cpuUsage: number;
  storageUsed: number;
  networkLatency: number;
}

const RequestsDashboard: React.FC = () => {
  const [requests, setRequests] = useState<Request[]>([]);
  const [filteredRequests, setFilteredRequests] = useState<Request[]>([]);
  const [stats, setStats] = useState<RequestStats>({
    total: 0,
    approved: 0,
    rejected: 0,
    pending: 0,
    totalAmount: 0,
    approvedAmount: 0
  });
  const [isLoading, setIsLoading] = useState<boolean>(true);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [filterStatus, setFilterStatus] = useState<string>('all');
  const [searchTerm, setSearchTerm] = useState<string>('');
  const [systemLimits, setSystemLimits] = useState<SystemLimits>({
    memoryUsage: 25,
    cpuUsage: 15,
    storageUsed: 35,
    networkLatency: 75
  });

  // Generar datos mock
  const generateMockData = useCallback((): Request[] => {
    const customers = [
      'Minera Escondida', 'Codelco Norte', 'BHP Billiton', 'Anglo American',
      'Antofagasta Minerals', 'Teck Resources', 'Freeport McMoRan', 'Glencore',
      'Barrick Gold', 'Newmont Corporation', 'Rio Tinto', 'Vale',
      'Constructora Besalco', 'Salfa Corp', 'Echeverría Izquierdo', 'Socovesa'
    ];
    
    const departments = ['Mining', 'Construction', 'Energy', 'Transportation', 'Agriculture'];
    const reviewers = ['Juan Pérez', 'María González', 'Carlos Silva', 'Ana Martín', 'Diego Torres'];
    
    const mockRequests: Request[] = [];
    
    for (let i = 1; i <= 50000; i++) {
      const submittedDate = new Date();
      submittedDate.setDate(submittedDate.getDate() - Math.floor(Math.random() * 30));
      
      const status: 'approved' | 'rejected' | 'pending' = 
        Math.random() < 0.5 ? 'approved' : 
        Math.random() < 0.3 ? 'rejected' : 'pending';
      
      const reviewedDate = status !== 'pending' ? 
        new Date(submittedDate.getTime() + Math.floor(Math.random() * 7) * 24 * 60 * 60 * 1000) : 
        undefined;

      mockRequests.push({
        id: `REQ-${String(i).padStart(4, '0')}`,
        requestNumber: `TCRS-2024-${String(i).padStart(4, '0')}`,
        customerName: customers[Math.floor(Math.random() * customers.length)],
        amount: Math.floor(Math.random() * 500000000) + 1000000, // 1M - 500M CLP
        status,
        submittedDate: submittedDate.toISOString().split('T')[0],
        reviewedDate: reviewedDate?.toISOString().split('T')[0],
        reviewer: status !== 'pending' ? reviewers[Math.floor(Math.random() * reviewers.length)] : undefined,
        comments: status === 'rejected' ? 
          ['Documentación incompleta', 'Monto excede límite', 'Cliente no califica', 'Información financiera insuficiente'][Math.floor(Math.random() * 4)] :
          status === 'approved' ? 'Aprobado según políticas vigentes' : undefined,
        priority: Math.random() < 0.2 ? 'high' : Math.random() < 0.5 ? 'medium' : 'low',
        department: departments[Math.floor(Math.random() * departments.length)]
      });
    }
    
    return mockRequests;
  }, []);

  // Calcular estadísticas
  const calculateStats = useCallback((requestList: Request[]): RequestStats => {
    const approved = requestList.filter(r => r.status === 'approved');
    const rejected = requestList.filter(r => r.status === 'rejected');
    const pending = requestList.filter(r => r.status === 'pending');
    
    return {
      total: requestList.length,
      approved: approved.length,
      rejected: rejected.length,
      pending: pending.length,
      totalAmount: requestList.reduce((sum, r) => sum + r.amount, 0),
      approvedAmount: approved.reduce((sum, r) => sum + r.amount, 0)
    };
  }, []);

  // Simular carga del sistema
  useEffect(() => {
    const interval = setInterval(() => {
      setSystemLimits(prev => ({
        memoryUsage: Math.max(15, Math.min(85, prev.memoryUsage + Math.random() * 10 - 5)),
        cpuUsage: Math.max(10, Math.min(90, prev.cpuUsage + Math.random() * 15 - 7)),
        storageUsed: Math.max(30, Math.min(95, prev.storageUsed + Math.random() * 2 - 1)),
        networkLatency: 50 + Math.random() * 100
      }));
    }, 3000);

    return () => clearInterval(interval);
  }, []);

  // Cargar datos iniciales
  useEffect(() => {
    const loadData = async () => {
      setIsLoading(true);
      
      // Simular carga del servidor
      await new Promise(resolve => setTimeout(resolve, 1000));
      
      const mockData = generateMockData();
      setRequests(mockData);
      setFilteredRequests(mockData);
      setStats(calculateStats(mockData));
      setIsLoading(false);
    };

    loadData();
  }, [generateMockData, calculateStats]);

  // Filtrar requests
  useEffect(() => {
    let filtered = requests;
    
    if (filterStatus !== 'all') {
      filtered = filtered.filter(r => r.status === filterStatus);
    }
    
    if (searchTerm) {
      const term = searchTerm.toLowerCase();
      filtered = filtered.filter(r => 
        r.customerName.toLowerCase().includes(term) ||
        r.requestNumber.toLowerCase().includes(term) ||
        r.reviewer?.toLowerCase().includes(term)
      );
    }
    
    setFilteredRequests(filtered);
  }, [requests, filterStatus, searchTerm]);

  // Formatear moneda
  const formatCurrency = useCallback((amount: number): string => {
    return new Intl.NumberFormat('es-CL', {
      style: 'currency',
      currency: 'CLP',
      minimumFractionDigits: 0
    }).format(amount);
  }, []);

  // Exportar a Excel con limitaciones del servidor
  const exportToExcel = useCallback(async () => {
    if (filteredRequests.length === 0) {
      alert('No hay datos para exportar');
      return;
    }

    // Validar límites del servidor
    if (filteredRequests.length > SERVER_LIMITS.MAX_EXPORT_ROWS) {
      alert(`Límite del servidor: máximo ${SERVER_LIMITS.MAX_EXPORT_ROWS.toLocaleString()} filas para exportación`);
      return;
    }

    const estimatedMemoryMB = (filteredRequests.length * 0.5) / 1024; // ~0.5KB por fila
    const availableMemoryMB = SERVER_LIMITS.MAX_MEMORY_MB * (1 - systemLimits.memoryUsage / 100);
    
    if (estimatedMemoryMB > availableMemoryMB) {
      alert(`Memoria insuficiente para exportar. Necesario: ${estimatedMemoryMB.toFixed(1)}MB, Disponible: ${availableMemoryMB.toFixed(1)}MB`);
      return;
    }

    setIsExporting(true);
    
    try {
      // Simular aumento de carga del servidor
      setSystemLimits(prev => ({
        ...prev,
        cpuUsage: Math.min(95, prev.cpuUsage + 40),
        memoryUsage: Math.min(90, prev.memoryUsage + 30)
      }));

      // Throttling del servidor
      await new Promise(resolve => setTimeout(resolve, SERVER_LIMITS.THROTTLE_DELAY_MS * 2));

      // Preparar datos para exportación
      const exportData = filteredRequests.map(request => ({
        'Número Request': request.requestNumber,
        'Cliente': request.customerName,
        'Monto': request.amount,
        'Estado': request.status === 'approved' ? 'Aprobado' : 
                 request.status === 'rejected' ? 'Rechazado' : 'Pendiente',
        'Fecha Envío': request.submittedDate,
        'Fecha Revisión': request.reviewedDate || '',
        'Revisor': request.reviewer || '',
        'Prioridad': request.priority === 'high' ? 'Alta' : 
                    request.priority === 'medium' ? 'Media' : 'Baja',
        'Departamento': request.department,
        'Comentarios': request.comments || ''
      }));

      // Crear workbook
      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Requests');

      // Ajustar ancho de columnas
      const columnWidths = [
        { wch: 20 }, // Número Request
        { wch: 25 }, // Cliente
        { wch: 15 }, // Monto
        { wch: 12 }, // Estado
        { wch: 12 }, // Fecha Envío
        { wch: 12 }, // Fecha Revisión
        { wch: 20 }, // Revisor
        { wch: 10 }, // Prioridad
        { wch: 15 }, // Departamento
        { wch: 30 }  // Comentarios
      ];
      ws['!cols'] = columnWidths;

      // Aplicar estilos a headers
      const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
      for (let col = range.s.c; col <= range.e.c; col++) {
        const cellAddress = XLSX.utils.encode_cell({ r: 0, c: col });
        if (!ws[cellAddress]) ws[cellAddress] = { t: 's', v: '' };
        ws[cellAddress].s = {
          font: { bold: true },
          fill: { fgColor: { rgb: 'E8F5E8' } },
          border: {
            top: { style: 'thin' },
            bottom: { style: 'thin' },
            left: { style: 'thin' },
            right: { style: 'thin' }
          }
        };
      }

      // Simular procesamiento adicional
      await new Promise(resolve => setTimeout(resolve, 500));

      // Generar archivo
      const fileName = `requests_export_${new Date().toISOString().split('T')[0]}.xlsx`;
      XLSX.writeFile(wb, fileName);

      console.log(`✅ Exportación completada: ${filteredRequests.length} registros exportados`);
      console.log(`📊 Memoria estimada usada: ${estimatedMemoryMB.toFixed(1)}MB`);
      console.log(`⚡ Tiempo de procesamiento en servidor B2S simulado`);

    } catch (error) {
      console.error('Error al exportar:', error);
      alert('Error al exportar los datos. Intenta nuevamente.');
    } finally {
      setIsExporting(false);
      
      // Reducir carga del servidor gradualmente
      setTimeout(() => {
        setSystemLimits(prev => ({
          ...prev,
          cpuUsage: Math.max(15, prev.cpuUsage - 30),
          memoryUsage: Math.max(20, prev.memoryUsage - 20)
        }));
      }, 2000);
    }
  }, [filteredRequests, systemLimits]);

  // Obtener color del estado
  const getStatusColor = (status: string) => {
    switch (status) {
      case 'approved': return 'text-green-600 bg-green-50 border-green-200';
      case 'rejected': return 'text-red-600 bg-red-50 border-red-200';
      case 'pending': return 'text-yellow-600 bg-yellow-50 border-yellow-200';
      default: return 'text-gray-600 bg-gray-50 border-gray-200';
    }
  };

  // Obtener color de prioridad
  const getPriorityColor = (priority: string) => {
    switch (priority) {
      case 'high': return 'text-red-600 bg-red-50';
      case 'medium': return 'text-yellow-600 bg-yellow-50';
      case 'low': return 'text-green-600 bg-green-50';
      default: return 'text-gray-600 bg-gray-50';
    }
  };

  if (isLoading) {
    return (
      <div className="min-h-screen bg-gradient-to-br from-blue-500 via-purple-600 to-purple-800 p-4">
        <div className="max-w-6xl mx-auto">
          <div className="bg-white rounded-xl shadow-2xl p-8">
            <div className="text-center py-12">
              <div className="inline-block w-12 h-12 border-4 border-blue-500 border-t-transparent rounded-full animate-spin mb-4"></div>
              <p className="text-lg text-gray-600">Cargando datos del servidor...</p>
            </div>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-500 via-purple-600 to-purple-800 p-4">
      <div className="max-w-7xl mx-auto">
        {/* Server Status Bar */}
        <div className="bg-gray-800 text-white p-4 rounded-t-xl">
          <div className="flex flex-wrap items-center justify-between gap-4 text-sm">
            <div className="flex items-center gap-4">
              <div className="flex items-center gap-2">
                <span className="w-3 h-3 bg-green-400 rounded-full animate-pulse"></span>
                <span className="font-semibold">Azure B2S Server</span>
                <span className="text-gray-300">2 vCores | 4GB RAM | 5GB SSD</span>
              </div>
              <Link 
                href="/" 
                className="bg-blue-600 hover:bg-blue-700 px-3 py-1 rounded text-sm transition-colors"
              >
                ← Excel Reader
              </Link>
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
          <div className="bg-gradient-to-r from-gray-700 to-gray-900 text-white p-8">
            <h1 className="text-3xl font-bold mb-2">📋 Dashboard de Requests TCRS</h1>
            <p className="text-lg opacity-90">Gestión y exportación de solicitudes de crédito</p>
          </div>

          <div className="p-8">
            {/* Statistics Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 xl:grid-cols-6 gap-4 mb-8">
              <div className="bg-blue-50 p-6 rounded-lg border border-blue-200">
                <h3 className="text-3xl font-bold text-blue-600 mb-2">
                  {stats.total.toLocaleString()}
                </h3>
                <p className="text-blue-800 font-medium">Total Requests</p>
              </div>
              <div className="bg-green-50 p-6 rounded-lg border border-green-200">
                <h3 className="text-3xl font-bold text-green-600 mb-2">
                  {stats.approved.toLocaleString()}
                </h3>
                <p className="text-green-800 font-medium">Aprobados</p>
              </div>
              <div className="bg-red-50 p-6 rounded-lg border border-red-200">
                <h3 className="text-3xl font-bold text-red-600 mb-2">
                  {stats.rejected.toLocaleString()}
                </h3>
                <p className="text-red-800 font-medium">Rechazados</p>
              </div>
              <div className="bg-yellow-50 p-6 rounded-lg border border-yellow-200">
                <h3 className="text-3xl font-bold text-yellow-600 mb-2">
                  {stats.pending.toLocaleString()}
                </h3>
                <p className="text-yellow-800 font-medium">Pendientes</p>
              </div>
              <div className="bg-purple-50 p-6 rounded-lg border border-purple-200">
                <h3 className="text-2xl font-bold text-purple-600 mb-2">
                  {formatCurrency(stats.totalAmount)}
                </h3>
                <p className="text-purple-800 font-medium">Monto Total</p>
              </div>
              <div className="bg-indigo-50 p-6 rounded-lg border border-indigo-200">
                <h3 className="text-2xl font-bold text-indigo-600 mb-2">
                  {formatCurrency(stats.approvedAmount)}
                </h3>
                <p className="text-indigo-800 font-medium">Aprobado</p>
              </div>
            </div>

            {/* Filters and Export */}
            <div className="flex flex-wrap items-center justify-between gap-4 mb-6">
              <div className="flex flex-wrap items-center gap-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Filtrar por Estado:</label>
                  <select 
                    value={filterStatus} 
                    onChange={(e) => setFilterStatus(e.target.value)}
                    className="border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-blue-500"
                  >
                    <option value="all">Todos</option>
                    <option value="approved">Aprobados</option>
                    <option value="rejected">Rechazados</option>
                    <option value="pending">Pendientes</option>
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Buscar:</label>
                  <input
                    type="text"
                    placeholder="Cliente, request, revisor..."
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    className="border border-gray-300 rounded-lg px-3 py-2 focus:outline-none focus:ring-2 focus:ring-blue-500"
                  />
                </div>
              </div>
              
              <button
                onClick={exportToExcel}
                disabled={isExporting || filteredRequests.length === 0}
                className={`
                  flex items-center gap-2 px-6 py-3 rounded-lg font-semibold transition-all duration-200
                  ${isExporting || filteredRequests.length === 0
                    ? 'bg-gray-300 text-gray-500 cursor-not-allowed'
                    : 'bg-green-600 text-white hover:bg-green-700 transform hover:-translate-y-1 shadow-lg'
                  }
                `}
              >
                {isExporting ? (
                  <>
                    <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></div>
                    Exportando...
                  </>
                ) : (
                  <>
                    📊 Exportar a Excel ({filteredRequests.length.toLocaleString()})
                  </>
                )}
              </button>
            </div>

            {/* Results count */}
            <div className="mb-4 text-sm text-gray-600">
              Mostrando {filteredRequests.length.toLocaleString()} de {requests.length.toLocaleString()} requests
              {filteredRequests.length > 100 && (
                <span className="text-orange-600 ml-2">
                  (tabla limitada a 100 filas para rendimiento)
                </span>
              )}
            </div>

            {/* Table */}
            <div className="bg-white rounded-lg shadow-md overflow-hidden border">
              <div className="overflow-x-auto max-h-96">
                <table className="w-full">
                  <thead className="bg-gray-100 sticky top-0">
                    <tr>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Request #</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Cliente</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Monto</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Estado</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Prioridad</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Fecha Envío</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Revisor</th>
                      <th className="px-4 py-3 text-left font-medium text-gray-900">Departamento</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRequests.slice(0, 100).map((request, index) => (
                      <tr key={request.id} className={index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                        <td className="px-4 py-3 text-sm font-medium text-blue-600">
                          {request.requestNumber}
                        </td>
                        <td className="px-4 py-3 text-sm text-gray-900">
                          {request.customerName}
                        </td>
                        <td className="px-4 py-3 text-sm font-semibold text-gray-900">
                          {formatCurrency(request.amount)}
                        </td>
                        <td className="px-4 py-3 text-sm">
                          <span className={`px-2 py-1 rounded-full text-xs font-medium border ${getStatusColor(request.status)}`}>
                            {request.status === 'approved' ? 'Aprobado' : 
                             request.status === 'rejected' ? 'Rechazado' : 'Pendiente'}
                          </span>
                        </td>
                        <td className="px-4 py-3 text-sm">
                          <span className={`px-2 py-1 rounded text-xs font-medium ${getPriorityColor(request.priority)}`}>
                            {request.priority === 'high' ? 'Alta' : 
                             request.priority === 'medium' ? 'Media' : 'Baja'}
                          </span>
                        </td>
                        <td className="px-4 py-3 text-sm text-gray-700">
                          {request.submittedDate}
                        </td>
                        <td className="px-4 py-3 text-sm text-gray-700">
                          {request.reviewer || '-'}
                        </td>
                        <td className="px-4 py-3 text-sm text-gray-700">
                          {request.department}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Export Limitations Info */}
            <div className="mt-6 p-4 bg-orange-50 border border-orange-200 rounded-lg">
              <h4 className="font-semibold text-orange-800 mb-2">📊 Limitaciones de Exportación - Servidor B2S:</h4>
              <ul className="text-sm text-orange-700 space-y-1">
                <li>• Máximo {SERVER_LIMITS.MAX_EXPORT_ROWS.toLocaleString()} filas por exportación</li>
                <li>• Memoria disponible: {(SERVER_LIMITS.MAX_MEMORY_MB * (1 - systemLimits.memoryUsage / 100) / 1024).toFixed(1)}GB</li>
                <li>• Throttling del servidor: {SERVER_LIMITS.THROTTLE_DELAY_MS}ms por operación</li>
                <li>• {SERVER_LIMITS.CPU_CORES} vCores disponibles para procesamiento paralelo</li>
              </ul>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default RequestsDashboard;