// src/app/page.tsx (actualizar la existente)
import ExcelReader from '@/components/ExcelReader';
import Link from 'next/link';

export default function Home() {
  return (
    <main>
      {/* Navegación agregada al ExcelReader */}
      <div className="fixed top-4 right-4 z-50">
        <Link 
          href="/requests"
          className="bg-green-600 hover:bg-green-700 text-white px-4 py-2 rounded-lg shadow-lg transition-all duration-200 transform hover:-translate-y-1 font-semibold flex items-center gap-2"
        >
          📋 Ver Dashboard de Requests
        </Link>
      </div>
      <ExcelReader />
    </main>
  );
}