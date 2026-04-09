/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useEffect } from 'react';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
  PieChart, Pie, Cell 
} from 'recharts';
import { 
  LayoutDashboard, 
  Users, 
  CreditCard, 
  Briefcase, 
  PlusCircle,
  Table as TableIcon,
  BarChart3,
  CheckCircle2,
  XCircle,
  Download,
  AlertCircle
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { saveAs } from 'file-saver';

import { Card, CardContent, CardDescription, CardHeader, CardTitle } from '@/components/ui/card';
import { Button } from '@/components/ui/button';
import { Input } from '@/components/ui/input';
import { Label } from '@/components/ui/label';
import { 
  Table, 
  TableBody, 
  TableCell, 
  TableHead, 
  TableHeader, 
  TableRow 
} from '@/components/ui/table';
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs';
import { 
  Select, 
  SelectContent, 
  SelectItem, 
  SelectTrigger, 
  SelectValue 
} from '@/components/ui/select';

import { SurveyResponse, SERVICES } from './types';
import { SIMULATED_DATA } from './constants';
import { cn } from '@/lib/utils';
import { supabase, isSupabaseConfigured } from './lib/supabase';

export default function App() {
  const [data, setData] = useState<SurveyResponse[]>([]);
  const [isLoading, setIsLoading] = useState(true);
  const [activeTab, setActiveTab] = useState('dashboard');
  
  // Form state
  const [newResponse, setNewResponse] = useState<Partial<SurveyResponse>>({
    usesCard: true,
    agreeOnMinimumWage: 'De acuerdo',
    services: [],
    userName: ''
  });

  // Fetch data from Supabase or use simulated
  useEffect(() => {
    async function fetchData() {
      setIsLoading(true);
      if (isSupabaseConfigured) {
        try {
          const { data: surveys, error } = await supabase
            .from('surveys')
            .select('*')
            .order('timestamp', { ascending: false });

          if (error) throw error;
          
          if (surveys && surveys.length > 0) {
            setData(surveys);
          } else {
            // If DB is empty, use simulated data as initial state
            setData(SIMULATED_DATA);
          }
        } catch (error) {
          console.error('Error fetching surveys:', error);
          setData(SIMULATED_DATA);
        }
      } else {
        setData(SIMULATED_DATA);
      }
      setIsLoading(false);
    }

    fetchData();
  }, []);

  const stats = useMemo(() => {
    const total = data.length || 1; // Avoid division by zero
    const usersCount = data.filter(d => d.usesCard).length;
    const agreeCount = data.filter(d => d.agreeOnMinimumWage === 'De acuerdo').length;
    
    const serviceCounts = SERVICES.reduce((acc, service) => {
      acc[service] = data.filter(d => d.services.includes(service)).length;
      return acc;
    }, {} as Record<string, number>);

    return {
      total: data.length,
      usersCount,
      usersPercent: Math.round((usersCount / total) * 100),
      agreeCount,
      agreePercent: Math.round((agreeCount / total) * 100),
      serviceCounts
    };
  }, [data]);

  const chartData = useMemo(() => {
    return SERVICES.map(service => ({
      name: service,
      count: stats.serviceCounts[service]
    }));
  }, [stats]);

  const pieData = useMemo(() => [
    { name: 'De acuerdo', value: stats.agreeCount },
    { name: 'Desacuerdo', value: stats.total - stats.agreeCount }
  ], [stats]);

  const COLORS = ['#10b981', '#ef4444', '#3b82f6', '#f59e0b'];

  const handleAddResponse = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newResponse.userName) return;

    const response: Omit<SurveyResponse, 'id'> = {
      userName: newResponse.userName || 'Anónimo',
      usesCard: !!newResponse.usesCard,
      agreeOnMinimumWage: (newResponse.agreeOnMinimumWage as any) || 'De acuerdo',
      services: newResponse.services || [],
      timestamp: new Date().toISOString()
    };

    if (isSupabaseConfigured) {
      try {
        const { data: inserted, error } = await supabase
          .from('surveys')
          .insert([response])
          .select();

        if (error) throw error;
        if (inserted) {
          setData([inserted[0], ...data]);
        }
      } catch (error) {
        console.error('Error saving to Supabase:', error);
        // Fallback to local state for demo
        setData([{ ...response, id: `local-${Date.now()}` } as SurveyResponse, ...data]);
      }
    } else {
      setData([{ ...response, id: `local-${Date.now()}` } as SurveyResponse, ...data]);
    }

    setNewResponse({
      usesCard: true,
      agreeOnMinimumWage: 'De acuerdo',
      services: [],
      userName: ''
    });
    setActiveTab('data');
  };

  const exportToExcel = async () => {
    try {
      // Use dynamic import to avoid potential Vite transformation issues with exceljs
      const ExcelJS = await import('exceljs');
      const workbook = new (ExcelJS.Workbook || (ExcelJS as any).default.Workbook)();
      const worksheet = workbook.addWorksheet('Censo Supérate');

    // 1. Add Title and Header Info
    worksheet.mergeCells('A1:E1');
    const titleCell = worksheet.getCell('A1');
    titleCell.value = 'REPORTE DE CENSO - TARJETA SUPÉRATE';
    titleCell.font = { name: 'Arial Black', size: 16, color: { argb: 'FFFFFFFF' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
    titleCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF0F172A' } // Slate-900
    };

    worksheet.mergeCells('A2:E2');
    const dateCell = worksheet.getCell('A2');
    dateCell.value = `Generado el: ${new Date().toLocaleString()}`;
    dateCell.font = { italic: true, size: 10 };
    dateCell.alignment = { horizontal: 'right' };

    // 2. Add Summary Stats
    worksheet.addRow([]); // Spacer
    const summaryHeader = worksheet.addRow(['RESUMEN DE DATOS']);
    summaryHeader.getCell(1).font = { bold: true, size: 12 };
    
    worksheet.addRow(['Total Encuestados', stats.total]);
    worksheet.addRow(['Uso de Tarjeta (%)', `${stats.usersPercent}%`]);
    worksheet.addRow(['Acuerdo Salario (%)', `${stats.agreePercent}%`]);
    worksheet.addRow([]); // Spacer

    // 3. Define Table Headers
    const headerRow = worksheet.addRow([
      'Nombre Completo',
      'Usa Tarjeta',
      'Opinión Salario',
      'Servicios Recibidos',
      'Fecha de Registro'
    ]);

    // Style the header row
    headerRow.eachCell((cell) => {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFF1F5F9' } // Slate-100
      };
      cell.font = { bold: true, color: { argb: 'FF334155' } }; // Slate-700
      cell.border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'medium' },
        right: { style: 'thin' }
      };
    });

    // 4. Add Data Rows
    data.forEach((item) => {
      const row = worksheet.addRow([
        item.userName,
        item.usesCard ? 'SÍ' : 'NO',
        item.agreeOnMinimumWage,
        item.services.join(', '),
        new Date(item.timestamp).toLocaleDateString()
      ]);

      // Conditional styling for "Usa Tarjeta"
      const usesCardCell = row.getCell(2);
      if (item.usesCard) {
        usesCardCell.font = { color: { argb: 'FF059669' }, bold: true }; // Emerald-600
      } else {
        usesCardCell.font = { color: { argb: 'FF94A3B8' } }; // Slate-400
      }

      // Add borders to all cells in the row
      row.eachCell((cell) => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' }
        };
      });
    });

    // 5. Column Widths
    worksheet.getColumn(1).width = 30;
    worksheet.getColumn(2).width = 15;
    worksheet.getColumn(3).width = 20;
    worksheet.getColumn(4).width = 35;
    worksheet.getColumn(5).width = 20;

    // Generate and Save
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Reporte_Censo_Superate_${new Date().toISOString().split('T')[0]}.xlsx`);
    } catch (error) {
      console.error('Error al exportar Excel:', error);
    }
  };

  const toggleService = (service: string) => {
    const current = newResponse.services || [];
    if (current.includes(service)) {
      setNewResponse({ ...newResponse, services: current.filter(s => s !== service) });
    } else {
      setNewResponse({ ...newResponse, services: [...current, service] });
    }
  };

  return (
    <div className="min-h-screen bg-slate-50/50 font-sans text-slate-900">
      {/* Sidebar / Navigation */}
      <div className="fixed left-0 top-0 h-full w-64 bg-white border-r border-slate-200 p-6 hidden lg:block">
        <div className="flex items-center gap-2 mb-8 px-2">
          <div className="bg-primary p-2 rounded-lg">
            <LayoutDashboard className="w-5 h-5 text-white" />
          </div>
          <h1 className="font-bold text-xl tracking-tight">Censo Supérate</h1>
        </div>
        
        <nav className="space-y-1">
          <NavItem 
            active={activeTab === 'dashboard'} 
            onClick={() => setActiveTab('dashboard')}
            icon={<BarChart3 className="w-4 h-4" />}
            label="Dashboard"
          />
          <NavItem 
            active={activeTab === 'data'} 
            onClick={() => setActiveTab('data')}
            icon={<TableIcon className="w-4 h-4" />}
            label="Datos del Censo"
          />
          <NavItem 
            active={activeTab === 'form'} 
            onClick={() => setActiveTab('form')}
            icon={<PlusCircle className="w-4 h-4" />}
            label="Nueva Entrada"
          />
        </nav>

        <div className="absolute bottom-8 left-6 right-6">
          <Card className="bg-slate-900 text-white border-none overflow-hidden">
            <div className="absolute top-0 right-0 w-24 h-24 bg-white/5 rounded-full -mr-12 -mt-12" />
            <CardHeader className="p-4 pb-2">
              <CardTitle className="text-sm font-medium">Estado del Censo</CardTitle>
            </CardHeader>
            <CardContent className="p-4 pt-0">
              <p className="text-2xl font-bold">{stats.total}</p>
              <p className="text-xs text-slate-400">Respuestas totales</p>
            </CardContent>
          </Card>
        </div>
      </div>

      {/* Main Content */}
      <main className="lg:ml-64 p-4 md:p-8 max-w-7xl mx-auto">
        {/* Header Mobile */}
        <div className="lg:hidden flex items-center justify-between mb-8">
          <div className="flex items-center gap-2">
            <div className="bg-primary p-2 rounded-lg">
              <LayoutDashboard className="w-5 h-5 text-white" />
            </div>
            <h1 className="font-bold text-xl">Supérate</h1>
          </div>
          <Tabs value={activeTab} onValueChange={setActiveTab} className="w-auto">
            <TabsList>
              <TabsTrigger value="dashboard"><BarChart3 className="w-4 h-4" /></TabsTrigger>
              <TabsTrigger value="data"><TableIcon className="w-4 h-4" /></TabsTrigger>
              <TabsTrigger value="form"><PlusCircle className="w-4 h-4" /></TabsTrigger>
            </TabsList>
          </Tabs>
        </div>

        <AnimatePresence mode="wait">
          {activeTab === 'dashboard' && (
            <motion.div
              key="dashboard"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -20 }}
              className="space-y-8"
            >
              <div>
                <h2 className="text-3xl font-bold tracking-tight mb-2">Resumen del Censo</h2>
                <p className="text-slate-500">Documentación y análisis sobre el uso de la tarjeta Supérate.</p>
              </div>

              {/* Stats Grid */}
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <StatCard 
                  title="Uso de Tarjeta" 
                  value={`${stats.usersPercent}%`} 
                  description="De los encuestados utiliza la tarjeta"
                  icon={<CreditCard className="w-5 h-5 text-emerald-600" />}
                  trend="+2.4%"
                  color="emerald"
                />
                <StatCard 
                  title="Opinión Salario" 
                  value={`${stats.agreePercent}%`} 
                  description="De acuerdo con desestimar por salario"
                  icon={<Briefcase className="w-5 h-5 text-blue-600" />}
                  trend="-1.2%"
                  color="blue"
                />
                <StatCard 
                  title="Participación" 
                  value={stats.total.toString()} 
                  description="Personas encuestadas hasta ahora"
                  icon={<Users className="w-5 h-5 text-amber-600" />}
                  trend="+5 hoy"
                  color="amber"
                />
              </div>

              {/* Charts Grid */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                <Card className="border-slate-200 shadow-sm">
                  <CardHeader>
                    <CardTitle className="text-lg">Servicios Recibidos</CardTitle>
                    <CardDescription>Distribución de beneficios por categoría</CardDescription>
                  </CardHeader>
                  <CardContent className="h-[300px]">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={chartData}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                        <XAxis dataKey="name" axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 12}} />
                        <YAxis axisLine={false} tickLine={false} tick={{fill: '#64748b', fontSize: 12}} />
                        <Tooltip 
                          contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 12px rgba(0,0,0,0.1)' }}
                          cursor={{ fill: '#f8fafc' }}
                        />
                        <Bar dataKey="count" fill="#0f172a" radius={[4, 4, 0, 0]} barSize={40} />
                      </BarChart>
                    </ResponsiveContainer>
                  </CardContent>
                </Card>

                <Card className="border-slate-200 shadow-sm">
                  <CardHeader>
                    <CardTitle className="text-lg">Opinión sobre Desestimación</CardTitle>
                    <CardDescription>Acuerdo vs Desacuerdo (Salario Mínimo)</CardDescription>
                  </CardHeader>
                  <CardContent className="h-[300px] flex items-center justify-center">
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart>
                        <Pie
                          data={pieData}
                          cx="50%"
                          cy="50%"
                          innerRadius={60}
                          outerRadius={80}
                          paddingAngle={5}
                          dataKey="value"
                        >
                          {pieData.map((_entry, index) => (
                            <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                          ))}
                        </Pie>
                        <Tooltip />
                        <Legend verticalAlign="bottom" height={36}/>
                      </PieChart>
                    </ResponsiveContainer>
                  </CardContent>
                </Card>
              </div>
            </motion.div>
          )}

          {activeTab === 'data' && (
            <motion.div
              key="data"
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
              className="space-y-6"
            >
              <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
                <div>
                  <h2 className="text-3xl font-bold tracking-tight mb-1">Datos del Censo</h2>
                  <p className="text-slate-500">Listado detallado de las respuestas registradas.</p>
                </div>
                <div className="flex items-center gap-2">
                  <Button variant="outline" onClick={exportToExcel} className="gap-2 border-slate-200">
                    <Download className="w-4 h-4" /> Exportar Excel
                  </Button>
                  <Button onClick={() => setActiveTab('form')} className="gap-2">
                    <PlusCircle className="w-4 h-4" /> Nueva Entrada
                  </Button>
                </div>
              </div>

              {!isSupabaseConfigured && (
                <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 flex items-start gap-3 text-amber-800">
                  <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
                  <div>
                    <p className="font-semibold text-sm">Modo Demostración</p>
                    <p className="text-xs opacity-90">Supabase no está configurado. Los datos son locales y se perderán al recargar. Configura las variables de entorno para persistencia real.</p>
                  </div>
                </div>
              )}

              <Card className="border-slate-200 shadow-sm overflow-hidden">
                <Table>
                  <TableHeader className="bg-slate-50">
                    <TableRow>
                      <TableHead className="w-[200px]">Nombre</TableHead>
                      <TableHead>Usa Tarjeta</TableHead>
                      <TableHead>Opinión Salario</TableHead>
                      <TableHead>Servicios</TableHead>
                      <TableHead className="text-right">Fecha</TableHead>
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {data.map((response) => (
                      <TableRow key={response.id} className="hover:bg-slate-50/50 transition-colors">
                        <TableCell className="font-medium">{response.userName}</TableCell>
                        <TableCell>
                          {response.usesCard ? (
                            <span className="inline-flex items-center gap-1 text-emerald-600 bg-emerald-50 px-2 py-0.5 rounded-full text-xs font-medium">
                              <CheckCircle2 className="w-3 h-3" /> Sí
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 text-slate-400 bg-slate-100 px-2 py-0.5 rounded-full text-xs font-medium">
                              <XCircle className="w-3 h-3" /> No
                            </span>
                          )}
                        </TableCell>
                        <TableCell>
                          <span className={cn(
                            "text-xs font-medium px-2 py-0.5 rounded-full",
                            response.agreeOnMinimumWage === 'De acuerdo' 
                              ? "text-blue-600 bg-blue-50" 
                              : "text-amber-600 bg-amber-50"
                          )}>
                            {response.agreeOnMinimumWage}
                          </span>
                        </TableCell>
                        <TableCell>
                          <div className="flex flex-wrap gap-1">
                            {response.services.map(s => (
                              <span key={s} className="text-[10px] bg-slate-100 text-slate-600 px-1.5 py-0.5 rounded">
                                {s}
                              </span>
                            ))}
                          </div>
                        </TableCell>
                        <TableCell className="text-right text-slate-500 text-xs">
                          {new Date(response.timestamp).toLocaleDateString()}
                        </TableCell>
                      </TableRow>
                    ))}
                  </TableBody>
                </Table>
              </Card>
            </motion.div>
          )}

          {activeTab === 'form' && (
            <motion.div
              key="form"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="max-w-2xl mx-auto"
            >
              <Card className="border-slate-200 shadow-lg">
                <CardHeader className="border-b border-slate-100 bg-slate-50/50">
                  <CardTitle className="text-2xl">Nueva Entrada de Censo</CardTitle>
                  <CardDescription>Complete la información para registrar una nueva respuesta.</CardDescription>
                </CardHeader>
                <CardContent className="pt-8">
                  <form onSubmit={handleAddResponse} className="space-y-8">
                    <div className="space-y-2">
                      <Label htmlFor="name">Nombre Completo</Label>
                      <Input 
                        id="name" 
                        placeholder="Ej. Juan Pérez" 
                        value={newResponse.userName}
                        onChange={(e) => setNewResponse({...newResponse, userName: e.target.value})}
                        required
                        className="h-12"
                      />
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                      <div className="space-y-3">
                        <Label>¿Utiliza la tarjeta Supérate?</Label>
                        <Select 
                          value={newResponse.usesCard ? 'yes' : 'no'} 
                          onValueChange={(v) => setNewResponse({...newResponse, usesCard: v === 'yes'})}
                        >
                          <SelectTrigger className="h-12">
                            <SelectValue />
                          </SelectTrigger>
                          <SelectContent>
                            <SelectItem value="yes">Sí, la utilizo</SelectItem>
                            <SelectItem value="no">No la utilizo</SelectItem>
                          </SelectContent>
                        </Select>
                      </div>

                      <div className="space-y-3">
                        <Label>Opinión sobre Salario Mínimo</Label>
                        <Select 
                          value={newResponse.agreeOnMinimumWage} 
                          onValueChange={(v) => setNewResponse({...newResponse, agreeOnMinimumWage: v as any})}
                        >
                          <SelectTrigger className="h-12">
                            <SelectValue />
                          </SelectTrigger>
                          <SelectContent>
                            <SelectItem value="De acuerdo">De acuerdo con desestimar</SelectItem>
                            <SelectItem value="Desacuerdo">En desacuerdo con desestimar</SelectItem>
                          </SelectContent>
                        </Select>
                      </div>
                    </div>

                    <div className="space-y-4">
                      <Label>Servicios que recibe actualmente</Label>
                      <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
                        {SERVICES.map(service => (
                          <button
                            key={service}
                            type="button"
                            onClick={() => toggleService(service)}
                            className={cn(
                              "flex items-center justify-center p-3 rounded-xl border-2 transition-all text-sm font-medium",
                              newResponse.services?.includes(service)
                                ? "border-primary bg-primary/5 text-primary shadow-sm"
                                : "border-slate-100 bg-white text-slate-500 hover:border-slate-200"
                            )}
                          >
                            {service}
                          </button>
                        ))}
                      </div>
                    </div>

                    <div className="pt-4">
                      <Button type="submit" className="w-full h-12 text-lg font-semibold shadow-md">
                        Guardar Respuesta
                      </Button>
                    </div>
                  </form>
                </CardContent>
              </Card>
            </motion.div>
          )}
        </AnimatePresence>
      </main>
    </div>
  );
}

function NavItem({ active, onClick, icon, label }: { active: boolean, onClick: () => void, icon: React.ReactNode, label: string }) {
  return (
    <button
      onClick={onClick}
      className={cn(
        "flex items-center gap-3 w-full px-4 py-3 rounded-xl text-sm font-medium transition-all",
        active 
          ? "bg-slate-900 text-white shadow-lg shadow-slate-200" 
          : "text-slate-500 hover:bg-slate-50 hover:text-slate-900"
      )}
    >
      {icon}
      {label}
    </button>
  );
}

function StatCard({ title, value, description, icon, trend, color }: { 
  title: string, 
  value: string, 
  description: string, 
  icon: React.ReactNode,
  trend: string,
  color: 'emerald' | 'blue' | 'amber'
}) {
  const colorClasses = {
    emerald: "bg-emerald-50 text-emerald-600",
    blue: "bg-blue-50 text-blue-600",
    amber: "bg-amber-50 text-amber-600"
  };

  return (
    <Card className="border-slate-200 shadow-sm hover:shadow-md transition-shadow">
      <CardHeader className="flex flex-row items-center justify-between pb-2 space-y-0">
        <CardTitle className="text-sm font-medium text-slate-500">{title}</CardTitle>
        <div className={cn("p-2 rounded-lg", colorClasses[color])}>
          {icon}
        </div>
      </CardHeader>
      <CardContent>
        <div className="text-3xl font-bold tracking-tight">{value}</div>
        <div className="flex items-center gap-2 mt-1">
          <span className={cn(
            "text-xs font-medium px-1.5 py-0.5 rounded",
            trend.startsWith('+') ? "text-emerald-600 bg-emerald-50" : "text-amber-600 bg-amber-50"
          )}>
            {trend}
          </span>
          <p className="text-xs text-slate-400">{description}</p>
        </div>
      </CardContent>
    </Card>
  );
}
