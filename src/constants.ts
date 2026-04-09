import { SurveyResponse } from './types';

const names = [
  "Juan Pérez", "María García", "José Martínez", "Ana Rodríguez", "Luis Hernández",
  "Isabel López", "Carlos González", "Elena Wilson", "Miguel Sánchez", "Sofía Ramírez",
  "David Torres", "Laura Flores", "Jorge Rivera", "Carmen Gómez", "Pedro Díaz",
  "Rosa Reyes", "Francisco Cruz", "Juana Morales", "Antonio Ortiz", "Marta Gutiérrez",
  "Manuel Bravo", "Lucía Vega", "Raúl Ramos", "Patricia Castillo", "Roberto Peña",
  "Silvia Vargas", "Andrés Mendoza", "Beatriz Salazar", "Fernando Rojas", "Gloria Medina"
];

const getRandomServices = () => {
  const services = ['Gas', 'Comida', 'Luz', 'Estudiantil'];
  const count = Math.floor(Math.random() * 3) + 1;
  const shuffled = [...services].sort(() => 0.5 - Math.random());
  return shuffled.slice(0, count);
};

export const SIMULATED_DATA: SurveyResponse[] = names.map((name, index) => ({
  id: `sim-${index}`,
  userName: name,
  usesCard: Math.random() > 0.3,
  agreeOnMinimumWage: Math.random() > 0.5 ? 'De acuerdo' : 'Desacuerdo',
  services: getRandomServices(),
  timestamp: new Date(Date.now() - Math.random() * 1000000000).toISOString(),
}));
