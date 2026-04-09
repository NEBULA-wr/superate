export interface SurveyResponse {
  id: string;
  usesCard: boolean;
  agreeOnMinimumWage: 'De acuerdo' | 'Desacuerdo';
  services: string[];
  timestamp: string;
  userName: string;
}

export const SERVICES = ['Gas', 'Comida', 'Luz', 'Estudiantil'] as const;
export type Service = typeof SERVICES[number];
