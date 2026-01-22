
export enum ActivityStatus {
  PENDING = 'PENDENTE',
  COMPLETED = 'CONCLUÍDO',
  RESCHEDULED = 'REPROGRAMADO'
}

export interface Activity {
  id: string;
  order: string;
  description: string;
  date: string;
  performer: string;
  status: ActivityStatus;
  observations?: string;
}

export interface User {
  name: string;
  email: string;
  isAdmin: boolean;
  isLoggedIn: boolean;
}

export interface StatusCounts {
  pending: number;
  completed: number;
  rescheduled: number;
  total: number;
}
