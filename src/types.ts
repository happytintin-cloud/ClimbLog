export interface ClimbingSession {
  id?: number;
  date: string;
  gym: string;
  notes: string;
  bouldering_v0_v1: number;
  bouldering_v2: number;
  bouldering_v3: number;
  bouldering_v4: number;
  lead_5_9: number;
  lead_5_10a: number;
  lead_5_10b: number;
  lead_5_10c: number;
  lead_5_10d: number;
  lead_5_11a: number;
  lead_5_11b: number;
  lead_5_11c: number;
  lead_5_11d: number;
  created_at?: string;
}

export const BOULDERING_GRADES = [
  { key: 'bouldering_v0_v1', label: 'V0-V1' },
  { key: 'bouldering_v2', label: 'V2' },
  { key: 'bouldering_v3', label: 'V3' },
  { key: 'bouldering_v4', label: 'V4' },
] as const;

export const LEAD_GRADES = [
  { key: 'lead_5_9', label: '5.9' },
  { key: 'lead_5_10a', label: '5.10a' },
  { key: 'lead_5_10b', label: '5.10b' },
  { key: 'lead_5_10c', label: '5.10c' },
  { key: 'lead_5_10d', label: '5.10d' },
  { key: 'lead_5_11a', label: '5.11a' },
  { key: 'lead_5_11b', label: '5.11b' },
  { key: 'lead_5_11c', label: '5.11c' },
  { key: 'lead_5_11d', label: '5.11d' },
] as const;
