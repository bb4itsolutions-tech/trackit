export type Role = 'Admin' | 'Lead' | 'Resource';

export interface Profile {
  id: string;
  name: string;
  role: Role;
  team: string;
  is_active?: boolean;
  tracker_id?: string | null;
  health_project_label?: string | null;
  ppt_display_name?: string | null;
  default_account_id?: string | null;
  default_workstream_id?: string | null;
  default_reviewer?: string | null;
}

export interface Workstream {
  id: string;
  name: string;
  show_in_ppt: boolean;
}

export interface AccountRow {
  id: string;
  name: string;
  project: string;
}

export interface Task {
  id: string;
  owner_id: string;
  reviewer: string | null;
  account_id: string | null;
  workstream_id: string | null;
  deliverable_id: string | null;
  deliverable_title: string;
  deliverable_detail: string | null;
  ppt_title?: string | null;
  show_in_ppt?: boolean;
  task_date: string;
  week_label: string | null;
  hours: number;
  status: 'InProgress' | 'Completed' | 'Blocked';
  percent_complete: number;
  planned_start_date: string | null;
  actual_end_date: string | null;
}

export interface LeaveRow {
  id: string;
  user_id: string;
  leave_date: string;
  hours: number;
  leave_type: string;
  status: 'Requested' | 'Approved';
}

export interface WeeklyManualMetrics {
  id?: string;
  week_label: string;
  overall_status: 'Green' | 'Amber' | 'Red';
  client_deliverables: number;
  client_errors: number;
  internal_errors: number;
  escalations: number;
  client_moms: number;
  client_moms_missed: number;
  onsite_moms: number;
  onsite_moms_missed: number;
  client_meetings: number;
  onsite_offshore_meetings: number;
  offshore_challenges: string;
  additional_comments: string;
  value_adds?: string;
}
