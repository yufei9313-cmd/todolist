export type Priority = "P1" | "P2" | "P3";

export interface TodoItem {
  id: string;
  assessmentProject: string;
  priority: Priority;
  weight: number;
  responsibility: string;
  deliveryStandard: string;
  createdAt: string;
  updatedAt: string;
  completedAt?: string | null;
}

export type TodoDraft = Omit<TodoItem, "id" | "createdAt" | "updatedAt" | "completedAt">;

export type SortField = "priority" | "weight";

export type SortDirection = "asc" | "desc";
