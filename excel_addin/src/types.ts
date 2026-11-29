/** Mirrors one row of the API's run.json records (snake_case, as the Python pipeline writes it). */
export interface RunRecord {
  source_row: number;
  document_number: string;
  customer_name: string | null;
  customer_email: string | null;
  amount: number | null;
  due_date: string | null;
  aging_days: number | null;
  stage: string | null;
  stage_label: string | null;
  response_status?: string | null;
  classification?: string | null;
  confidence?: number | null;
  response_summary?: string | null;
  promised_payment_date?: string | null;
  human_review_needed?: "Yes" | "No" | null;
  review_reason_codes?: string | null;
  review_reason?: string | null;
  final_action: "SENT" | "DRAFTED" | "IGNORED" | "FAILED";
  action_detail?: string | null;
  review_decision?: string | null;
  reviewed_by?: string | null;
}

export type Summary = Record<string, string | number | boolean>;

export interface RunState {
  run_id: string;
  status: "running" | "done" | "failed";
  error?: string;
  summary?: Summary;
  records?: RunRecord[];
}

export interface ReleaseResult {
  applied: { document_number: string; decision: string; final_action: string }[];
  errors: { document_number: string; error: string }[];
  summary: Summary;
}

export type Decision = "APPROVE" | "HOLD";
