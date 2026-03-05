export type UseCaseFunction =
  | "People Leader"
  | "Sales"
  | "Marketing"
  | "Finance"
  | "HR"
  | "IT"
  | "Operations"
  | "Customer Service"
  | "Other";

export type UseCaseCategory =
  | "Personal Productivity"
  | "Customer Experience"
  | "Process Automation"
  | "Knowledge Management"
  | "Communication"
  | "Reporting & Analytics"
  | "Other";

export type Technology =
  | "Microsoft 365 Copilot"
  | "Copilot in Teams"
  | "Copilot in Outlook"
  | "Copilot in Word"
  | "Copilot in Excel"
  | "Copilot in PowerPoint"
  | "Copilot Studio"
  | "Power Automate"
  | "SharePoint"
  | "Other";

export type TimeSaved =
  | "< 1 hour"
  | "1–2 hours"
  | "3–5 hours"
  | "6–10 hours"
  | "10+ hours";

export type Ease =
  | "Easy (no setup)"
  | "Medium (some setup)"
  | "Hard (technical / change mgmt)";

export type BusinessImpact =
  | "Low"
  | "Medium"
  | "High"
  | "Critical";

export type UseCaseRecord = {
  id: string;
  createdAt: string; // ISO
  updatedAt?: string; // ISO
  createdByUpn: string; // for now we can store a string
  createdByName: string;
  voteCount: number;
  votersUpn: string[];
  copyCount?: number;

  function: UseCaseFunction;
  category: UseCaseCategory;
  useCaseName: string;

  challenge: string;
  solution: string;
  promptActivity: string;

  technology?: Technology;
  timeSavedPerWeek?: TimeSaved;
  easeOfImplementation?: Ease;
  businessImpact?: BusinessImpact;

  // for “append-only” updates later
  notes?: Array<{ at: string; by: string; text: string }>;
};

export type UseCaseCommentRecord = {
  id: string;
  useCaseId: string;
  commentText: string;
  createdByUpn: string;
  createdByName: string;
  createdAt: string;
};
