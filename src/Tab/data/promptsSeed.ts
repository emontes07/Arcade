import { PromptRecord } from "../models/prompt";

const now = new Date();

function isoDaysAgo(days: number): string {
  return new Date(now.getTime() - days * 24 * 60 * 60 * 1000).toISOString();
}

export const PROMPTS_SEED: PromptRecord[] = [
  {
    id: "p-1",
    title: "Sales follow-up - concise",
    app: "Outlook",
    team: "Contoso Sales",
    text: "Write a concise follow-up email to Prospect X that references our demo and asks for next steps.",
    author: "A. Rivera",
    createdByUpn: "a.rivera@contoso.com",
    createdByName: "A. Rivera",
    usage: 128,
    votes: 0,
    votersUpn: [],
    votedByUpns: [],
    tags: ["sales", "email", "follow-up"],
    examples: ["Hi {name}, thanks for your time..."],
    createdAt: isoDaysAgo(9),
    updatedAt: isoDaysAgo(2),
  },
  {
    id: "p-2",
    title: "New hire onboarding checklist",
    app: "SharePoint",
    team: "HR Modernization",
    text: "Generate an onboarding checklist for a new software engineer including IT access, trainings, and introductions.",
    author: "HR Team",
    createdByUpn: "hr.team@contoso.com",
    createdByName: "HR Team",
    usage: 86,
    votes: 0,
    votersUpn: [],
    votedByUpns: [],
    tags: ["hr", "onboarding"],
    examples: ["Create accounts: Azure AD, Jira, Confluence..."],
    createdAt: isoDaysAgo(6),
    updatedAt: isoDaysAgo(3),
  },
  {
    id: "p-3",
    title: "VPN troubleshooting steps",
    app: "IT Helpdesk",
    team: "Internal IT",
    text: "List step-by-step troubleshooting actions for users who can't connect to VPN.",
    author: "IT Ops",
    createdByUpn: "it.ops@contoso.com",
    createdByName: "IT Ops",
    usage: 42,
    votes: 0,
    votersUpn: [],
    votedByUpns: [],
    tags: ["it", "vpn", "troubleshoot"],
    createdAt: isoDaysAgo(4),
    updatedAt: isoDaysAgo(4),
  },
];
