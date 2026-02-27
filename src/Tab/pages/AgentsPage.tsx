import * as React from "react";
import { Title1, Body1 } from "@fluentui/react-components";

type Agent = {
  id: string;
  name: string;
  short: string;
  screenshots: string[];
  prompts: string[];
  author: string;
  requirements: string[];
  tags: string[];
  deepLink?: string;
};

const SAMPLE_AGENTS: Agent[] = [
  {
    id: "agent-1",
    name: "Sales Assistant",
    short: "Helps sales teams draft emails, summarize calls, and fetch account context.",
    screenshots: [
      "https://images.pexels.com/photos/5872359/pexels-photo-5872359.jpeg?_gl=1*aimfwv*_ga*MTA4NDQ1MjAwOS4xNzcxOTA1NDQz*_ga_8JE65Q40S6*czE3NzE5MDU0NDIkbzEkZzEkdDE3NzE5MDU0NjYkajM2JGwwJGgw",
      "https://images.pexels.com/photos/5632386/pexels-photo-5632386.jpeg?_gl=1*1ju1rxq*_ga*MTA4NDQ1MjAwOS4xNzcxOTA1NDQz*_ga_8JE65Q40S6*czE3NzE5MDU0NDIkbzEkZzEkdDE3NzE5MDU3MDkkajUwJGwwJGgw"
    ],
    prompts: [
      "Draft a follow-up email for Prospect A after our call.",
      "Summarize the last 3 interactions with Account X."
    ],
    author: "Contoso AI Team",
    requirements: ["SharePoint: /sites/Sales", "Graph permissions: Mail.ReadWrite"],
    tags: ["Sales", "Email", "CRM"],
    deepLink: "https://teams.microsoft.com/l/app/00000000-0000-0000-0000-000000000001?agent=agent-1"
  },
  {
    id: "agent-2",
    name: "HR Onboarding Helper",
    short: "Guides new hires through paperwork and schedules orientation tasks.",
    screenshots: ["https://plus.unsplash.com/premium_photo-1661963259030-00c80bed02da?q=80&w=3270&auto=format&fit=crop&ixlib=rb-4.1.0&ixid=M3wxMjA3fDB8MHxwaG90by1wYWdlfHx8fGVufDB8fHx8fA%3D%3D"],
    prompts: [
      "Create an onboarding checklist for a Product Manager.",
      "List required forms for new contractors."
    ],
    author: "HR Modernization",
    requirements: ["SharePoint: /sites/HR", "Forms access"],
    tags: ["HR", "Onboarding"],
    deepLink: "https://teams.microsoft.com/l/app/00000000-0000-0000-0000-000000000002?agent=agent-2"
  },
  {
    id: "agent-3",
    name: "IT Support Chatbot",
    short: "Troubleshoots common employee issues and creates tickets when needed.",
    screenshots: ["https://plus.unsplash.com/premium_photo-1661572867239-41b14b2ece0d?q=80&w=3132&auto=format&fit=crop&ixlib=rb-4.1.0&ixid=M3wxMjA3fDB8MHxwaG90by1wYWdlfHx8fGVufDB8fHx8fA%3D%3D"],
    prompts: ["Help me troubleshoot VPN connection issues.", "Open a ticket for a laptop repair."],
    author: "Internal IT",
    requirements: ["ServiceNow integration", "VPN logs access"],
    tags: ["IT", "Support", "Tickets"],
    deepLink: "https://teams.microsoft.com/l/app/00000000-0000-0000-0000-000000000003?agent=agent-3"
  }
];

function AgentCard({ agent, onOpen }: { agent: Agent; onOpen: (a: Agent, focus?: 'details'|'runner') => void }) {
  const [hoverThumb, setHoverThumb] = React.useState(0);

  function copyPrompt(p: string, show: (m: string) => void) {
    try {
      if (navigator.clipboard) navigator.clipboard.writeText(p);
      show('Copied prompt to clipboard');
    } catch (e) {
      show('Could not copy prompt');
    }
  }

  return (
    <article className="agent-card" aria-labelledby={agent.id}>
      <div className="agent-header">
        <img className="agent-avatar" src={agent.screenshots[0]} alt="screenshot" />
        <div style={{ flex: 1 }}>
          <h3 id={agent.id} className="agent-title">{agent.name}</h3>
          <p className="agent-sub">{agent.short}</p>
          <div className="agent-meta small">
            <span className="small">By {agent.author}</span>
            <div style={{ flex: 1 }}></div>
          </div>
          <div className="agent-tags" style={{ marginTop: 8 }}>
            {agent.tags.map(t => <span key={t} className="agent-tag">{t}</span>)}
          </div>
        </div>
      </div>

      <div className="agent-screenshots">
        {agent.screenshots.map((s, i) => (
          <img key={i} src={s} alt={`${agent.name} screenshot ${i+1}`} />
        ))}
      </div>

      <div className="agent-actions">
        <button className="btn" onClick={() => onOpen(agent, 'details')}>View details</button>
        <button className="btn btn-ghost" onClick={() => window.open(agent.deepLink || '#', '_blank')}>Open in App</button>
      </div>
    </article>
  );
}

export default function AgentsPage() {
  const [query, setQuery] = React.useState('');
  const [modalAgent, setModalAgent] = React.useState<Agent | null>(null);
  const [thumbIndex, setThumbIndex] = React.useState(0);
  const [runnerText, setRunnerText] = React.useState('');
  const [runnerResult, setRunnerResult] = React.useState<string | null>(null);
  const [toast, setToast] = React.useState<string | null>(null);

  React.useEffect(() => {
    if (!toast) return;
    const id = setTimeout(() => setToast(null), 2600);
    return () => clearTimeout(id);
  }, [toast]);

  React.useEffect(() => {
    function onKey(e: KeyboardEvent) { if (e.key === 'Escape') setModalAgent(null); }
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);
  const agents = React.useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return SAMPLE_AGENTS;
    return SAMPLE_AGENTS.filter(a => (
      a.name.toLowerCase().includes(q) || a.short.toLowerCase().includes(q) || a.tags.join(' ').toLowerCase().includes(q)
    ));
  }, [query]);

  function openModal(a: Agent, focus: 'details'|'runner' = 'details') {
    setModalAgent(a);
    setThumbIndex(0);
    setRunnerText(a.prompts[0] || '');
    setRunnerResult(null);
  }

  function showToast(msg: string) { setToast(msg); }

  return (
    <div>
      <div style={{ marginBottom: 12 }}>
        <Title1 style={{ display: 'block', marginBottom: 6 }}>Agent Catalog</Title1>
        <Body1 style={{ display: 'block', marginBottom: 12 }}>Explore curated agents across your tenant. Click any card to view details and sample prompts.</Body1>

        <div className="agent-toolbar">
          <input className="agent-search" placeholder="Search agents, tags or descriptions" value={query} onChange={e => setQuery(e.target.value)} />
          <div style={{ display:'flex', gap:8 }}>
            <button className="btn btn-ghost" onClick={() => setQuery('')}>Clear</button>
            <button className="btn" onClick={() => showToast('Advanced filters are not yet implemented in this sample.')}>Advanced filters</button>
          </div>
        </div>
      </div>

      <div className="agent-grid">
        {agents.map(a => <AgentCard key={a.id} agent={a} onOpen={openModal} />)}
      </div>

      {modalAgent && (
        <div className="modal-backdrop" role="dialog" aria-modal aria-label={`Details for ${modalAgent.name}`} onClick={(e) => { if (e.target === e.currentTarget) setModalAgent(null); }}>
          <div className="modal">
            <div style={{ position: 'absolute', right: 6, top: 6 }}>
              <button className="modal-close" onClick={() => setModalAgent(null)}>✕</button>
            </div>
            <div className="modal-left">
              <img className="modal-screenshot" src={modalAgent.screenshots[thumbIndex] || modalAgent.screenshots[0]} alt={`${modalAgent.name} screenshot`} />
              <div className="modal-thumbs">
                {modalAgent.screenshots.map((s, i) => (
                  <img key={i} src={s} className={`modal-thumb ${i === thumbIndex ? 'active' : ''}`} onClick={() => setThumbIndex(i)} alt={`thumb ${i+1}`} />
                ))}
              </div>

              <div style={{ marginTop: 6 }}>
                <div className="small">Description</div>
                <div style={{ marginTop: 6 }}>{modalAgent.short}</div>
                <div className="small" style={{ marginTop: 10 }}>Requirements</div>
                <ul>
                  {modalAgent.requirements.map(r => <li key={r} className="small">{r}</li>)}
                </ul>
              </div>
            </div>

            <div className="modal-right">
              <h2 style={{ marginTop: 0 }}>{modalAgent.name}</h2>
              <div className="small">By {modalAgent.author}</div>
              <div style={{ marginTop: 12 }}>
                {modalAgent.tags.map(t => <span key={t} className="agent-tag" style={{ marginRight: 6 }}>{t}</span>)}
              </div>

              <div className="runner">
                <div className="small">Prompt runner</div>
                <textarea value={runnerText} onChange={e => setRunnerText(e.target.value)} />
                <div style={{ display: 'flex', gap: 8 }}>
                  <button className="btn" onClick={() => { setRunnerResult('Simulated response for: ' + runnerText); showToast('Ran sample (simulated)'); }}>Run</button>
                  <button className="btn btn-ghost" onClick={() => { if (navigator.clipboard) navigator.clipboard.writeText(runnerText); showToast('Copied prompt to clipboard'); }}>Copy prompt</button>
                  <button className="btn btn-ghost" onClick={() => window.open(modalAgent.deepLink || '#', '_blank')}>Open in App</button>
                </div>
                <div className="runner-result" aria-live="polite">{runnerResult || 'Run a prompt to see a simulated response.'}</div>
              </div>

              <div style={{ marginTop: 16 }}>
                <div className="small">Sample prompts</div>
                <div className="prompt-list">
                  {modalAgent.prompts.map((p, idx) => (
                    <div className="prompt-item" key={idx}>
                      <div style={{ flex: 1 }}>{p}</div>
                      <div style={{ display: 'flex', gap: 8 }}>
                        <button className="btn btn-ghost" onClick={() => { setRunnerText(p); showToast('Loaded prompt in runner'); }}>Load</button>
                        <button className="btn btn-ghost" onClick={() => { if (navigator.clipboard) navigator.clipboard.writeText(p); showToast('Copied prompt to clipboard'); }}>Copy</button>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {toast && (
        <div className="toast-container">
          <div className="toast">{toast}</div>
        </div>
      )}
    </div>
  );
}
