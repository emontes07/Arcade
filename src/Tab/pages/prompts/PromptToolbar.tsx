import * as React from "react";
import { Button, Combobox, Dropdown, Input, Option } from "@fluentui/react-components";
import { PromptSort } from "../../models/prompt";

type AppOption = {
  value: string;
  label: string;
};

type OfficialFilter = "all" | "official";

type Props = {
  query: string;
  appFilter: string;
  agentFilter: string;
  teamFilter: string;
  officialFilter: OfficialFilter;
  sortBy: PromptSort;
  apps: AppOption[];
  agents: AppOption[];
  teams: string[];
  onQueryChange: (value: string) => void;
  onAppChange: (value: string) => void;
  onAgentChange: (value: string) => void;
  onTeamChange: (value: string) => void;
  onOfficialFilterChange: (value: OfficialFilter) => void;
  onSortChange: (value: PromptSort) => void;
  onClear: () => void;
  onSubmitOpen: () => void;
};

export default function PromptToolbar(props: Props) {
  const sortLabel =
    props.sortBy === "top" ? "Top" : props.sortBy === "recent" ? "Most recent" : "Most popular";
  const selectedAppLabel =
    props.apps.find((app) => app.value === props.appFilter)?.label ?? "All apps";
  const selectedAgentLabel =
    props.agents.find((agent) => agent.value === props.agentFilter)?.label ?? "All agents";
  const allAgentsValue = props.agents[0]?.value ?? "all";
  const [agentQuery, setAgentQuery] = React.useState(
    props.agentFilter === allAgentsValue ? "" : selectedAgentLabel
  );
  const officialFilterLabel = props.officialFilter === "official" ? "Official only" : "All prompts";

  React.useEffect(() => {
    setAgentQuery(props.agentFilter === allAgentsValue ? "" : selectedAgentLabel);
  }, [props.agentFilter, selectedAgentLabel, allAgentsValue]);

  const filteredAgentOptions = React.useMemo(() => {
    const query = agentQuery.trim().toLowerCase();
    const allOption = props.agents[0];
    const remainder = props.agents.slice(1);

    if (!query) return props.agents;

    const filtered = remainder.filter((agent) => agent.label.toLowerCase().includes(query));
    return allOption ? [allOption, ...filtered] : filtered;
  }, [agentQuery, props.agents]);

  return (
    <section className="prompt-toolbar" aria-label="Prompt filters">
      <Input
        className="prompt-toolbar-search"
        placeholder="Search prompts, tags, app, team, or author"
        value={props.query}
        onChange={(_, data) => props.onQueryChange(data.value)}
      />

      <Dropdown
        className="prompt-toolbar-select"
        selectedOptions={[props.appFilter]}
        value={selectedAppLabel}
        onOptionSelect={(_, data) => props.onAppChange(data.optionValue ?? props.apps[0]?.value ?? "all")}
      >
        {props.apps.map((app) => (
          <Option key={app.value} value={app.value}>
            {app.label}
          </Option>
        ))}
      </Dropdown>

      <Combobox
        className="prompt-toolbar-select"
        freeform={false}
        placeholder="All agents"
        selectedOptions={[props.agentFilter]}
        value={agentQuery}
        onChange={(event) => {
          setAgentQuery((event.target as HTMLInputElement).value);
        }}
        onOptionSelect={(_, data) => {
          const nextValue = data.optionValue ?? allAgentsValue;
          const nextLabel = props.agents.find((agent) => agent.value === nextValue)?.label ?? "All agents";
          props.onAgentChange(nextValue);
          setAgentQuery(nextValue === allAgentsValue ? "" : nextLabel);
        }}
      >
        {filteredAgentOptions.map((agent) => (
          <Option key={agent.value} value={agent.value}>
            {agent.label}
          </Option>
        ))}
      </Combobox>

      <Dropdown
        className="prompt-toolbar-select"
        selectedOptions={[props.teamFilter]}
        value={props.teamFilter}
        onOptionSelect={(_, data) => props.onTeamChange(data.optionValue ?? "All")}
      >
        {props.teams.map((team) => (
          <Option key={team} value={team}>
            {team}
          </Option>
        ))}
      </Dropdown>

      <Dropdown
        className="prompt-toolbar-select"
        selectedOptions={[props.officialFilter]}
        value={officialFilterLabel}
        onOptionSelect={(_, data) =>
          props.onOfficialFilterChange((data.optionValue as OfficialFilter) ?? "all")
        }
      >
        <Option value="all">All prompts</Option>
        <Option value="official">Official only</Option>
      </Dropdown>

      <Dropdown
        className="prompt-toolbar-select"
        selectedOptions={[props.sortBy]}
        value={sortLabel}
        onOptionSelect={(_, data) => props.onSortChange((data.optionValue as PromptSort) ?? "popular")}
      >
        <Option value="popular">Most popular</Option>
        <Option value="recent">Most recent</Option>
        <Option value="top">Top</Option>
      </Dropdown>

      <div className="prompt-toolbar-actions">
        <Button appearance="secondary" onClick={props.onClear}>
          Clear
        </Button>
        <Button appearance="primary" onClick={props.onSubmitOpen}>
          Submit Prompt
        </Button>
      </div>
    </section>
  );
}
