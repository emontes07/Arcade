import * as React from "react";
import {
  Button,
  MessageBar,
  MessageBarBody,
  Field,
  Input,
  Textarea,
  Dropdown,
  Option,
  makeStyles,
  Title1,
  Body1,
  Card,
  CardHeader,
  CardFooter,
  Divider,
} from "@fluentui/react-components";
import { addUseCase, updateUseCase } from "../data/useCasesStore";
import {
  UseCaseRecord,
  UseCaseFunction,
  UseCaseCategory,
  Technology,
  TimeSaved,
  Ease,
  BusinessImpact,
} from "../models/useCase";

import { useCurrentUser } from "../hooks/useCurrentUser";

const useStyles = makeStyles({
  wrap: { display: "flex", flexDirection: "column", gap: "16px" },
  formGrid: {
    display: "grid",
    gridTemplateColumns: "1fr 1fr 1fr",
    gap: "12px 16px",
  },
  full: { gridColumn: "1 / -1" },
  row2: { gridColumn: "span 2" },
  actions: { display: "flex", justifyContent: "flex-end", gap: "12px" },
});

const functions: UseCaseFunction[] = [
  "People Leader",
  "Sales",
  "Marketing",
  "Finance",
  "HR",
  "IT",
  "Operations",
  "Customer Service",
  "Other",
];

const categories: UseCaseCategory[] = [
  "Personal Productivity",
  "Customer Experience",
  "Process Automation",
  "Knowledge Management",
  "Communication",
  "Reporting & Analytics",
  "Other",
];

const technologies: Technology[] = [
  "Microsoft 365 Copilot",
  "Copilot in Teams",
  "Copilot in Outlook",
  "Copilot in Word",
  "Copilot in Excel",
  "Copilot in PowerPoint",
  "Copilot Studio",
  "Power Automate",
  "SharePoint",
  "Other",
];

const timeSaved: TimeSaved[] = ["< 1 hour", "1–2 hours", "3–5 hours", "6–10 hours", "10+ hours"];
const ease: Ease[] = ["Easy (no setup)", "Medium (some setup)", "Hard (technical / change mgmt)"];
const impact: BusinessImpact[] = ["Low", "Medium", "High", "Critical"];

function uid() {
  return crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random()}`;
}



type RequiredFieldKey = "fn" | "cat" | "name" | "challenge" | "solution" | "prompt";

type SubmitUseCasePageProps = {
  onBack?: () => void;
  mode?: "create" | "edit";
  initialRecord?: UseCaseRecord | null;
  onSaved?: (record: UseCaseRecord) => void;
};

type ProviderMode = "local" | "sharepoint" | "unknown";
type ApiErrorPayload = { error?: string };

function normalizeProviderMode(value: string | null): ProviderMode {
  const normalized = (value || "").trim().toLowerCase();
  if (normalized === "local" || normalized === "sharepoint") return normalized;
  return "unknown";
}

export default function SubmitUseCasePage(props?: SubmitUseCasePageProps) {
  const s = useStyles();
  // ...
  const currentUser = useCurrentUser();
  const mode = props?.mode ?? "create";
  const isEditMode = mode === "edit";

  // NEW: only show red after interaction or submit attempt
  const [showErrors, setShowErrors] = React.useState(false);
  const [touched, setTouched] = React.useState<Record<RequiredFieldKey, boolean>>({
    fn: false,
    cat: false,
    name: false,
    challenge: false,
    solution: false,
    prompt: false,
  });

  const touch = (k: RequiredFieldKey) => setTouched((p) => ({ ...p, [k]: true }));
  const shouldShow = (k: RequiredFieldKey) => showErrors || touched[k];

  const [fn, setFn] = React.useState<UseCaseFunction | "">("");
  const [cat, setCat] = React.useState<UseCaseCategory | "">("");
  const [name, setName] = React.useState("");

  const [challenge, setChallenge] = React.useState("");
  const [solution, setSolution] = React.useState("");
  const [promptActivity, setPromptActivity] = React.useState("");

  const [tech, setTech] = React.useState<Technology | "">("");
  const [saved, setSaved] = React.useState<TimeSaved | "">("");
  const [easeVal, setEaseVal] = React.useState<Ease | "">("");
  const [impactVal, setImpactVal] = React.useState<BusinessImpact | "">("");

  const [submitted, setSubmitted] = React.useState(false);
  const [submitError, setSubmitError] = React.useState<string | null>(null);
  const [dataProviderMode, setDataProviderMode] = React.useState<ProviderMode>("unknown");

  const errors = {
    fn: !fn ? "Function is required" : "",
    cat: !cat ? "Category is required" : "",
    name: !name.trim() ? "Use Case Name is required" : "",
    challenge: !challenge.trim() ? "Challenge is required" : "",
    solution: !solution.trim() ? "Solution is required" : "",
    prompt: !promptActivity.trim() ? "Prompt / Activity is required" : "",
  };

  const hasErrors = Object.values(errors).some(Boolean);

  const reset = () => {
    setFn("");
    setCat("");
    setName("");
    setChallenge("");
    setSolution("");
    setPromptActivity("");
    setTech("");
    setSaved("");
    setEaseVal("");
    setImpactVal("");
    setSubmitted(false);
    setSubmitError(null);

    // reset validation UX
    setShowErrors(false);
    setTouched({ fn: false, cat: false, name: false, challenge: false, solution: false, prompt: false });
  };

  React.useEffect(() => {
    if (!isEditMode || !props?.initialRecord) return;
    const record = props.initialRecord;
    setFn(record.function);
    setCat(record.category);
    setName(record.useCaseName || "");
    setChallenge(record.challenge || "");
    setSolution(record.solution || "");
    setPromptActivity(record.promptActivity || "");
    setTech(record.technology || "");
    setSaved(record.timeSavedPerWeek || "");
    setEaseVal(record.easeOfImplementation || "");
    setImpactVal(record.businessImpact || "");
    setSubmitted(false);
    setSubmitError(null);
    setShowErrors(false);
    setTouched({ fn: false, cat: false, name: false, challenge: false, solution: false, prompt: false });
  }, [isEditMode, props?.initialRecord]);

  React.useEffect(() => {
    let cancelled = false;

    async function detectProviderMode() {
      try {
        const configResponse = await fetch("/api/config");
        let mode: ProviderMode = "unknown";
        if (configResponse.ok) {
          const payload = (await configResponse.json().catch(() => null)) as { dataProvider?: string } | null;
          mode = normalizeProviderMode(payload?.dataProvider ?? null);
        }

        if (mode === "unknown") {
          const probe = await fetch("/api/usecases");
          mode = normalizeProviderMode(probe.headers.get("x-data-provider"));
        }

        if (!cancelled) {
          setDataProviderMode(mode === "unknown" ? "local" : mode);
        }
      } catch {
        if (!cancelled) {
          setDataProviderMode("local");
        }
      }
    }

    void detectProviderMode();
    return () => {
      cancelled = true;
    };
  }, []);

  async function resolveProviderModeForSubmit(): Promise<ProviderMode> {
    if (dataProviderMode !== "unknown") return dataProviderMode;
    try {
      const probe = await fetch("/api/usecases");
      const mode = normalizeProviderMode(probe.headers.get("x-data-provider"));
      if (mode !== "unknown") {
        setDataProviderMode(mode);
        return mode;
      }
    } catch {
      // Fall through to local default.
    }
    return "local";
  }

  const submit = async () => {
    // turn on validation UI if user tries to submit
    setSubmitError(null);
    setShowErrors(true);
    if (hasErrors) return;

    if (isEditMode && !props?.initialRecord) {
      setSubmitError("Could not find the use case to edit.");
      return;
    }

    const record: UseCaseRecord = {
      id: props?.initialRecord?.id || uid(),
      createdAt: props?.initialRecord?.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      createdByUpn: props?.initialRecord?.createdByUpn || currentUser.upn,
      createdByName: props?.initialRecord?.createdByName || currentUser.name,
      voteCount: props?.initialRecord?.voteCount || 0,
      votersUpn: props?.initialRecord?.votersUpn || [],
      copyCount: props?.initialRecord?.copyCount || 0,
      function: fn as UseCaseFunction,
      category: cat as UseCaseCategory,
      useCaseName: name.trim(),
      challenge: challenge.trim(),
      solution: solution.trim(),
      promptActivity: promptActivity.trim(),
      technology: tech || undefined,
      timeSavedPerWeek: saved || undefined,
      easeOfImplementation: easeVal || undefined,
      businessImpact: impactVal || undefined,
    };
    const effectiveProviderMode = await resolveProviderModeForSubmit();

    if (isEditMode) {
      const currentUpn = (currentUser.upn || "").trim().toLowerCase();
      const ownerUpn = (record.createdByUpn || "").trim().toLowerCase();
      if (!currentUpn || !ownerUpn || currentUpn !== ownerUpn) {
        setSubmitError("Only the submitter can edit this use case.");
        return;
      }

      if (effectiveProviderMode === "sharepoint") {
        const response = await fetch(`/api/usecases/${encodeURIComponent(record.id)}`, {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(record),
        });
        const headerMode = normalizeProviderMode(response.headers.get("x-data-provider"));
        if (headerMode !== "unknown" && headerMode !== effectiveProviderMode) {
          setDataProviderMode(headerMode);
        }
        const payload = (await response.json().catch(() => null)) as UseCaseRecord | ApiErrorPayload | null;
        if (!response.ok || !payload || Array.isArray(payload)) {
          const message = payload && typeof payload === "object" && "error" in payload
            ? payload.error
            : "Could not save changes right now.";
          setSubmitError(message || "Could not save changes right now.");
          return;
        }
        props?.onSaved?.(payload as UseCaseRecord);
        setSubmitted(true);
        return;
      }

      const updated = updateUseCase(record.id, record);
      if (!updated) {
        setSubmitError("Could not save changes right now.");
        return;
      }
      props?.onSaved?.(updated);
      setSubmitted(true);
      return;
    }

    if (effectiveProviderMode === "sharepoint") {
      const response = await fetch("/api/usecases", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(record),
      });
      const headerMode = normalizeProviderMode(response.headers.get("x-data-provider"));
      if (headerMode !== "unknown" && headerMode !== effectiveProviderMode) {
        setDataProviderMode(headerMode);
      }
      const payload = (await response.json().catch(() => null)) as UseCaseRecord | ApiErrorPayload | null;
      if (!response.ok || !payload || Array.isArray(payload)) {
        const message = payload && typeof payload === "object" && "error" in payload
          ? payload.error
          : "Could not submit use case right now.";
        setSubmitError(message || "Could not submit use case right now.");
        return;
      }
      props?.onSaved?.(payload as UseCaseRecord);
      setSubmitted(true);
      return;
    }

    addUseCase(record);
    props?.onSaved?.(record);
    setSubmitted(true);
  };

  return (
    <div className={s.wrap}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 12 }}>
        <div style={{ display: "grid", gap: 6, minWidth: 0 }}>
          <Title1 style={{ margin: 0 }}>
            {isEditMode ? "Edit Use Case" : "Submit Use Case"}
          </Title1>
          <Body1 style={{ margin: 0 }}>
            {isEditMode
              ? "Update your submitted use case."
              : "Submit your Copilot use case so others can learn from your experience and avoid duplicates."}
          </Body1>
        </div>
        {props?.onBack && (
          <Button appearance="secondary" onClick={props.onBack} style={{ minWidth: 100 }}>
            Back
          </Button>
        )}
      </div>

      <Card>
        <CardHeader />
        <Divider />

        <div style={{ padding: 16 }}>
          <div className={s.formGrid}>
            <Field
              label="Function"
              required
              validationMessage={shouldShow("fn") ? errors.fn : ""}
            >
              <Dropdown
                placeholder="Select function"
                selectedOptions={fn ? [fn] : []}
                value={fn || undefined}
                onOptionSelect={(_, d) => {
                  setFn((d.optionValue ?? "") as any);
                  touch("fn");
                }}
                onBlur={() => touch("fn")}
              >
                {functions.map((x) => (
                  <Option key={x} value={x}>
                    {x}
                  </Option>
                ))}
              </Dropdown>
            </Field>

            <Field
              label="Category"
              required
              validationMessage={shouldShow("cat") ? errors.cat : ""}
            >
              <Dropdown
                placeholder="Select category"
                selectedOptions={cat ? [cat] : []}
                value={cat || undefined}
                onOptionSelect={(_, d) => {
                  setCat((d.optionValue ?? "") as any);
                  touch("cat");
                }}
                onBlur={() => touch("cat")}
              >
                {categories.map((x) => (
                  <Option key={x} value={x}>
                    {x}
                  </Option>
                ))}
              </Dropdown>
            </Field>

            <Field
              label="Use Case Name"
              required
              validationMessage={shouldShow("name") ? errors.name : ""}
            >
              <Input
                value={name}
                onChange={(_, d) => {
                  setName(d.value);
                  touch("name");
                }}
                onBlur={() => touch("name")}
              />
            </Field>

            <Field
              className={s.full}
              label="Challenge"
              required
              validationMessage={shouldShow("challenge") ? errors.challenge : ""}
            >
              <Textarea
                value={challenge}
                onChange={(_, d) => {
                  setChallenge(d.value);
                  touch("challenge");
                }}
                onBlur={() => touch("challenge")}
                rows={3}
              />
            </Field>

            <Field
              className={s.full}
              label="Solution"
              required
              validationMessage={shouldShow("solution") ? errors.solution : ""}
            >
              <Textarea
                value={solution}
                onChange={(_, d) => {
                  setSolution(d.value);
                  touch("solution");
                }}
                onBlur={() => touch("solution")}
                rows={3}
              />
            </Field>

            <Field
              className={s.full}
              label="Prompt / Activity"
              required
              validationMessage={shouldShow("prompt") ? errors.prompt : ""}
            >
              <Textarea
                value={promptActivity}
                onChange={(_, d) => {
                  setPromptActivity(d.value);
                  touch("prompt");
                }}
                onBlur={() => touch("prompt")}
                rows={4}
              />
            </Field>

            <Field label="Technology">
              <Dropdown
                placeholder="Select tool"
                selectedOptions={tech ? [tech] : []}
                value={tech || undefined}
                onOptionSelect={(_, d) => setTech((d.optionValue ?? "") as any)}
              >
                {technologies.map((x) => (
                  <Option key={x} value={x}>
                    {x}
                  </Option>
                ))}
              </Dropdown>
            </Field>

            <Field label="Time Saved Per Week">
              <Dropdown
                placeholder="Select"
                selectedOptions={saved ? [saved] : []}
                value={saved || undefined}
                onOptionSelect={(_, d) => setSaved((d.optionValue ?? "") as any)}
              >
                {timeSaved.map((x) => (
                  <Option key={x} value={x}>
                    {x}
                  </Option>
                ))}
              </Dropdown>
            </Field>

            <Field label="Ease of Implementation">
              <Dropdown
                placeholder="Select"
                selectedOptions={easeVal ? [easeVal] : []}
                value={easeVal || undefined}
                onOptionSelect={(_, d) => setEaseVal((d.optionValue ?? "") as any)}
              >
                {ease.map((x) => (
                  <Option key={x} value={x}>
                    {x}
                  </Option>
                ))}
              </Dropdown>
            </Field>

            <Field label="Business Impact">
              <Dropdown
                placeholder="Select"
                selectedOptions={impactVal ? [impactVal] : []}
                value={impactVal || undefined}
                onOptionSelect={(_, d) => setImpactVal((d.optionValue ?? "") as any)}
              >
                {impact.map((x) => (
                  <Option key={x} value={x}>
                    {x}
                  </Option>
                ))}
              </Dropdown>
            </Field>
          </div>

          {submitError && (
            <div style={{ marginTop: 12 }}>
              <MessageBar intent="error">
                <MessageBarBody>{submitError}</MessageBarBody>
              </MessageBar>
            </div>
          )}
          {submitted && (
            <div style={{ marginTop: 12 }}>
              <Body1>
                {isEditMode
                  ? "✅ Saved changes."
                  : "✅ Submitted! Check “View All Use Cases” to see it listed."}
              </Body1>
            </div>
          )}
        </div>

        <CardFooter>
          <div className={s.actions} style={{ width: "100%" }}>
            <Button appearance="secondary" onClick={reset}>
              Reset
            </Button>

            {/* Option A: keep disabled until valid (your current behavior) */}
            <Button appearance="primary" onClick={() => void submit()} disabled={hasErrors}>
              {isEditMode ? "Save" : "Submit"}
            </Button>

            {/* Option B: let user click Submit and then show errors (swap with above if preferred)
            <Button appearance="primary" onClick={submit}>
              Submit
            </Button>
            */}
          </div>
        </CardFooter>
      </Card>
    </div>
  );
}
