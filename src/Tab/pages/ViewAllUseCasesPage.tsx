import * as React from "react";
import {
  Body1,
  Button,
  Card,
  Divider,
  Field,
  Input,
  makeStyles,
  Title2,
} from "@fluentui/react-components";
import { getAllUseCases, subscribeUseCases } from "../data/useCasesStore";
import { UseCaseRecord } from "../models/useCase";

const useStyles = makeStyles({
  wrap: { display: "flex", flexDirection: "column", gap: "12px" },
  toolbar: { display: "flex", gap: "12px", alignItems: "end", flexWrap: "wrap" },
  list: { display: "flex", flexDirection: "column", gap: "10px" },
  item: { padding: "12px 14px" },
  meta: { opacity: 0.8, fontSize: "12px" },
  titleRow: { display: "flex", justifyContent: "space-between", gap: "12px" },
});

export default function ViewAllUseCasesPage(props: { onBack: () => void }) {
  const s = useStyles();
  const [q, setQ] = React.useState("");
  const [items, setItems] = React.useState<UseCaseRecord[]>(() => getAllUseCases());

  React.useEffect(() => subscribeUseCases(() => setItems(getAllUseCases())), []);

  const filtered = React.useMemo(() => {
    const query = q.trim().toLowerCase();
    if (!query) return items;
    return items.filter((x) =>
      [
        x.useCaseName,
        x.function,
        x.category,
        x.technology,
        x.challenge,
        x.solution,
        x.promptActivity,
        x.createdByName,
      ]
        .filter(Boolean)
        .join(" ")
        .toLowerCase()
        .includes(query)
    );
  }, [items, q]);

  return (
    <div className={s.wrap}>
      <div className={s.titleRow}>
        <div>
          <Title2>View All Use Cases</Title2>
          <Body1>Browse submissions across the organization.</Body1>
        </div>
        <Button appearance="secondary" onClick={props.onBack}>
          Back
        </Button>
      </div>

      <div className={s.toolbar}>
        <Field label="Search">
          <Input
            value={q}
            onChange={(_, d) => setQ(d.value)}
            placeholder="Search name, function, category, tech, text…"
          />
        </Field>
      </div>

      <Divider />

      <div className={s.list}>
        {filtered.length === 0 ? (
          <Body1>No results yet.</Body1>
        ) : (
          filtered.map((x) => (
            <Card key={x.id} className={s.item}>
              <div style={{ fontWeight: 600 }}>{x.useCaseName}</div>
              <div className={s.meta}>
                {x.function} • {x.category}
                {x.technology ? ` • ${x.technology}` : ""} •{" "}
                {new Date(x.createdAt).toLocaleDateString()} • {x.createdByName}
              </div>
              <Divider style={{ margin: "10px 0" }} />
              <div style={{ display: "grid", gap: 8 }}>
                <div>
                  <b>Challenge:</b> {x.challenge}
                </div>
                <div>
                  <b>Solution:</b> {x.solution}
                </div>
                <div>
                  <b>Prompt / Activity:</b> {x.promptActivity}
                </div>
              </div>
            </Card>
          ))
        )}
      </div>
    </div>
  );
}
