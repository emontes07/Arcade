import * as React from "react";
import { Body1, Button, Card, Divider, makeStyles, Title2 } from "@fluentui/react-components";
import { getMyUseCases, subscribeUseCases } from "../data/useCasesStore";
import { UseCaseRecord } from "../models/useCase";
import { useCurrentUser } from "../hooks/useCurrentUser";

const useStyles = makeStyles({
  wrap: { display: "flex", flexDirection: "column", gap: "12px" },
  list: { display: "flex", flexDirection: "column", gap: "10px" },
  item: { padding: "12px 14px" },
  meta: { opacity: 0.8, fontSize: "12px" },
  titleRow: { display: "flex", justifyContent: "space-between", gap: "12px" },
});

export default function MyUseCasesPage(props: { onBack: () => void }) {
  const s = useStyles();
  const currentUser = useCurrentUser();
  const [items, setItems] = React.useState<UseCaseRecord[]>(() => getMyUseCases(currentUser.upn));

  React.useEffect(() => {
    setItems(getMyUseCases(currentUser.upn));
    return subscribeUseCases(() => setItems(getMyUseCases(currentUser.upn)));
  }, [currentUser.upn]);

  return (
    <div className={s.wrap}>
      <div className={s.titleRow}>
        <div>
          <Title2>My Use Cases</Title2>
          <Body1>Use cases you’ve submitted.</Body1>
        </div>
        <Button appearance="secondary" onClick={props.onBack}>
          Back
        </Button>
      </div>

      <Divider />

      <div className={s.list}>
        {items.length === 0 ? (
          <Body1>No submissions yet.</Body1>
        ) : (
          items.map((x) => (
            <Card key={x.id} className={s.item}>
              <div style={{ fontWeight: 600 }}>{x.useCaseName}</div>
              <div className={s.meta}>
                {x.function} • {x.category}
                {x.technology ? ` • ${x.technology}` : ""} •{" "}
                {new Date(x.createdAt).toLocaleDateString()}
              </div>
            </Card>
          ))
        )}
      </div>
    </div>
  );
}
