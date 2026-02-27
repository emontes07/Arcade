import * as React from "react";
import { Title1, Body1, Subtitle1, Button, makeStyles } from "@fluentui/react-components";

const useStyles = makeStyles({
  header: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
    gap: "12px",
    marginBottom: "12px",
  },
});

export default function HomePage(props: {
  themeMode: "light" | "dark";
  onToggleTheme: () => void;
}) {
  const styles = useStyles();

  return (
    <div>
      <div className={styles.header}>
        <div>
          <Title1 style={{ display: "block" }}>Home</Title1>
          <Body1 style={{ display: "block" }}>
            Welcome to Adoption Arcade. Use the left navigation to explore agents,
            prompts, submit use cases, and manage your profile.
          </Body1>
        </div>
        <Button appearance="secondary" onClick={props.onToggleTheme}>
          Switch to {props.themeMode === "light" ? "Dark" : "Light"} Mode
        </Button>
      </div>

      <div style={{ marginTop: 16 }}>
        <Subtitle1 style={{ display: "block" }}>What’s next</Subtitle1>
        <Body1 style={{ display: "block" }}>
          Next we’ll hook up Azure Table Storage and start saving Profiles,
          Agents, Prompts, and Use Cases.
        </Body1>
      </div>
    </div>
  );
}
