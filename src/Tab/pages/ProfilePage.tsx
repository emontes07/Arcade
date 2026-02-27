import * as React from "react";
import { Title1, Body1 } from "@fluentui/react-components";

export default function ProfilePage() {
  return (
    <div>
      <Title1 style={{ display: "block", marginBottom: 8 }}>Profile</Title1>
      <Body1 style={{ display: "block" }}>
        Bio, skills, languages (stored in Table Storage).
      </Body1>
    </div>
  );
}
