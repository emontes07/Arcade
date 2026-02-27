import * as React from "react";
import * as microsoftTeams from "@microsoft/teams-js";

export type CurrentUser = {
  upn: string;
  name: string;
};

export function useCurrentUser() {
  const [user, setUser] = React.useState<CurrentUser>({
    upn: "unknown@unknown",
    name: "Unknown",
  });

  React.useEffect(() => {
    const init = async () => {
      try {
        // Teams JS v2
        await microsoftTeams.app.initialize();
        const ctx = await microsoftTeams.app.getContext();

        // In many tenants this is populated; sometimes it's empty depending on config.
        const upn =
          (ctx.user as any)?.userPrincipalName ||
          (ctx.user as any)?.upn ||
          (ctx.user as any)?.loginHint ||
          "unknown@unknown";

        const name =
          (ctx.user as any)?.displayName ||
          (ctx.user as any)?.name ||
          "Unknown";

        setUser({ upn, name });
      } catch {
        // If running outside Teams, keep defaults
      }
    };

    init();
  }, []);

  return user;
}
