import { makeStyles, Text, tokens } from "@fluentui/react-components";
import { useMicrosoftAuth } from "../hooks/useMicrosoftAuth";
import { useOutlookContext } from "../hooks/useOutlookContext";
import { AppHeader } from "./AppHeader";
import { ConnectionStatusBadge } from "./ConnectionStatusBadge";
import { ErrorState } from "./ErrorState";
import { LoadingState } from "./LoadingState";
import { MicrosoftAuthCard } from "./MicrosoftAuthCard";
import { TestEmailForm } from "./TestEmailForm";
import { UserProfileCard } from "./UserProfileCard";
import { WelcomeSection } from "./WelcomeSection";

const useStyles = makeStyles({
  shell: {
    minHeight: "100vh",
    boxSizing: "border-box",
    display: "flex",
    flexDirection: "column",
    justifyContent: "space-between",
    backgroundColor: tokens.colorNeutralBackground1,
    color: tokens.colorNeutralForeground1,
    padding: tokens.spacingVerticalL,
    rowGap: tokens.spacingVerticalL,
  },
  main: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalM,
    width: "100%",
    maxWidth: "420px",
    marginInline: "auto",
  },
  footer: {
    width: "100%",
    maxWidth: "420px",
    marginInline: "auto",
    paddingTop: tokens.spacingVerticalS,
    textAlign: "center",
  },
  footerText: {
    color: tokens.colorNeutralForeground4,
  },
});

export function App() {
  const styles = useStyles();
  const { state, retry } = useOutlookContext();
  const mailboxEmail = state.status === "connected" ? state.profile.emailAddress : undefined;
  const { authState, isBusy, connect, disconnect, refresh } = useMicrosoftAuth(mailboxEmail);

  return (
    <div className={styles.shell}>
      <main className={styles.main}>
        <AppHeader />
        <ConnectionStatusBadge status={state.status} />

        {state.status === "loading" ? <LoadingState /> : null}

        {state.status === "connected" ? (
          <>
            <WelcomeSection userName={state.profile.displayName} />
            <UserProfileCard profile={state.profile} platform={state.platform} />
          </>
        ) : null}

        {state.status === "standalone" ? (
          <>
            <WelcomeSection />
            <ErrorState
              title="Opened outside Microsoft Outlook"
              message={state.message}
              intent="warning"
              onRetry={retry}
            />
          </>
        ) : null}

        {state.status === "unsupported" ? (
          <>
            <WelcomeSection />
            <ErrorState
              title="Unsupported Office host"
              message={state.message}
              intent="warning"
              onRetry={retry}
            />
          </>
        ) : null}

        {state.status === "error" ? (
          <>
            <WelcomeSection />
            <ErrorState
              title="Unable to connect to Outlook"
              message={state.message}
              intent="error"
              onRetry={retry}
            />
          </>
        ) : null}

        <MicrosoftAuthCard
          authState={authState}
          isBusy={isBusy}
          isOutlookConnected={state.status === "connected"}
          onConnect={() => void connect()}
          onDisconnect={() => void disconnect()}
          onRefresh={() => void refresh()}
        />

        {authState.status === "authenticated" ? (
          <TestEmailForm defaultRecipient={authState.user.email} />
        ) : null}
      </main>

      <footer className={styles.footer}>
        <Text size={100} className={styles.footerText}>
          OutreachFlow &middot; Phase 2
        </Text>
      </footer>
    </div>
  );
}
