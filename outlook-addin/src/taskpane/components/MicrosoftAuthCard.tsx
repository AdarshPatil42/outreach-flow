import {
  Badge,
  Button,
  Card,
  CardHeader,
  Divider,
  makeStyles,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  Spinner,
  Text,
  tokens,
} from "@fluentui/react-components";
import {
  CheckmarkCircleRegular,
  ErrorCircleRegular,
  PlugConnectedRegular,
  PlugDisconnectedRegular,
  ShieldKeyholeRegular,
  WarningRegular,
} from "@fluentui/react-icons";
import type { MicrosoftAuthState } from "../types/auth.types";

const useStyles = makeStyles({
  card: {
    width: "100%",
    boxSizing: "border-box",
    boxShadow: tokens.shadow2,
  },
  body: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalS,
    paddingTop: tokens.spacingVerticalS,
  },
  statusRow: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    columnGap: tokens.spacingHorizontalS,
    flexWrap: "wrap",
    rowGap: tokens.spacingVerticalXS,
  },
  label: {
    color: tokens.colorNeutralForeground3,
  },
  userDetails: {
    display: "flex",
    flexDirection: "column",
    rowGap: "2px",
    overflowWrap: "anywhere",
  },
  actions: {
    display: "flex",
    columnGap: tokens.spacingHorizontalS,
    flexWrap: "wrap",
    rowGap: tokens.spacingVerticalXS,
    paddingTop: tokens.spacingVerticalXS,
  },
});

interface MicrosoftAuthCardProps {
  readonly authState: MicrosoftAuthState;
  readonly isBusy: boolean;
  readonly isOutlookConnected: boolean;
  readonly onConnect: () => void;
  readonly onDisconnect: () => void;
  readonly onRefresh: () => void;
}

export function MicrosoftAuthCard({
  authState,
  isBusy,
  isOutlookConnected,
  onConnect,
  onDisconnect,
  onRefresh,
}: MicrosoftAuthCardProps) {
  const styles = useStyles();

  const statusBadge = (() => {
    switch (authState.status) {
      case "authenticated":
        return (
          <Badge
            appearance="tint"
            color="success"
            shape="rounded"
            icon={<CheckmarkCircleRegular />}
          >
            Connected
          </Badge>
        );
      case "loading":
        return (
          <Badge appearance="tint" color="informative" shape="rounded">
            Checking...
          </Badge>
        );
      case "error":
        return (
          <Badge appearance="tint" color="danger" shape="rounded" icon={<ErrorCircleRegular />}>
            Error
          </Badge>
        );
      case "unauthenticated":
        return (
          <Badge appearance="tint" color="warning" shape="rounded" icon={<WarningRegular />}>
            Not Connected
          </Badge>
        );
    }
  })();

  return (
    <Card className={styles.card} aria-label="Microsoft Graph authentication">
      <CardHeader
        image={<ShieldKeyholeRegular fontSize={20} />}
        header={
          <Text weight="semibold" size={300}>
            Microsoft Graph Account
          </Text>
        }
        description={
          <Text size={100} className={styles.label}>
            Separate from Office.js mailbox context
          </Text>
        }
      />
      <Divider />
      <div className={styles.body}>
        <div className={styles.statusRow} aria-live="polite">
          <Text size={200} weight="semibold">
            Graph Auth Status
          </Text>
          {statusBadge}
        </div>

        {authState.status === "loading" ? (
          <Spinner size="tiny" label="Checking backend session..." labelPosition="after" />
        ) : null}

        {authState.status === "unauthenticated" ? (
          <>
            {!authState.authConfigured ? (
              <MessageBar intent="warning" layout="multiline">
                <MessageBarBody>
                  <MessageBarTitle>Entra ID setup required</MessageBarTitle>
                  <Text size={200}>
                    Configure MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in backend/.env to
                    enable Microsoft sign-in.
                  </Text>
                </MessageBarBody>
              </MessageBar>
            ) : null}
            {authState.message ? (
              <Text size={200} className={styles.label}>
                {authState.message}
              </Text>
            ) : (
              <Text size={200} className={styles.label}>
                Connect your Microsoft account with delegated Mail.Send permission to send test
                emails from the backend.
              </Text>
            )}
            <div className={styles.actions}>
              <Button
                appearance="primary"
                icon={<PlugConnectedRegular />}
                disabled={isBusy || !isOutlookConnected}
                onClick={onConnect}
              >
                {isBusy ? "Connecting..." : "Connect Microsoft Account"}
              </Button>
              <Button appearance="subtle" disabled={isBusy} onClick={onRefresh}>
                Refresh
              </Button>
            </div>
          </>
        ) : null}

        {authState.status === "authenticated" ? (
          <>
            <div className={styles.userDetails}>
              <Text size={100} className={styles.label}>
                Authenticated account
              </Text>
              <Text size={200} weight="semibold">
                {authState.user.displayName}
              </Text>
              <Text size={200}>{authState.user.email}</Text>
            </div>

            {authState.accountMismatch ? (
              <MessageBar intent="warning" layout="multiline">
                <MessageBarBody>
                  <MessageBarTitle>Account mismatch detected</MessageBarTitle>
                  <Text size={200}>
                    Signed-in Graph account ({authState.user.email}) differs from the active Outlook
                    mailbox ({authState.expectedEmail}). Test emails will be sent from{" "}
                    {authState.user.email}.
                  </Text>
                </MessageBarBody>
              </MessageBar>
            ) : null}

            <div className={styles.actions}>
              <Button
                appearance="secondary"
                icon={<PlugDisconnectedRegular />}
                disabled={isBusy}
                onClick={onDisconnect}
              >
                {isBusy ? "Disconnecting..." : "Disconnect Account"}
              </Button>
            </div>
          </>
        ) : null}

        {authState.status === "error" ? (
          <>
            <MessageBar intent="error" layout="multiline">
              <MessageBarBody>
                <MessageBarTitle>
                  {authState.errorCode === "ADMIN_CONSENT_REQUIRED"
                    ? "Admin approval required"
                    : "Authentication error"}
                </MessageBarTitle>
                <Text size={200}>{authState.message}</Text>
              </MessageBarBody>
            </MessageBar>
            <div className={styles.actions}>
              <Button
                appearance="primary"
                icon={<PlugConnectedRegular />}
                disabled={isBusy || !isOutlookConnected}
                onClick={onConnect}
              >
                Connect Microsoft Account
              </Button>
              <Button appearance="secondary" disabled={isBusy} onClick={onRefresh}>
                Retry Status
              </Button>
            </div>
          </>
        ) : null}
      </div>
    </Card>
  );
}
