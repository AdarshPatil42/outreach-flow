import {
  Button,
  makeStyles,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  Text,
  tokens,
} from "@fluentui/react-components";
import { ArrowClockwiseRegular } from "@fluentui/react-icons";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalM,
  },
  messageText: {
    display: "block",
    marginTop: tokens.spacingVerticalXS,
  },
  actions: {
    display: "flex",
    justifyContent: "flex-start",
  },
});

interface ErrorStateProps {
  readonly title: string;
  readonly message: string;
  readonly intent?: "error" | "warning" | "info";
  readonly onRetry?: () => void;
}

export function ErrorState({ title, message, intent = "error", onRetry }: ErrorStateProps) {
  const styles = useStyles();

  return (
    <div className={styles.container}>
      <MessageBar intent={intent} layout="multiline">
        <MessageBarBody>
          <MessageBarTitle>{title}</MessageBarTitle>
          <Text size={200} className={styles.messageText}>
            {message}
          </Text>
        </MessageBarBody>
      </MessageBar>
      {onRetry ? (
        <div className={styles.actions}>
          <Button appearance="secondary" icon={<ArrowClockwiseRegular />} onClick={onRetry}>
            Try again
          </Button>
        </div>
      ) : null}
    </div>
  );
}
