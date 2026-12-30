import { makeStyles, Spinner, tokens } from "@fluentui/react-components";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    paddingBlock: tokens.spacingVerticalXXL,
    rowGap: tokens.spacingVerticalM,
    textAlign: "center",
  },
});

interface LoadingStateProps {
  readonly label?: string;
}

export function LoadingState({ label = "Connecting to Microsoft Outlook..." }: LoadingStateProps) {
  const styles = useStyles();

  return (
    <div className={styles.container} role="status" aria-live="polite">
      <Spinner size="medium" label={label} labelPosition="below" />
    </div>
  );
}
