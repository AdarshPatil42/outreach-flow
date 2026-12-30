import { Card, makeStyles, Text, tokens } from "@fluentui/react-components";

const useStyles = makeStyles({
  card: {
    width: "100%",
    boxSizing: "border-box",
    backgroundColor: tokens.colorNeutralBackground2,
  },
  body: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalXS,
  },
  heading: {
    color: tokens.colorNeutralForeground1,
  },
  text: {
    color: tokens.colorNeutralForeground2,
    lineHeight: tokens.lineHeightBase300,
  },
  note: {
    color: tokens.colorNeutralForeground3,
    paddingTop: tokens.spacingVerticalXS,
    lineHeight: tokens.lineHeightBase200,
  },
});

interface WelcomeSectionProps {
  readonly userName?: string;
}

export function WelcomeSection({ userName }: WelcomeSectionProps) {
  const styles = useStyles();
  const greeting = userName ? `Welcome, ${userName}` : "Welcome to OutreachFlow";

  return (
    <Card className={styles.card} appearance="subtle">
      <div className={styles.body}>
        <Text as="h2" size={400} weight="semibold" className={styles.heading}>
          {greeting}
        </Text>
        <Text size={200} className={styles.text}>
          OutreachFlow is installed and ready inside Microsoft Outlook. This setup phase verifies
          your add-in connection and active mailbox context before campaign automation features are
          added in later phases.
        </Text>
        <Text size={100} className={styles.note}>
          Phase 1 preview: Mailbox profile details are read directly from Office.js. Microsoft Graph
          authentication and email sending are not enabled yet.
        </Text>
      </div>
    </Card>
  );
}
