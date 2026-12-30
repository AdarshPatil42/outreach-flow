import { makeStyles, shorthands, Text, tokens } from "@fluentui/react-components";
import { SendRegular } from "@fluentui/react-icons";

const useStyles = makeStyles({
  header: {
    display: "flex",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalM,
    paddingBottom: tokens.spacingVerticalM,
    ...shorthands.borderBottom("1px", "solid", tokens.colorNeutralStroke2),
  },
  logoBox: {
    width: "40px",
    height: "40px",
    borderRadius: tokens.borderRadiusMedium,
    backgroundImage: `linear-gradient(135deg, ${tokens.colorBrandBackground}, ${tokens.colorBrandBackgroundPressed})`,
    color: tokens.colorNeutralForegroundOnBrand,
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    flexShrink: 0,
    boxShadow: tokens.shadow4,
  },
  brandText: {
    display: "flex",
    flexDirection: "column",
    rowGap: "2px",
    minWidth: 0,
  },
  title: {
    color: tokens.colorNeutralForeground1,
    lineHeight: tokens.lineHeightBase400,
  },
  tagline: {
    color: tokens.colorNeutralForeground3,
    lineHeight: tokens.lineHeightBase200,
  },
});

export function AppHeader() {
  const styles = useStyles();

  return (
    <header className={styles.header}>
      <div className={styles.logoBox} aria-hidden="true">
        <SendRegular fontSize={20} />
      </div>
      <div className={styles.brandText}>
        <Text as="h1" size={500} weight="semibold" className={styles.title}>
          OutreachFlow
        </Text>
        <Text size={200} className={styles.tagline}>
          Simplify Outreach. Automate Follow-ups.
        </Text>
      </div>
    </header>
  );
}
