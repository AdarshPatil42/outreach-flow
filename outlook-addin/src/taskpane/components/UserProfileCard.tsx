import {
  Avatar,
  Card,
  CardHeader,
  Divider,
  makeStyles,
  Text,
  tokens,
} from "@fluentui/react-components";
import { MailRegular, PersonRegular } from "@fluentui/react-icons";
import type { MailboxUserProfile } from "../types/outlook.types";
import { formatAccountType, getUserInitials } from "../utils/profileUtils";

const useStyles = makeStyles({
  card: {
    width: "100%",
    boxSizing: "border-box",
    boxShadow: tokens.shadow2,
  },
  identity: {
    minWidth: 0,
    overflowWrap: "anywhere",
  },
  details: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalS,
    paddingTop: tokens.spacingVerticalS,
  },
  detailRow: {
    display: "flex",
    alignItems: "flex-start",
    columnGap: tokens.spacingHorizontalS,
    minWidth: 0,
  },
  icon: {
    color: tokens.colorBrandForeground1,
    marginTop: "2px",
    flexShrink: 0,
  },
  detailContent: {
    display: "flex",
    flexDirection: "column",
    minWidth: 0,
    overflowWrap: "anywhere",
  },
  fieldLabel: {
    color: tokens.colorNeutralForeground3,
  },
  metaFooter: {
    display: "flex",
    flexWrap: "wrap",
    columnGap: tokens.spacingHorizontalM,
    rowGap: tokens.spacingVerticalXS,
    paddingTop: tokens.spacingVerticalXS,
  },
  metaText: {
    color: tokens.colorNeutralForeground3,
  },
});

interface UserProfileCardProps {
  readonly profile: MailboxUserProfile;
  readonly platform: string;
}

export function UserProfileCard({ profile, platform }: UserProfileCardProps) {
  const styles = useStyles();
  const initials = getUserInitials(profile.displayName, profile.emailAddress);
  const formattedAccountType = formatAccountType(profile.accountType);

  return (
    <Card className={styles.card} aria-label="Outlook mailbox account">
      <CardHeader
        image={
          <Avatar
            name={profile.displayName}
            initials={initials}
            color="brand"
            size={40}
            aria-hidden="true"
          />
        }
        header={
          <Text weight="semibold" size={300} className={styles.identity}>
            {profile.displayName}
          </Text>
        }
        description={
          <Text size={200} className={styles.fieldLabel}>
            Active Outlook mailbox
          </Text>
        }
      />
      <Divider />
      <div className={styles.details}>
        <div className={styles.detailRow}>
          <PersonRegular className={styles.icon} fontSize={16} aria-hidden="true" />
          <div className={styles.detailContent}>
            <Text size={100} className={styles.fieldLabel}>
              Display name
            </Text>
            <Text size={200} weight="medium">
              {profile.displayName}
            </Text>
          </div>
        </div>
        <div className={styles.detailRow}>
          <MailRegular className={styles.icon} fontSize={16} aria-hidden="true" />
          <div className={styles.detailContent}>
            <Text size={100} className={styles.fieldLabel}>
              Email address
            </Text>
            <Text size={200} weight="medium">
              {profile.emailAddress}
            </Text>
          </div>
        </div>
        <div className={styles.metaFooter}>
          <Text size={100} className={styles.metaText}>
            Client: Outlook ({platform})
          </Text>
          {formattedAccountType ? (
            <Text size={100} className={styles.metaText}>
              Account: {formattedAccountType}
            </Text>
          ) : null}
        </div>
      </div>
    </Card>
  );
}
