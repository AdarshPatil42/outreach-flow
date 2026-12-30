import { Badge, makeStyles, Text, tokens } from "@fluentui/react-components";
import {
  CheckmarkCircleRegular,
  ClockRegular,
  ErrorCircleRegular,
  WarningRegular,
} from "@fluentui/react-icons";
import type { OutlookConnectionState } from "../types/outlook.types";
import { getConnectionStatusMeta } from "../utils/profileUtils";

const useStyles = makeStyles({
  row: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    columnGap: tokens.spacingHorizontalS,
    flexWrap: "wrap",
    rowGap: tokens.spacingVerticalXS,
  },
  label: {
    color: tokens.colorNeutralForeground2,
  },
});

interface ConnectionStatusBadgeProps {
  readonly status: OutlookConnectionState["status"];
}

export function ConnectionStatusBadge({ status }: ConnectionStatusBadgeProps) {
  const styles = useStyles();
  const meta = getConnectionStatusMeta(status);

  const icon = (() => {
    switch (status) {
      case "connected":
        return <CheckmarkCircleRegular />;
      case "loading":
        return <ClockRegular />;
      case "standalone":
      case "unsupported":
        return <WarningRegular />;
      case "error":
        return <ErrorCircleRegular />;
    }
  })();

  return (
    <div className={styles.row} aria-live="polite">
      <Text size={200} weight="semibold" className={styles.label}>
        Outlook Status
      </Text>
      <Badge appearance="tint" color={meta.color} shape="rounded" icon={icon}>
        {meta.label}
      </Badge>
    </div>
  );
}
