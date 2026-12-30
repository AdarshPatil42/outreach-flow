import {
  Button,
  Card,
  CardHeader,
  Divider,
  Field,
  Input,
  makeStyles,
  MessageBar,
  MessageBarBody,
  MessageBarTitle,
  Radio,
  RadioGroup,
  Spinner,
  Text,
  Textarea,
  tokens,
} from "@fluentui/react-components";
import { MailArrowUpRegular, SendRegular } from "@fluentui/react-icons";
import { useState, type FormEvent } from "react";
import { ApiRequestError, sendTestEmail } from "../services/apiService";
import type { EmailContentType, SendTestEmailResult } from "../types/auth.types";

const useStyles = makeStyles({
  card: {
    width: "100%",
    boxSizing: "border-box",
    boxShadow: tokens.shadow2,
  },
  form: {
    display: "flex",
    flexDirection: "column",
    rowGap: tokens.spacingVerticalS,
    paddingTop: tokens.spacingVerticalS,
  },
  label: {
    color: tokens.colorNeutralForeground3,
  },
  actions: {
    display: "flex",
    alignItems: "center",
    columnGap: tokens.spacingHorizontalS,
    paddingTop: tokens.spacingVerticalXS,
  },
});

interface TestEmailFormProps {
  readonly defaultRecipient?: string;
}

export function TestEmailForm({ defaultRecipient = "" }: TestEmailFormProps) {
  const styles = useStyles();
  const [to, setTo] = useState(defaultRecipient);
  const [subject, setSubject] = useState("OutreachFlow Phase 2 Test Email");
  const [body, setBody] = useState(
    "Hello,\n\nThis test email was sent directly from the OutreachFlow NestJS backend using Microsoft Graph API (/me/sendMail).\n\nRegards,\nOutreachFlow"
  );
  const [contentType, setContentType] = useState<EmailContentType>("text");
  const [isSending, setIsSending] = useState(false);
  const [result, setResult] = useState<SendTestEmailResult | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const handleSubmit = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    setResult(null);
    setErrorMessage(null);

    if (!to.trim() || !subject.trim() || !body.trim()) {
      setErrorMessage("Please fill in recipient, subject, and email body.");
      return;
    }

    setIsSending(true);
    try {
      const response = await sendTestEmail({
        to: to.trim(),
        subject: subject.trim(),
        body,
        contentType,
      });
      setResult(response);
    } catch (error) {
      if (error instanceof ApiRequestError) {
        setErrorMessage(error.message);
      } else {
        setErrorMessage("Failed to send the test email. Please try again.");
      }
    } finally {
      setIsSending(false);
    }
  };

  return (
    <Card className={styles.card} aria-label="Send test email">
      <CardHeader
        image={<MailArrowUpRegular fontSize={20} />}
        header={
          <Text weight="semibold" size={300}>
            Send Test Email
          </Text>
        }
        description={
          <Text size={100} className={styles.label}>
            Sent directly via Microsoft Graph POST /me/sendMail
          </Text>
        }
      />
      <Divider />
      <form className={styles.form} onSubmit={(e) => void handleSubmit(e)}>
        <Field label="Recipient email" required>
          <Input
            type="email"
            value={to}
            onChange={(_e, data) => setTo(data.value)}
            placeholder="recipient@example.com"
            disabled={isSending}
          />
        </Field>
        <Field label="Subject" required>
          <Input
            value={subject}
            onChange={(_e, data) => setSubject(data.value)}
            placeholder="Enter subject"
            disabled={isSending}
          />
        </Field>
        <Field label="Format">
          <RadioGroup
            layout="horizontal"
            value={contentType}
            onChange={(_e, data) => setContentType(data.value as EmailContentType)}
          >
            <Radio value="text" label="Plain text" disabled={isSending} />
            <Radio value="html" label="HTML" disabled={isSending} />
          </RadioGroup>
        </Field>
        <Field label="Email body" required>
          <Textarea
            value={body}
            onChange={(_e, data) => setBody(data.value)}
            rows={5}
            resize="vertical"
            disabled={isSending}
          />
        </Field>

        <div className={styles.actions}>
          <Button type="submit" appearance="primary" icon={<SendRegular />} disabled={isSending}>
            {isSending ? "Sending..." : "Send Test Email"}
          </Button>
          {isSending ? <Spinner size="tiny" label="Submitting..." /> : null}
        </div>

        {result ? (
          <MessageBar intent="success" layout="multiline">
            <MessageBarBody>
              <MessageBarTitle>
                Accepted by Microsoft Graph (HTTP {result.statusCode})
              </MessageBarTitle>
              <Text size={200}>{result.message}</Text>
            </MessageBarBody>
          </MessageBar>
        ) : null}

        {errorMessage ? (
          <MessageBar intent="error" layout="multiline">
            <MessageBarBody>
              <MessageBarTitle>Send failed</MessageBarTitle>
              <Text size={200}>{errorMessage}</Text>
            </MessageBarBody>
          </MessageBar>
        ) : null}
      </form>
    </Card>
  );
}
