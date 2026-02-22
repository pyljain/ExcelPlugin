import * as React from "react";
import { Text, makeStyles, tokens, Button } from "@fluentui/react-components";
import { ChevronDown20Regular, ChevronUp20Regular } from "@fluentui/react-icons";
import { FileAttachment } from "../../types/anthropic";
import { AttachmentChip } from "./AttachmentChip";

interface ChatMessageProps {
  role: "user" | "assistant" | "tool";
  content: string;
  timestamp: Date;
  toolName?: string;
  toolInput?: any;
  toolResult?: any;
  attachments?: FileAttachment[];
}

const useStyles = makeStyles({
  messageContainer: {
    display: "flex",
    flexDirection: "column",
    marginBottom: tokens.spacingVerticalM,
    maxWidth: "80%",
  },
  userContainer: {
    alignSelf: "flex-end",
  },
  assistantContainer: {
    alignSelf: "flex-start",
  },
  messageBubble: {
    borderRadius: tokens.borderRadiusMedium,
    padding: tokens.spacingVerticalS + " " + tokens.spacingHorizontalM,
    wordWrap: "break-word",
    whiteSpace: "pre-wrap",
  },
  userBubble: {
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
  },
  assistantBubble: {
    backgroundColor: tokens.colorNeutralBackground3,
    color: tokens.colorNeutralForeground1,
  },
  timestamp: {
    fontSize: tokens.fontSizeBase200,
    color: tokens.colorNeutralForeground3,
    marginTop: tokens.spacingVerticalXXS,
  },
  userTimestamp: {
    textAlign: "right",
  },
  assistantTimestamp: {
    textAlign: "left",
  },
  toolContainer: {
    alignSelf: "flex-start",
  },
  toolBubble: {
    backgroundColor: tokens.colorNeutralBackground4,
    color: tokens.colorNeutralForeground2,
    borderLeft: `3px solid ${tokens.colorBrandBackground}`,
  },
  toolHeader: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    marginBottom: tokens.spacingVerticalXS,
    cursor: "pointer",
    userSelect: "none",
    "&:hover": {
      opacity: 0.8,
    },
  },
  toolHeaderText: {
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorBrandForeground1,
  },
  toggleButton: {
    minWidth: "auto",
    padding: "0",
  },
  toolSection: {
    marginBottom: tokens.spacingVerticalXS,
  },
  toolLabel: {
    fontWeight: tokens.fontWeightSemibold,
    fontSize: tokens.fontSizeBase200,
    marginBottom: "2px",
  },
  codeBlock: {
    backgroundColor: tokens.colorNeutralBackground1,
    padding: tokens.spacingVerticalXS + " " + tokens.spacingHorizontalS,
    borderRadius: tokens.borderRadiusSmall,
    fontFamily: "monospace",
    fontSize: tokens.fontSizeBase200,
    overflowX: "auto",
    whiteSpace: "pre-wrap",
    wordBreak: "break-all",
  },
  attachmentContainer: {
    marginTop: tokens.spacingVerticalXS,
    display: "flex",
    flexWrap: "wrap",
    gap: tokens.spacingHorizontalXS,
  },
});

export const ChatMessage: React.FC<ChatMessageProps> = ({ role, content, timestamp, toolName, toolInput, toolResult, attachments }) => {
  const styles = useStyles();
  const [isExpanded, setIsExpanded] = React.useState(false);

  const formatTime = (date: Date): string => {
    return date.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
  };

  if (role === "tool") {
    const resultStatus = toolResult?.success ? "✓" : "✗";

    return (
      <div className={`${styles.messageContainer} ${styles.toolContainer}`}>
        <div className={`${styles.messageBubble} ${styles.toolBubble}`}>
          <div className={styles.toolHeader} onClick={() => setIsExpanded(!isExpanded)}>
            <Text className={styles.toolHeaderText}>
              🔧 {toolName} {resultStatus}
            </Text>
            <Button
              appearance="transparent"
              icon={isExpanded ? <ChevronUp20Regular /> : <ChevronDown20Regular />}
              className={styles.toggleButton}
              aria-label={isExpanded ? "Collapse details" : "Expand details"}
            />
          </div>

          {isExpanded && (
            <>
              {toolInput && (
                <div className={styles.toolSection}>
                  <div className={styles.toolLabel}>Input:</div>
                  <div className={styles.codeBlock}>
                    {JSON.stringify(toolInput, null, 2)}
                  </div>
                </div>
              )}

              {toolResult && (
                <div className={styles.toolSection}>
                  <div className={styles.toolLabel}>Result:</div>
                  <div className={styles.codeBlock}>
                    {JSON.stringify(toolResult, null, 2)}
                  </div>
                </div>
              )}
            </>
          )}
        </div>
        <Text className={`${styles.timestamp} ${styles.assistantTimestamp}`}>
          {formatTime(timestamp)}
        </Text>
      </div>
    );
  }

  return (
    <div className={`${styles.messageContainer} ${role === "user" ? styles.userContainer : styles.assistantContainer}`}>
      <div className={`${styles.messageBubble} ${role === "user" ? styles.userBubble : styles.assistantBubble}`}>
        <Text>{content}</Text>
        {attachments && attachments.length > 0 && (
          <div className={styles.attachmentContainer}>
            {attachments.map((attachment, idx) => (
              <AttachmentChip
                key={idx}
                file={attachment}
                variant={role === "user" ? "message-user" : "message-assistant"}
              />
            ))}
          </div>
        )}
      </div>
      <Text className={`${styles.timestamp} ${role === "user" ? styles.userTimestamp : styles.assistantTimestamp}`}>
        {formatTime(timestamp)}
      </Text>
    </div>
  );
};
