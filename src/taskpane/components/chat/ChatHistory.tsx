import * as React from "react";
import { Spinner, makeStyles, tokens } from "@fluentui/react-components";
import { ChatMessage } from "./ChatMessage";
import { UIMessage } from "../../types/anthropic";

interface ChatHistoryProps {
  messages: UIMessage[];
  isLoading: boolean;
}

const useStyles = makeStyles({
  container: {
    flexGrow: 1,
    overflowY: "auto",
    padding: tokens.spacingVerticalM + " " + tokens.spacingHorizontalM,
    display: "flex",
    flexDirection: "column",
  },
  messagesContainer: {
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalS,
  },
  spinnerContainer: {
    display: "flex",
    justifyContent: "center",
    padding: tokens.spacingVerticalM,
  },
});

export const ChatHistory: React.FC<ChatHistoryProps> = ({ messages, isLoading }) => {
  const styles = useStyles();
  const scrollRef = React.useRef<HTMLDivElement>(null);

  // Auto-scroll to bottom when new messages arrive
  React.useEffect(() => {
    if (scrollRef.current) {
      scrollRef.current.scrollTop = scrollRef.current.scrollHeight;
    }
  }, [messages, isLoading]);

  return (
    <div ref={scrollRef} className={styles.container}>
      <div className={styles.messagesContainer}>
        {messages.map((message) => (
          <ChatMessage
            key={message.id}
            role={message.role}
            content={message.content}
            timestamp={message.timestamp}
            toolName={message.toolName}
            toolInput={message.toolInput}
            toolResult={message.toolResult}
            attachments={message.attachments}
          />
        ))}
        {isLoading && (
          <div className={styles.spinnerContainer}>
            <Spinner size="small" label="Thinking..." />
          </div>
        )}
      </div>
    </div>
  );
};
