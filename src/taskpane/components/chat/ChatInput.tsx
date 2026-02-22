import * as React from "react";
import { Textarea, Button, makeStyles, tokens, Text } from "@fluentui/react-components";
import { Send24Regular } from "@fluentui/react-icons";
import { FileAttachment } from "../../types/anthropic";
import { FileAttachmentButton } from "./FileAttachmentButton";
import { AttachmentChip } from "./AttachmentChip";
import { MAX_FILE_SIZE_BYTES, MAX_FILE_SIZE_MB } from "../../utils/file-utils";

interface ChatInputProps {
  onSend: (message: string, attachments?: FileAttachment[]) => void;
  disabled: boolean;
}

const useStyles = makeStyles({
  container: {
    padding: tokens.spacingVerticalM + " " + tokens.spacingHorizontalM,
    borderTop: `1px solid ${tokens.colorNeutralStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalS,
  },
  attachmentArea: {
    display: "flex",
    flexWrap: "wrap",
    gap: tokens.spacingHorizontalXS,
    minHeight: "24px",
  },
  inputRow: {
    display: "flex",
    flexDirection: "row",
    gap: tokens.spacingHorizontalS,
    alignItems: "flex-end",
  },
  buttonGroup: {
    display: "flex",
    gap: tokens.spacingHorizontalXXS,
  },
  textarea: {
    flexGrow: 1,
  },
  sendButton: {
    minWidth: "auto",
  },
  errorText: {
    color: tokens.colorPaletteRedForeground1,
  },
});

export const ChatInput: React.FC<ChatInputProps> = ({ onSend, disabled }) => {
  const styles = useStyles();
  const [inputValue, setInputValue] = React.useState("");
  const [attachedFiles, setAttachedFiles] = React.useState<FileAttachment[]>([]);
  const [attachmentError, setAttachmentError] = React.useState<string | null>(null);

  const handleFileSelect = (file: FileAttachment) => {
    setAttachmentError(null);

    // Check total size
    const totalSize = [...attachedFiles, file].reduce((sum, f) => sum + f.size, 0);
    if (totalSize > MAX_FILE_SIZE_BYTES) {
      setAttachmentError(`Total file size must be less than ${MAX_FILE_SIZE_MB}MB`);
      return;
    }

    setAttachedFiles(prev => [...prev, file]);
  };

  const handleFileError = (error: string) => {
    setAttachmentError(error);
  };

  const removeAttachment = (index: number) => {
    setAttachedFiles(prev => prev.filter((_, i) => i !== index));
    setAttachmentError(null);
  };

  const handleSend = () => {
    if ((inputValue.trim() || attachedFiles.length > 0) && !disabled) {
      onSend(inputValue.trim(), attachedFiles);
      setInputValue("");
      setAttachedFiles([]);
      setAttachmentError(null);
    }
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      handleSend();
    }
  };

  return (
    <div className={styles.container}>
      {attachedFiles.length > 0 && (
        <div className={styles.attachmentArea}>
          {attachedFiles.map((file, index) => (
            <AttachmentChip
              key={index}
              file={file}
              onRemove={() => removeAttachment(index)}
              variant="input"
            />
          ))}
        </div>
      )}
      {attachmentError && (
        <Text size={200} className={styles.errorText}>{attachmentError}</Text>
      )}
      <div className={styles.inputRow}>
        <Textarea
          className={styles.textarea}
          placeholder="Ask me about your spreadsheet..."
          value={inputValue}
          onChange={(_e, data) => setInputValue(data.value)}
          onKeyDown={handleKeyDown}
          disabled={disabled}
          resize="vertical"
          rows={3}
        />
        <div className={styles.buttonGroup}>
          <FileAttachmentButton
            onFileSelect={handleFileSelect}
            onError={handleFileError}
            disabled={disabled}
          />
          <Button
            className={styles.sendButton}
            appearance="primary"
            icon={<Send24Regular />}
            onClick={handleSend}
            disabled={disabled || (!inputValue.trim() && attachedFiles.length === 0)}
          />
        </div>
      </div>
    </div>
  );
};
