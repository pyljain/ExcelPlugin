import * as React from "react";
import { Button } from "@fluentui/react-components";
import { Attach24Regular } from "@fluentui/react-icons";
import { FileAttachment } from "../../types/anthropic";
import { processFileForAttachment } from "../../utils/file-utils";

interface FileAttachmentButtonProps {
  onFileSelect: (file: FileAttachment) => void;
  onError: (error: string) => void;
  disabled: boolean;
}

export const FileAttachmentButton: React.FC<FileAttachmentButtonProps> = ({
  onFileSelect,
  onError,
  disabled,
}) => {
  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const handleButtonClick = () => {
    fileInputRef.current?.click();
  };

  const handleFileChange = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const attachment = await processFileForAttachment(file);
      onFileSelect(attachment);
    } catch (error) {
      onError(error instanceof Error ? error.message : 'Failed to process file');
    }

    // Reset input so same file can be selected again
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  return (
    <>
      <input
        ref={fileInputRef}
        type="file"
        accept=".pdf,application/pdf"
        onChange={handleFileChange}
        style={{ display: 'none' }}
      />
      <Button
        appearance="subtle"
        icon={<Attach24Regular />}
        onClick={handleButtonClick}
        disabled={disabled}
        aria-label="Attach PDF file"
      />
    </>
  );
};
