import * as React from "react";
import { Button, Text, makeStyles, tokens, mergeClasses } from "@fluentui/react-components";
import { Document24Regular, Dismiss16Regular } from "@fluentui/react-icons";
import { FileAttachment } from "../../types/anthropic";
import { formatFileSize } from "../../utils/file-utils";

interface AttachmentChipProps {
  file: FileAttachment;
  onRemove?: () => void; // Optional for read-only display in ChatMessage
  variant?: "message-user" | "message-assistant" | "input";
}

const useStyles = makeStyles({
  chip: {
    display: "inline-flex",
    alignItems: "center",
    gap: tokens.spacingHorizontalXS,
    padding: `${tokens.spacingVerticalXXS} ${tokens.spacingHorizontalS}`,
    borderRadius: tokens.borderRadiusSmall,
  },
  chipInput: {
    backgroundColor: tokens.colorNeutralBackground3,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  chipAssistant: {
    backgroundColor: tokens.colorNeutralBackground2,
    border: `1px solid ${tokens.colorNeutralStroke1}`,
  },
  chipUser: {
    backgroundColor: tokens.colorBrandBackground2,
    border: `1px solid ${tokens.colorBrandStroke1}`,
  },
  icon: {
    color: tokens.colorBrandForeground1,
  },
  iconOnBrand: {
    color: tokens.colorNeutralForeground1,
  },
  content: {
    display: "flex",
    flexDirection: "column",
    gap: "2px",
  },
  nameText: {
    color: tokens.colorNeutralForeground1,
  },
  nameTextOnBrand: {
    color: tokens.colorNeutralForeground1,
  },
  sizeText: {
    color: tokens.colorNeutralForeground3,
  },
  sizeTextOnBrand: {
    color: tokens.colorNeutralForeground2,
  },
  removeButton: {
    minWidth: "auto",
    padding: "4px",
  },
});

export const AttachmentChip: React.FC<AttachmentChipProps> = ({ file, onRemove, variant = "input" }) => {
  const styles = useStyles();
  const isUserVariant = variant === "message-user";
  const chipClassName = mergeClasses(
    styles.chip,
    variant === "input" && styles.chipInput,
    variant === "message-assistant" && styles.chipAssistant,
    variant === "message-user" && styles.chipUser
  );
  const iconClassName = mergeClasses(styles.icon, isUserVariant && styles.iconOnBrand);
  const nameTextClassName = mergeClasses(styles.nameText, isUserVariant && styles.nameTextOnBrand);
  const sizeTextClassName = mergeClasses(styles.sizeText, isUserVariant && styles.sizeTextOnBrand);

  return (
    <div className={chipClassName}>
      <Document24Regular className={iconClassName} />
      <div className={styles.content}>
        <Text size={200} weight="semibold" className={nameTextClassName}>{file.name}</Text>
        <Text size={100} className={sizeTextClassName}>{formatFileSize(file.size)}</Text>
      </div>
      {onRemove && (
        <Button
          appearance="subtle"
          icon={<Dismiss16Regular />}
          size="small"
          onClick={onRemove}
          className={styles.removeButton}
          aria-label="Remove attachment"
        />
      )}
    </div>
  );
};
