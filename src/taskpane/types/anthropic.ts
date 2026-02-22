// Type definitions for Anthropic API

export interface TextBlock {
  type: "text";
  text: string;
}

export interface ToolUseBlock {
  type: "tool_use";
  id: string;
  name: string;
  input: any;
}

export interface ToolResultBlock {
  type: "tool_result";
  tool_use_id: string;
  content: string;
}

export interface DocumentBlock {
  type: "document";
  source: {
    type: "base64";
    media_type: "application/pdf";
    data: string; // base64 encoded PDF
  };
}

export type ContentBlock = TextBlock | ToolUseBlock | ToolResultBlock | DocumentBlock;

export interface Message {
  role: "user" | "assistant";
  content: string | ContentBlock[];
}

export interface ToolDefinition {
  name: string;
  description: string;
  input_schema: {
    type: "object";
    properties: Record<string, any>;
    required: string[];
  };
}

export interface AnthropicRequest {
  model: string;
  max_tokens: number;
  system?: string;
  messages: Message[];
  tools?: ToolDefinition[];
}

export interface AnthropicResponse {
  id: string;
  type: "message";
  role: "assistant";
  content: ContentBlock[];
  stop_reason: "end_turn" | "tool_use" | "max_tokens";
  model: string;
  usage?: {
    input_tokens: number;
    output_tokens: number;
  };
}

// File attachment metadata for UI
export interface FileAttachment {
  name: string;
  size: number;
  type: string;
  data: string; // base64 encoded
}

// UI-specific message format for display
export interface UIMessage {
  id: string;
  role: "user" | "assistant" | "tool";
  content: string;
  timestamp: Date;
  toolName?: string;
  toolInput?: any;
  toolResult?: any;
  attachments?: FileAttachment[];
}
