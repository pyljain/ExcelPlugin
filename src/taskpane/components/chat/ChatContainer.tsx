import * as React from "react";
import { makeStyles, tokens, MessageBar, MessageBarBody, MessageBarTitle } from "@fluentui/react-components";
import { ChatHistory } from "./ChatHistory";
import { ChatInput } from "./ChatInput";
import { AnthropicClient } from "../../services/anthropic-client";
import { ToolRegistry } from "../../services/tool-registry";
import { UIMessage, Message, ContentBlock, ToolUseBlock, AnthropicResponse, FileAttachment, TextBlock, DocumentBlock } from "../../types/anthropic";

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    height: "100vh",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  errorContainer: {
    margin: tokens.spacingVerticalM + " " + tokens.spacingHorizontalM,
  },
});

export const ChatContainer: React.FC = () => {
  const styles = useStyles();
  const [messages, setMessages] = React.useState<UIMessage[]>([]);
  const [conversationHistory, setConversationHistory] = React.useState<Message[]>([]);
  const [isLoading, setIsLoading] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);

  const anthropicClient = React.useMemo(() => new AnthropicClient(), []);
  const toolRegistry = React.useMemo(() => new ToolRegistry(), []);

  const addUIMessage = (role: "user" | "assistant", content: string) => {
    const newMessage: UIMessage = {
      id: Date.now().toString() + Math.random(),
      role,
      content,
      timestamp: new Date(),
    };
    setMessages((prev) => [...prev, newMessage]);
  };

  const getSelectedRange = async (): Promise<string | undefined> => {
    try {
      let rangeAddress: string | undefined;
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load("address");
        await context.sync();
        rangeAddress = range.address;
      });
      return rangeAddress;
    } catch (error) {
      console.error("Failed to get selected range:", error);
      return undefined;
    }
  };

  const extractTextFromResponse = (response: AnthropicResponse): string => {
    const textBlocks = response.content.filter((block) => block.type === "text");
    return textBlocks.map((block) => (block as any).text).join("\n").trim();
  };

  const handleToolCalls = async (response: AnthropicResponse, currentHistory: Message[]): Promise<{ text: string; history: Message[] }> => {
    // Extract tool_use blocks
    const toolUseBlocks = response.content.filter((block) => block.type === "tool_use") as ToolUseBlock[];

    if (toolUseBlocks.length === 0) {
      throw new Error("Expected tool_use blocks but found none");
    }

    // Execute each tool
    const toolResults: ContentBlock[] = [];
    for (const toolUse of toolUseBlocks) {
      let result: any;
      try {
        result = await toolRegistry.execute(toolUse.name, toolUse.input);
        toolResults.push({
          type: "tool_result",
          tool_use_id: toolUse.id,
          content: JSON.stringify(result),
        });
      } catch (error) {
        result = {
          success: false,
          error: error instanceof Error ? error.message : String(error),
        };
        toolResults.push({
          type: "tool_result",
          tool_use_id: toolUse.id,
          content: JSON.stringify(result),
        });
      }

      // Add tool call to UI
      const toolMessage: UIMessage = {
        id: Date.now().toString() + Math.random(),
        role: "tool",
        content: "",
        timestamp: new Date(),
        toolName: toolUse.name,
        toolInput: toolUse.input,
        toolResult: result,
      };
      setMessages((prev) => [...prev, toolMessage]);
    }

    // Build updated history with assistant's tool_use message and tool results
    const assistantMessage: Message = {
      role: "assistant",
      content: response.content,
    };

    const toolResultMessage: Message = {
      role: "user",
      content: toolResults,
    };

    const updatedHistory = [...currentHistory, assistantMessage, toolResultMessage];

    // Send updated conversation back to API
    const selectedRange = await getSelectedRange();
    const finalResponse = await anthropicClient.sendMessage(updatedHistory, toolRegistry.getDefinitions(), selectedRange);

    // Check if we're in another tool_use loop
    if (finalResponse.stop_reason === "tool_use") {
      // Recursively handle more tool calls, passing the updated history
      return await handleToolCalls(finalResponse, updatedHistory);
    }

    // Extract final text response
    const textResponse = extractTextFromResponse(finalResponse);

    // Add the final assistant response to history
    const finalAssistantMessage: Message = {
      role: "assistant",
      content: finalResponse.content,
    };
    const finalHistory = [...updatedHistory, finalAssistantMessage];

    return {
      text: textResponse || "Task completed successfully.",
      history: finalHistory,
    };
  };

  const handleSendMessage = async (userMessage: string, attachments?: FileAttachment[]) => {
    setError(null);
    setIsLoading(true);

    try {
      // Build content array for API
      const contentBlocks: ContentBlock[] = [];

      // Add text content if present
      if (userMessage && userMessage.trim()) {
        contentBlocks.push({
          type: "text",
          text: userMessage.trim(),
        } as TextBlock);
      }

      // Add document blocks for each attachment
      if (attachments && attachments.length > 0) {
        attachments.forEach((attachment, index) => {
          console.log(`Processing attachment ${index + 1}:`, {
            name: attachment.name,
            size: attachment.size,
            type: attachment.type,
            dataLength: attachment.data.length,
            dataPreview: attachment.data.substring(0, 50) + "...",
          });
          contentBlocks.push({
            type: "document",
            source: {
              type: "base64",
              media_type: "application/pdf",  // Always use application/pdf for PDFs
              data: attachment.data,
            },
          } as DocumentBlock);
        });
      }

      // Add to UI with attachments for display
      const uiMessage: UIMessage = {
        id: Date.now().toString() + Math.random(),
        role: "user",
        content: userMessage.trim(),
        timestamp: new Date(),
        attachments: attachments,
      };
      setMessages((prev) => [...prev, uiMessage]);

      // Create API message with content blocks
      const userMsg: Message = {
        role: "user",
        content: contentBlocks.length === 1 && contentBlocks[0].type === "text"
          ? contentBlocks[0].text  // Single text: use string format
          : contentBlocks,         // Mixed content: use array format
      };

      // Debug logging
      console.log("Sending message with attachments:", {
        hasAttachments: !!(attachments && attachments.length > 0),
        attachmentCount: attachments?.length || 0,
        contentBlocksCount: contentBlocks.length,
        contentBlockTypes: contentBlocks.map(b => b.type),
        messageContentType: typeof userMsg.content,
      });

      const updatedHistory = [...conversationHistory, userMsg];
      setConversationHistory(updatedHistory);

      // Get currently selected range
      const selectedRange = await getSelectedRange();

      // Send message to API
      const response = await anthropicClient.sendMessage(updatedHistory, toolRegistry.getDefinitions(), selectedRange);

      let assistantResponse: string;
      let finalHistory: Message[];

      if (response.stop_reason === "tool_use") {
        // Handle tool calls - this will build complete history with all tool interactions
        const result = await handleToolCalls(response, updatedHistory);
        assistantResponse = result.text;
        finalHistory = result.history;
      } else {
        // Extract text response
        assistantResponse = extractTextFromResponse(response);

        // Add non-tool_use assistant response to history
        const assistantMessage: Message = {
          role: "assistant",
          content: response.content,
        };
        finalHistory = [...updatedHistory, assistantMessage];
      }

      // Update conversation history with complete history
      setConversationHistory(finalHistory);

      // Add assistant response to UI for display
      if (assistantResponse && assistantResponse.trim().length > 0) {
        addUIMessage("assistant", assistantResponse);
      }
    } catch (err) {
      const errorMessage = err instanceof Error ? err.message : String(err);
      setError(errorMessage);
      console.error("Chat error:", err);
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className={styles.container}>
      {error && (
        <div className={styles.errorContainer}>
          <MessageBar intent="error">
            <MessageBarBody>
              <MessageBarTitle>Error</MessageBarTitle>
              {error}
            </MessageBarBody>
          </MessageBar>
        </div>
      )}
      <ChatHistory messages={messages} isLoading={isLoading} />
      <ChatInput onSend={handleSendMessage} disabled={isLoading} />
    </div>
  );
};
