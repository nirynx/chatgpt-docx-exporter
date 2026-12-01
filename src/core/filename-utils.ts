export function sanitizeFilename(raw: string, fallback = "ChatGPT-Conversation"): string {
  const cleaned = raw
    .replace(/[<>:"/\\|?*\u0000-\u001F]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^[.\s-]+|[.\s-]+$/g, "");

  if (!cleaned) {
    return fallback;
  }
  return cleaned.slice(0, 120).trim();
}

export function buildConversationFilename(title: string): string {
  const base = sanitizeFilename(title, "ChatGPT-Conversation");
  return `${base}.docx`;
}

export function buildMessageFilename(
  title: string,
  role: string,
  turnNumber: number,
): string {
  const base = sanitizeFilename(title, "ChatGPT-Message").slice(0, 80);
  const roleLabel = role.charAt(0).toUpperCase() + role.slice(1).toLowerCase();
  return `${base} - ${roleLabel} #${turnNumber}.docx`;
}
