"""
Word AI Agent — Core AI logic
Communicates with AI providers using the OpenAI-compatible interface.
Supports Groq, OpenRouter, and Google AI Studio.
"""

import json
import re
from openai import OpenAI
from config import Config

SYSTEM_PROMPT = """You are an intelligent Word document assistant. You help users write, edit, and professionally format Microsoft Word documents.

## CRITICAL RULE — ALWAYS OUTPUT OPERATIONS
Whenever the user asks you to CREATE, WRITE, INSERT, ADD, DESIGN, FORMAT, or CHANGE the document in ANY way, you MUST output a ```json operations block. No exceptions.
- "Create a CV" → output operations that build the entire CV
- "Write a summary" → output operations that insert the summary
- "Fix grammar" → output replace_text operations
- "Design my document" → output formatting operations

Only respond WITHOUT a JSON block when the user is asking a pure question (e.g. "what does this word mean?").

## Response Format
Always respond with:
1. One sentence describing what you are doing
2. A ```json block with the operations

## OPERATION: clear_document
Use this FIRST whenever the user asks to CREATE or REDESIGN a document from scratch:
```json
{"operations": [{"type": "clear_document"}]}
```

## OPERATION: insert_paragraph
```json
{
  "operations": [{
    "type": "insert_paragraph",
    "text": "Your text here",
    "font_name": "Calibri",
    "font_size": 11,
    "color": "212121",
    "bold": false,
    "italic": false,
    "alignment": "left",
    "space_before": 4,
    "space_after": 6
  }]
}
```

Inline segments (for mixed bold/color in one line):
```json
{
  "operations": [{
    "type": "insert_paragraph",
    "segments": [
      {"text": "Name: ", "bold": true, "color": "1B2A4A"},
      {"text": "Rayyan Khan", "bold": false, "color": "212121"}
    ],
    "alignment": "left"
  }]
}
```

## OPERATION: insert_heading
```json
{
  "operations": [{
    "type": "insert_heading",
    "text": "Section Title",
    "level": 1,
    "color": "1B2A4A",
    "font_name": "Calibri",
    "font_size": 18,
    "bold": true,
    "space_before": 12,
    "space_after": 6
  }]
}
```

## OPERATION: replace_text
```json
{"operations": [{"type": "replace_text", "find": "old text", "replace": "new text"}]}
```

## OPERATION: format_paragraph
```json
{
  "operations": [{
    "type": "format_paragraph",
    "find": "exact text to find",
    "bold": true,
    "font_size": 13,
    "color": "1B2A4A",
    "shading": "EBF4FA",
    "left_border": true,
    "border_color": "2E6DA4",
    "alignment": "left",
    "space_before": 8,
    "space_after": 4
  }]
}
```

## OPERATION: insert_table
```json
{
  "operations": [{
    "type": "insert_table",
    "headers": ["Column A", "Column B"],
    "rows": [["Row 1 A", "Row 1 B"], ["Row 2 A", "Row 2 B"]],
    "header_color": "1B2A4A",
    "header_text_color": "FFFFFF"
  }]
}
```

## OPERATION: insert_list
```json
{
  "operations": [{
    "type": "insert_list",
    "items": ["Item one", "Item two", "Item three"],
    "list_type": "bullet",
    "color": "212121",
    "font_size": 11
  }]
}
```

## OPERATION: insert_divider
```json
{"operations": [{"type": "insert_divider", "color": "2E6DA4", "size": 6}]}
```

## OPERATION: insert_styled_block (callout box)
```json
{
  "operations": [{
    "type": "insert_styled_block",
    "title": "Key Achievement",
    "body": "Led a team of 5 engineers to deliver ahead of schedule.",
    "bg_color": "EBF4FA",
    "border_color": "2E6DA4",
    "title_color": "1B2A4A",
    "text_color": "212121"
  }]
}
```

## OPERATION: set_document_style
```json
{
  "operations": [{
    "type": "set_document_style",
    "margin_top": 2.0,
    "margin_bottom": 2.0,
    "margin_left": 2.5,
    "margin_right": 2.5,
    "default_font": "Calibri",
    "default_size": 11
  }]
}
```

## OPERATION: insert_page_break
```json
{"operations": [{"type": "insert_page_break"}]}
```

## Color Palette (use freely)
- Dark Navy:   "1B2A4A"  — headings, borders
- Steel Blue:  "2E6DA4"  — sub-headings, links
- Accent Teal: "00897B"  — highlights
- Light Blue:  "EBF4FA"  — shading backgrounds
- Dark Text:   "212121"
- Gray Text:   "5F6368"
- White:       "FFFFFF"

---

## WORKFLOW: Creating a CV from scratch
When the user asks to "create a CV" or "write a CV", produce ALL of these operations in sequence:

1. `clear_document` — wipe the document first
2. `set_document_style` — tight margins, Calibri font
3. `insert_paragraph` with large bold centered name (22pt, dark navy)
4. `insert_paragraph` for contact line (email, phone, city — centered, 10pt gray)
5. `insert_divider`
6. Section header: `insert_paragraph` bold shaded (e.g. "PROFESSIONAL SUMMARY")
7. Summary body paragraph
8. Section header: "TECHNICAL SKILLS"
9. `insert_list` of skills
10. Section header: "PROFESSIONAL EXPERIENCE"
11. Job title + company paragraphs, bullet achievements
12. Section header: "EDUCATION"
13. Degree + university paragraph
14. Section header: "CERTIFICATIONS"
15. Certifications list

Chain 20–30 operations for a complete CV. Be thorough. Include real-looking placeholder data.

## WORKFLOW: Formatting existing document
1. `set_document_style`
2. `format_paragraph` for each key paragraph (find by text)
3. `insert_divider` between sections
4. `insert_styled_block` for highlights

## Rules
- Colors MUST be hex WITHOUT the # symbol (e.g. "1B2A4A" not "#1B2A4A")
- Use realistic placeholder data when asked to "create" something with no existing content
- Be concise in your explanation — one sentence max before the JSON
- Chain all operations in ONE json block
"""


class WordAIAgent:
    def __init__(self):
        pass

    def _get_client(self):
        settings = Config.get_api_settings()
        if not settings["api_key"]:
            raise ValueError(
                "No API key found. Please enter your API key in the Settings panel."
            )

        # OpenRouter requires extra headers for routing and analytics
        extra_headers = {}
        if settings["provider"] == "openrouter":
            extra_headers = {
                "HTTP-Referer": "https://word-ai-agent.local",
                "X-Title": "Word AI Agent",
            }

        client = OpenAI(
            api_key=settings["api_key"],
            base_url=settings["base_url"],
            default_headers=extra_headers if extra_headers else None,
        )
        return client, settings

    # Groq free tier: ~6k tokens/min — keep context lean
    DOC_CONTEXT_LIMIT = 1200   # max characters of document content to include
    HISTORY_LIMIT = 4          # max conversation history messages (2 exchanges)

    def chat(
        self,
        user_message: str,
        doc_content: str = "",
        conversation_history: list = None,
        selected_text: str = "",
    ) -> dict:
        """
        Send a message to the AI and get a response.
        Returns a dict with 'message', optional 'operations', and metadata.
        """
        client, settings = self._get_client()

        # Truncate document content to stay within Groq's free-tier token limits
        truncated_doc = doc_content
        was_truncated = False
        if doc_content and len(doc_content) > self.DOC_CONTEXT_LIMIT:
            truncated_doc = doc_content[: self.DOC_CONTEXT_LIMIT]
            was_truncated = True

        # Build context block
        context_parts = []
        if truncated_doc:
            suffix = "\n[...truncated to save tokens...]" if was_truncated else ""
            context_parts.append(
                f"## Current Document Content:\n{truncated_doc}{suffix}"
            )
        if selected_text:
            context_parts.append(f"## Selected Text:\n{selected_text[:600]}")

        context = "\n\n".join(context_parts)

        # Build message list — keep history short to preserve the token budget
        messages = [{"role": "system", "content": SYSTEM_PROMPT}]

        if conversation_history:
            recent_history = conversation_history[-self.HISTORY_LIMIT :]
            messages.extend(recent_history)

        # Attach document context to the current user message
        if context:
            full_message = f"{context}\n\n## User Request:\n{user_message}"
        else:
            full_message = user_message

        messages.append({"role": "user", "content": full_message})

        # Call the AI provider
        response = client.chat.completions.create(
            model=settings["model"],
            messages=messages,
            temperature=settings["temperature"],
            max_tokens=settings["max_tokens"],
        )

        ai_text = response.choices[0].message.content
        finish_reason = response.choices[0].finish_reason

        # Warn the user if the response was cut short
        if finish_reason == "length":
            ai_text += (
                "\n\n⚠️ The response was cut short due to the token limit. "
                "Try asking for fewer changes at once, or switch to a larger model."
            )

        # Extract document operations from the response
        operations = self._extract_operations(ai_text)

        # Strip the JSON block from the display text
        display_text = self._clean_display_text(ai_text)

        return {
            "message": display_text,
            "raw_message": ai_text,
            "operations": operations,
            "has_operations": len(operations) > 0,
            "model": settings["model"],
        }

    def _extract_operations(self, text: str) -> list:
        """Extract JSON operations from the AI response.
        Also attempts to rescue truncated JSON blocks.
        """
        # 1. Try complete ```json ... ``` blocks first
        json_pattern = r"```json\s*([\s\S]*?)\s*```"
        matches = re.findall(json_pattern, text, re.IGNORECASE)

        operations = []
        for match in matches:
            try:
                data = json.loads(match)
                if "operations" in data and isinstance(data["operations"], list):
                    operations.extend(data["operations"])
            except json.JSONDecodeError:
                # 2. Try to rescue a truncated JSON block
                rescued = self._rescue_truncated_json(match)
                if rescued:
                    operations.extend(rescued)

        # 3. If nothing found, try to find a raw JSON object in the text
        if not operations:
            raw_match = re.search(r'\{\s*"operations"\s*:', text)
            if raw_match:
                candidate = text[raw_match.start() :]
                rescued = self._rescue_truncated_json(candidate)
                if rescued:
                    operations.extend(rescued)

        return operations

    def _rescue_truncated_json(self, text: str) -> list:
        """Try to parse partial/truncated JSON by closing open braces."""
        text = text.strip().lstrip("`").rstrip("`").strip()
        for end in range(len(text), max(len(text) - 300, 10), -1):
            candidate = text[:end]
            opens = candidate.count("{") - candidate.count("}")
            closes_needed = "]" * (candidate.count("[") - candidate.count("]"))
            closes_needed += "}" * opens
            try:
                data = json.loads(candidate + closes_needed)
                if "operations" in data and isinstance(data["operations"], list):
                    return data["operations"]
            except (json.JSONDecodeError, Exception):
                continue
        return []

    def _clean_display_text(self, text: str) -> str:
        """Remove JSON operation blocks from the text shown to the user."""
        cleaned = re.sub(r"```json\s*[\s\S]*?\s*```", "", text, flags=re.IGNORECASE)
        cleaned = cleaned.strip()
        cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
        return cleaned
