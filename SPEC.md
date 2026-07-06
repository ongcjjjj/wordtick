# Word AI Office Add-in Specification

## 1. Project Overview

- **Project Name**: WordAI
- **Type**: Microsoft Word Office Add-in (Web-based)
- **Core Functionality**: AI-powered document editing assistant that modifies specified text locations, adjusts formatting, inserts tables, and supports multiple AI providers
- **Target Users**: Office workers, writers, and professionals who need AI assistance for document editing

## 2. UI/UX Specification

### Layout Structure

- **Taskpane Add-in**: Right-side panel (300px width)
- **Main Panel**: Contains AI chat interface and action controls
- **Native Word Integration**: Manipulates document via Office.js APIs

### Visual Design

**Color Palette**:
- Primary: `#2563EB` (Blue)
- Secondary: `#1E293B` (Dark slate)
- Accent: `#10B981` (Emerald green)
- Background: `#F8FAFC` (Light gray)
- Surface: `#FFFFFF` (White)
- Text Primary: `#0F172A`
- Text Secondary: `#64748B`
- Error: `#EF4444`
- Success: `#22C55E`

**Typography**:
- Font Family: "Segoe UI", system-ui, sans-serif
- Headings: 16px semibold
- Body: 13px regular
- Small: 11px

**Spacing**:
- Base unit: 4px
- Component padding: 12px
- Section gaps: 16px

### Components

1. **API Configuration Panel**
   - API Provider selector (OpenAI / Anthropic)
   - API Key input (password type)
   - Model selector dropdown
   - Connection test button
   - Save configuration button

2. **AI Prompt Panel**
   - Text area for user commands
   - Action type selector:
     - Modify text at location
     - Adjust formatting
     - Insert table
     - General editing
   - Send button
   - Clear button

3. **Selection Controls**
   - "Use Current Selection" checkbox
   - Start position input
   - End position input
   - Go to Position button

4. **Status Bar**
   - Connection status indicator
   - Last operation result
   - Error messages

### Component States

- Buttons: default, hover (`opacity: 0.9`), active (`scale: 0.98`), disabled (`opacity: 0.5`)
- Inputs: default, focus (blue border), error (red border)
- Loading: spinner animation on async operations

## 3. Functionality Specification

### Core Features

#### 3.1 API Configuration
- Support OpenAI API format (chat/completions endpoint)
- Support Anthropic API format (messages endpoint)
- Store configuration in localStorage
- Test connection before saving

#### 3.2 Text Modification
- **Modify at Selection**: Replace or modify currently selected text
- **Modify at Position**: Replace text between start and end positions
- Parse user commands to determine edit type:
  - "replace X with Y at selection"
  - "change [text] to [text]"
  - "modify the word/phrase..."

#### 3.3 Formatting Adjustments
- Apply bold, italic, underline
- Change font size and color
- Adjust paragraph alignment
- Modify line spacing
- Change font family

#### 3.4 Table Insertion
- Create table with specified rows/columns
- Parse commands like "insert table with X rows and Y columns"
- Apply table borders and shading
- Support header row configuration

#### 3.5 General AI Editing
- Use AI to understand natural language editing commands
- Execute complex multi-step edits
- Provide suggestions and corrections

### User Interactions and Flows

1. **Setup Flow**:
   - User opens add-in → Configure API → Save → Ready to use

2. **Edit Flow**:
   - Select text or specify position → Enter command → Send → AI processes → Document updated

3. **Table Insertion Flow**:
   - Enter command with dimensions → Send → Table inserted at cursor/selection

### Data Handling
- API keys stored in localStorage (encrypted display)
- No document data sent to external servers except AI API
- All AI processing via direct API calls

### Edge Cases
- Handle API rate limits with retry logic
- Handle network errors gracefully
- Validate position inputs (warn if out of range)
- Handle empty selections
- Timeout after 30 seconds for API calls

## 4. Technical Architecture

### File Structure
```
word-ai/
├── manifest.xml                 # Office add-in manifest
├── index.html                   # Taskpane UI
├── app.js                       # Main application logic
├── styles.css                   # Styling
├── ai/
│   ├── api-handler.js          # Unified API handler
│   ├── openai-adapter.js       # OpenAI API adapter
│   └── anthropic-adapter.js     # Anthropic API adapter
├── utils/
│   ├── document-utils.js       # Word document manipulation
│   └── command-parser.js       # Parse natural language commands
└── assets/
    └── icons/                  # UI icons
```

### API Integration

**OpenAI Format**:
```json
POST /v1/chat/completions
{
  "model": "gpt-4",
  "messages": [{"role": "user", "content": "command"}]
}
```

**Anthropic Format**:
```json
POST /v1/messages
{
  "model": "claude-3-5-sonnet-20241022",
  "messages": [{"role": "user", "content": "command"}],
  "max_tokens": 1024
}
```

### Office.js Usage
- `Word.run()` for document operations
- `context.document.getSelection()` for current selection
- `context.document.body.getRange()` for range operations
- `paragraphs`, `tables` collections for content access

## 5. Acceptance Criteria

### Visual Checkpoints
- [ ] Taskpane renders correctly at 300px width
- [ ] All colors match specification
- [ ] Buttons have proper hover/active states
- [ ] Loading spinner displays during API calls
- [ ] Error messages appear in red

### Functional Checkpoints
- [ ] Can configure and save API settings
- [ ] Can switch between OpenAI and Anthropic modes
- [ ] Can select text and send for AI processing
- [ ] AI response modifies document correctly
- [ ] Can insert table with specified dimensions
- [ ] Can adjust formatting (bold, italic, etc.)
- [ ] Handles API errors gracefully
- [ ] Position-based editing works correctly
