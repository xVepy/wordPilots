# AI Word Assistant Add-in

A Microsoft Word add-in that lets you chat with an AI model and edit your documents with a black and purple theme.

## Features

- **Black and Purple Theme**: Custom-styled using Office UI Fabric React with a dark purple color scheme
- **AI Chat Interface**: Communicate with OpenAI's GPT models using your API key
- **Document Reading**: Automatically detects selected text and document statistics
- **Document Editing**: AI can insert, replace, or delete text in your Word document
- **API Key Persistence**: Securely stores your API key in browser localStorage

## Installation

1. Open Microsoft Word
2. Go to **Insert > My Add-ins** (or **Insert > Office Add-ins**)
3. Click **Upload Add-in** and select the `manifest.xml` file from this project
4. The add-in will appear in your task pane

## Usage

1. **First-time setup**: When you open the add-in, you'll be prompted to enter your OpenAI API key
2. **Chat**: Type messages in the input box at the bottom and press Enter or click Send
3. **Document operations**: The AI can understand commands like:
   - "Replace 'old text' with 'new text'"
   - "Insert 'text' at position 100"
   - "Delete 'text' from the document"

## How It Works

The add-in consists of:

- **manifest.xml**: Office Add-in manifest defining the task pane
- **src/index.html**: Main UI with black/purple theme, chat interface, and document operations
- **src/app.js**: Initialization and event setup
- **src/taskpane.js**: Utility functions for Word document operations

The AI can send document operation commands enclosed in `[OPERATION:...]` format, which the add-in parses and executes automatically.

## Technical Details

- Built with React and Office UI Fabric React
- Uses Office.js API to interact with Word documents
- Connects to OpenAI API (GPT-3.5-turbo)
- Black theme: `#1e293b` (dark slate)
- Purple accent: `#a855f7` (violet) and `#ec4899` (pink)

## File Structure

```
my-word-addin/
├─ manifest.xml          # Office Add-in manifest
├─ package.json          # Node.js dependencies
├─ src/
│  ├─ index.html        # Main task pane UI
│  ├─ app.js            # Task pane entry point
│  ├─ taskpane.html     # Alternative task pane UI
│  └─ taskpane.js       # Document operation utilities
└─ node_modules/        # Installed packages
```