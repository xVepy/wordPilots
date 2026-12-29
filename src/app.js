import { Word } from '@word/word-types';

// Initialize the add-in when the DOM is loaded
document.addEventListener('DOMContentLoaded', initAddin);

async function initAddin() {
    // Check for saved API key
    const savedKey = localStorage.getItem('aiApiKey');
    if (!savedKey) {
        // Prompt for API key
        const key = await promptForApiKey();
        if (!key) {
            Office.context.ui.closeContainer();
            return;
        }
    }
    
    // Load any existing messages or setup UI event listeners
    setupEventListeners();
}

function setupEventListeners() {
    // Send message button
    const sendBtn = document.querySelector('.send-button');
    const input = document.getElementById('messageInput');
    
    sendBtn.addEventListener('click', handleSendMessage);
    input.addEventListener('keypress', (e) => {
        if (e.key === 'Enter') {
            handleSendMessage();
        }
    });
    
    // Load document statistics on startup
    loadDocumentStats();
}

async function handleSendMessage() {
    const input = document.getElementById('messageInput');
    const message = input.value.trim();
    
    if (!message) return;
    
    // Add user message to UI
    addMessage(message, 'user');
    input.value = '';
    
    showLoading(true);
    
    try {
        const apiKey = localStorage.getItem('aiApiKey');
        
        // Get current document selection or content
        const context = await getDocumentContext();
        
        // Send to AI API with document context
        const response = await fetch('https://api.openai.com/v1/chat/completions', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${apiKey}`
            },
            body: JSON.stringify({
                model: 'gpt-3.5-turbo',
                messages: [
                    { role: 'system', content: 'You are a helpful assistant that can edit Microsoft Word documents. Use the available tools to read and modify the document.' },
                    { role: 'user', content: `Document context: ${context}\n\nUser request: ${message}` }
                ],
                temperature: 0.7
            })
        });
        
        if (!response.ok) {
            throw new Error('API request failed with status: ' + response.status);
        }
        
        const data = await response.json();
        const aiResponse = data.choices[0].message.content;
        
        // Check if the AI wants to perform document operations
        if (aiResponse && aiResponse.includes('[DOCUMENT_OPERATION]')) {
            const operation = parseDocumentOperation(aiResponse);
            if (operation) {
                await executeDocumentOperation(operation);
                addMessage('Document updated successfully.', 'ai');
                loadDocumentStats();
                return;
            }
        }
        
        addMessage(aiResponse, 'ai');
    } catch (error) {
        console.error('Error:', error);
        showError('Error: ' + error.message);
        addMessage('Sorry, I encountered an error. Please try again.', 'ai');
    } finally {
        showLoading(false);
    }
}

// Get document context (first part or statistics)
async function getDocumentContext() {
    try {
        // Try to get selected text first
        const selectedText = await Word.getSelectedTextAsync();
        if (selectedText && selectedText.length > 0) {
            return `Selected text: "${selectedText.substring(0, 200)}..."`;
        }
        
        // Get document stats
        const document = await Word.context.document;
        await Word.context.sync();
        
        const stats = await document.getStatsAsync();
        const wordCount = stats.paragraphs || 0;
        
        return `Document has approximately ${wordCount} words. ` +
               `Use me to rewrite, summarize, or edit your content.`;
    } catch (error) {
        console.error('Error getting document context:', error);
        return 'No document context available.';
    }
}

// Parse document operation from AI response
function parseDocumentOperation(response) {
    // Look for patterns like [DOCUMENT_OPERATION: replace "old" with "new"]
    const replacePattern = /\[DOCUMENT_OPERATION:\s*replace\s+"([^"]*)"\s+with\s+"([^"]*)\]/i;
    const match = response.match(replacePattern);
    
    if (match) {
        return {
            type: 'replace',
            oldText: match[1],
            newText: match[2]
        };
    }
    
    // Look for pattern: [DOCUMENT_OPERATION: insert "text" at position
    const insertPattern = /\[DOCUMENT_OPERATION:\s*insert\s+"([^"]*)"\s+at\s+position\s+(\d+)\]/i;
    const insertMatch = response.match(insertPattern);
    
    if (insertMatch) {
        return {
            type: 'insert',
            text: insertMatch[1],
            position: parseInt(insertMatch[2])
        };
    }
    
    // Look for pattern: [DOCUMENT_OPERATION: delete "text"]
    const deletePattern = /\[DOCUMENT_OPERATION:\s*delete\s+"([^"]*)\]/i;
    const deleteMatch = response.match(deletePattern);
    
    if (deleteMatch) {
        return {
            type: 'delete',
            text: deleteMatch[1]
        };
    }
    
    return null;
}

// Execute document operation
async function executeDocumentOperation(operation) {
    switch (operation.type) {
        case 'replace':
            await Word.replaceAllText(operation.oldText, operation.newText);
            break;
        case 'insert':
            await Word.insertTextAtPosition(operation.position, operation.text);
            break;
        case 'delete':
            await Word.deleteText(operation.text);
            break;
    }
}

// Add message to the chat UI
function addMessage(content, type) {
    const container = document.getElementById('messages');
    const messageDiv = document.createElement('div');
    messageDiv.className = `message ${type}-message`;
    messageDiv.textContent = content;
    container.appendChild(messageDiv);
    container.scrollTop = container.scrollHeight;
}

// Show loading state
function showLoading(show) {
    const loadingDiv = document.getElementById('loading');
    loadingDiv.style.display = show ? 'block' : 'none';
}

// Show error state
function showError(message) {
    const errorDiv = document.getElementById('error');
    errorDiv.style.display = 'block';
    errorDiv.textContent = message;
}

// Prompt for API key
async function promptForApiKey() {
    return new Promise((resolve) => {
        const key = prompt('Enter your AI API key:');
        if (key) {
            localStorage.setItem('aiApiKey', key);
            resolve(key);
        } else {
            closeAddin();
        }
    });
}

// Load document statistics
async function loadDocumentStats() {
    try {
        const document = await Word.context.document;
        await Word.context.sync();
        
        const stats = await document.getStatsAsync();
        
        // Display word count in a subtle way
        const statusBar = document.createElement('div');
        statusBar.style.cssText = 'position: fixed; bottom: 20px; right: 20px; font-size: 0.75rem; color: #64748b;';
        statusBar.innerHTML = `Words: ${stats.words || 0} | Paragraphs: ${stats.paragraphs || 0}`;
        
        // Don't append to body, just log for now
        console.log('Document stats:', stats);
    } catch (error) {
        console.error('Error loading document stats:', error);
    }
}

// Close the add-in
function closeAddin() {
    if (Office.context.ui) {
        Office.context.ui.closeContainer();
    }
}