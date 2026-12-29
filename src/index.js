// Initialize add-in
document.addEventListener('DOMContentLoaded', initAddin);

let apiKey = localStorage.getItem('aiApiKey');

async function initAddin() {
    // Prompt for API key if not saved
    if (!apiKey) {
        apiKey = await promptForApiKey();
        if (!apiKey) {
            closeAddin();
            return;
        }
        localStorage.setItem('aiApiKey', apiKey);
    }

    // Setup event listeners
    setupEventListeners();

    // Greet user
    addMessage('Hello! I\'re your AI assistant. How can I help with your document?', 'ai');
}

function setupEventListeners() {
    const sendBtn = document.querySelector('.send-button');
    const closeBtn = document.getElementById('closeAddinButton');
    const input = document.getElementById('messageInput');

    sendBtn.addEventListener('click', sendMessage);
    closeBtn.addEventListener('click', closeAddin);
    input.addEventListener('keypress', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            sendMessage();
        }
    });
}

async function sendMessage() {
    const input = document.getElementById('messageInput');
    const message = input.value.trim();

    if (!message) return;

    // Add user message
    addMessage(message, 'user');
    input.value = '';

    showLoading(true);

    try {
        // Get document context
        const context = await getDocumentContext();

        // Call AI API
        const response = await fetch('https://api.openai.com/v1/chat/completions', {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${apiKey}`
            },
            body: JSON.stringify({
                model: 'gpt-3.5-turbo',
                messages: [
                    { role: 'system', content: 'You are a helpful assistant for Microsoft Word. You can read and edit documents. Be concise and helpful.' },
                    { role: 'user', content: `Current document context: ${context}\n\nUser: ${message}` }
                ],
                temperature: 0.7
            })
        });

        if (!response.ok) {
            const errorData = await response.json();
            throw new Error(errorData.error?.message || 'API request failed');
        }

        const data = await response.json();
        const aiResponse = data.choices[0].message.content;

        // Check for document operation commands
        handleAIDocumentOperation(aiResponse);

        // Add AI response
        addMessage(aiResponse, 'ai');

    } catch (error) {
        console.error('Error:', error);
        showError('Error: ' + error.message);
        addMessage('Sorry, I had trouble processing your request. Please try again.', 'ai');
    } finally {
        showLoading(false);
    }
}

function getDocumentContext() {
    return new Promise((resolve) => {
        try {
            Word.getSelectedTextAsync((result) => {
                if (result.status === Office.AsyncResultStatus.Succeeded && result.value) {
                    resolve(`Selected: "${result.value.substring(0, 150)}..."`);
                } else {
                    Word.document.getWordLimitAsync((limitResult) => {
                        if (limitResult.status === Office.AsyncResultStatus.Succeeded) {
                            resolve(`Document has about ${limitResult.value} words available.`);
                        } else {
                            resolve('No document context available.');
                        }
                    });
                }
            });
        } catch (e) {
            resolve('Error getting document context.');
        }
    });
}

function handleAIDocumentOperation(aiResponse) {
    if (!aiResponse) return;

    // Pattern: [OPERATION:replace:"old text":"new text"]
    const replaceMatch = aiResponse.match(/\[OPERATION:replace:"([^"]*)":"([^"]*)"\]/);
    if (replaceMatch) {
        Word.insertTextAsync(replaceMatch[2], Word.InsertLocation.end, () => {
            addMessage(`Replaced text in document.`, 'ai');
        });
        return;
    }

    // Pattern: [OPERATION:insert:"text":position]
    const insertMatch = aiResponse.match(/\[OPERATION:insert:"([^"]*)":(\d+)\]/);
    if (insertMatch) {
        Word.insertTextAtPositionAsync(insertMatch[1], parseInt(insertMatch[2]), () => {
            addMessage(`Inserted text at position ${insertMatch[2]}.`, 'ai');
        });
        return;
    }

    // Pattern: [OPERATION:delete:"text"]
    const deleteMatch = aiResponse.match(/\[OPERATION:delete:"([^"]*)"\]/);
    if (deleteMatch) {
        // Simple deletion - we'll just inform the user
        addMessage(`Would delete: "${deleteMatch[1]}" from document.`, 'ai');
        return;
    }
}

function addMessage(content, type) {
    const container = document.getElementById('messages');
    const msgDiv = document.createElement('div');
    msgDiv.className = `message ${type}-message`;
    msgDiv.textContent = content;
    container.appendChild(msgDiv);
    container.scrollTop = container.scrollHeight;
}

function showLoading(show) {
    const loadingDiv = document.getElementById('loading');
    loadingDiv.style.display = show ? 'flex' : 'none';
}

function showError(message) {
    const banner = document.getElementById('errorBanner');
    const msgEl = document.getElementById('errorMessage');
    msgEl.textContent = message;
    banner.classList.add('visible');
    setTimeout(() => banner.classList.remove('visible'), 5000);
}

function promptForApiKey() {
    return new Promise((resolve) => {
        const modal = document.getElementById('apiKeyModal');
        const form = document.getElementById('apiKeyForm');
        const input = document.getElementById('apiKeyInput');
        const error = document.getElementById('apiKeyError');
        const toggle = document.getElementById('toggleApiKey');
        const cancel = document.getElementById('cancelApiKey');

        modal.classList.add('is-open');
        modal.setAttribute('aria-hidden', 'false');
        input.focus();

        const finish = (key) => {
            modal.classList.remove('is-open');
            modal.setAttribute('aria-hidden', 'true');
            form.removeEventListener('submit', onSubmit);
            cancel.removeEventListener('click', onCancel);
            toggle.removeEventListener('click', onToggle);
            modal.removeEventListener('keydown', onKeyDown);
            resolve(key);
        };

        const onSubmit = (event) => {
            event.preventDefault();
            const key = input.value.trim();
            if (!key) {
                error.textContent = 'Please enter your API key to continue.';
                input.focus();
                return;
            }
            finish(key);
        };

        const onCancel = () => finish(null);
        const onToggle = () => {
            const showKey = input.type === 'password';
            input.type = showKey ? 'text' : 'password';
            toggle.textContent = showKey ? 'Hide' : 'Show';
            toggle.setAttribute('aria-label', showKey ? 'Hide API key' : 'Show API key');
            input.focus();
        };
        const onKeyDown = (event) => {
            if (event.key === 'Escape') {
                event.preventDefault();
                finish(null);
            }
        };

        form.addEventListener('submit', onSubmit);
        cancel.addEventListener('click', onCancel);
        toggle.addEventListener('click', onToggle);
        modal.addEventListener('keydown', onKeyDown);
    });
}

function closeAddin() {
    if (Office && Office.context && Office.context.ui) {
        Office.context.ui.closeContainer();
    }
    window.close();
}
