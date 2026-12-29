import { Word } from '@word/word-types';

export async function getSelectedText() {
    try {
        const content = await Word.getSelectedTextAsync(Word.InsertLocation.start);
        return content;
    } catch (error) {
        console.error('Error getting selected text:', error);
        return null;
    }
}

export async function insertTextAtCursor(text) {
    try {
        await Word.insertTextAsync(text, Word.InsertLocation.end);
        return true;
    } catch (error) {
        console.error('Error inserting text:', error);
        return false;
    }
}

export async function insertTextAtPosition(position, text) {
    try {
        await Word.insertTextAtCursorAsync(text);
        return true;
    } catch (error) {
        console.error('Error inserting text at position:', error);
        return false;
    }
}

export async function getWholeDocument() {
    try {
        const body = Word.getSelectedWordRange();
        const text = body.getText();
        return text;
    } catch (error) {
        console.error('Error getting whole document:', error);
        return null;
    }
}

export async function replaceAllText(oldText, newText) {
    try {
        await Word.replaceAllAsync(oldText, newText, Word.ReplaceScope.entireDocument);
        return true;
    } catch (error) {
        console.error('Error replacing text:', error);
        return false;
    }
}