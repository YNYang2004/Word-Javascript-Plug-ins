/* global document, Office, Word */

Office.onReady((info) => {
    if (info.host === Office.HostType.Word) {
        // Space Fixer Buttons
        document.getElementById("addSpacingBtn").onclick = () => runSpaceFixer("add");
        document.getElementById("removeSpacingBtn").onclick = () => runSpaceFixer("remove");
        
        // Chem Formatter Button
        document.getElementById("formatChemBtn").onclick = formatChemicalFormula;
    }
});

/** 
 * Feature 1: CN/EN Space Fixer
 * Uses Regex to process the selected text string.
 */
async function runSpaceFixer(mode) {
    try {
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.load("text");
            await context.sync();

            const originalText = selection.text;
            if (!originalText) {
                showMessage("Please select some text first!", "orange");
                return;
            }

            let processedText = "";
            if (mode === "add") {
                // Regex: Add space between Chinese and Alphanumeric
                processedText = originalText
                    .replace(/([\u4e00-\u9fa5])([a-zA-Z0-9])/g, '$1 $2')
                    .replace(/([a-zA-Z0-9])([\u4e00-\u9fa5])/g, '$1 $2');
                showMessage("Spaces added successfully!", "green");
            } else {
                // Regex: Remove spaces between Chinese and Alphanumeric
                processedText = originalText
                    .replace(/([\u4e00-\u9fa5])\s+([a-zA-Z0-9])/g, '$1$2')
                    .replace(/([a-zA-Z0-9])\s+([\u4e00-\u9fa5])/g, '$1$2');
                showMessage("Spaces removed successfully!", "green");
            }

            selection.insertText(processedText, Word.InsertLocation.replace);
            await context.sync();
        });
    } catch (error) {
        showMessage("Error: " + error.message, "red");
    }
}

/** 
 * Feature 2: Chemical Formula Formatter
 * Uses Word's search engine to find and subscript numbers.
 */
async function formatChemicalFormula() {
    try {
        await Word.run(async (context) => {
            const range = context.document.getSelection();

            // Search for "Letter+Digits" or "RightParen+Digits"
            const fragmentsLetter = range.search("[A-Za-z][0-9]{1,}", { matchWildcards: true });
            const fragmentsParen = range.search("\\)[0-9]{1,}", { matchWildcards: true });

            fragmentsLetter.load("items");
            fragmentsParen.load("items");
            await context.sync();

            const allFragments = fragmentsLetter.items.concat(fragmentsParen.items);
            if (allFragments.length === 0) {
                showMessage("No chemical formulas found in selection.", "orange");
                return;
            }

            const digitGroups = [];
            allFragments.forEach(f => {
                const d = f.search("[0-9]{1,}", { matchWildcards: true });
                d.load("items");
                digitGroups.push(d);
            });

            await context.sync();

            digitGroups.forEach(group => {
                if (group.items.length > 0) {
                    group.items[0].font.subscript = true;
                }
            });

            await context.sync();
            showMessage("Chemical subscripts formatted!", "green");
        });
    } catch (error) {
        showMessage("Subscript error: " + error.message, "red");
    }
}

/**
 * Helper: UI Status Message
 */
function showMessage(msg, color) {
    const messageEl = document.getElementById("message");
    if (messageEl) {
        messageEl.textContent = msg;
        messageEl.style.color = color;
    }
}