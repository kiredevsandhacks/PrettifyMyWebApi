(function () {
    const mainPanel = document.getElementsByClassName('mainPanel')[0];
    // apiUrl is the absolute url of the Web Api of this page, see prettifyWebApi.js
    const { chromeRuntimeUrl, apiUrl, recordId, editorType, documentName } = mainPanel.dataset;

    const languageLabels = { json: 'JSON', javascript: 'JavaScript', css: 'CSS', xml: 'XML', html: 'HTML' };
    const fileExtensions = { json: 'json', javascript: 'js', css: 'css', xml: 'xml', html: 'html' };

    // Creates an element. Children can be nodes or strings, null is skipped. Options: className, style, on (event handlers), and any other element property.
    function el(tag, options = {}, ...children) {
        const { className, style, on, ...properties } = options;
        const element = document.createElement(tag);

        if (className) {
            element.className = className;
        }
        if (style) {
            Object.assign(element.style, style);
        }
        for (const [eventName, handler] of Object.entries(on ?? {})) {
            element.addEventListener(eventName, handler);
        }

        element.append(...children.filter(child => child != null));
        Object.assign(element, properties);

        return element;
    }

    function setVisible(element, visible) {
        element.style.display = visible ? '' : 'none';
    }

    function sendJson(method, url, body) {
        return fetch(url, {
            method,
            headers: {
                'accept': 'application/json',
                'content-type': 'application/json',
                'OData-MaxVersion': '4.0',
                'OData-Version': '4.0',
                'If-Match': '*'
            },
            body: JSON.stringify(body)
        });
    }

    // ---------------------------------------------------------------------
    // What is edited: the definition of a flow, or the content of a web resource
    // ---------------------------------------------------------------------

    /*
     * Both give the editor:
     *   label: what is edited, e.g. 'flow'
     *   saveLabel: the text of the save button
     *   editTitle: the tooltip of the edit action in the header
     *   canRename: whether variables and actions can be renamed
     *   load(): the text to edit
     *   language: the language of the text, known once it is loaded
     *   fileName: the file name of a backup, known once it is loaded
     *   save(text): saves the text, returns the response
     *   publish(): publishes what was saved, returns the response. Only when saving does not publish by itself
     *   hasUnpublishedChanges(): whether what was saved differs from what is published
     */

    function createFlowDocument() {
        return {
            label: 'flow',
            saveLabel: 'Save Flow',
            editTitle: 'Edit the definition of this flow',
            canRename: true,
            language: 'json',
            fileName: (documentName || recordId) + '.json',
            load: async () => JSON.stringify(JSON.parse(mainPanel.dataset.content), null, 2),
            save: (text) => sendJson('PATCH', apiUrl + 'workflows(' + recordId + ')', { clientdata: text }),
        };
    }

    function createWebResourceDocument() {
        const rowUrl = apiUrl + 'webresourceset(' + recordId + ')';

        // the content is a base64 encoded file. The row of this page has the published content.
        let publishedContent = mainPanel.dataset.content;
        let savedContent = publishedContent;
        let encoding = null; // how the text of the file is encoded, it is saved the same way

        return {
            label: 'web resource',
            saveLabel: 'Save',
            editTitle: 'Edit the content of this web resource',
            canRename: false,
            language: null,
            fileName: null,

            async load() {
                // A save which is not published yet is not in the row of this page, only RetrieveUnpublished returns it.
                // Editing continues from what was saved, otherwise the next save would silently undo it.
                try {
                    const response = await fetch(rowUrl + '/Microsoft.Dynamics.CRM.RetrieveUnpublished()', { headers: { 'accept': 'application/json', 'Cache-Control': 'no-cache' } });

                    if (response.ok) {
                        savedContent = (await response.json()).content ?? '';
                    } else {
                        console.warn(`PrettifyMyWebApi: could not retrieve the unpublished content of this web resource, the published content is edited: ${response.status} - ${await response.text()}`);
                    }
                } catch (err) {
                    console.warn('PrettifyMyWebApi: could not retrieve the unpublished content of this web resource, the published content is edited', err);
                }

                const decoded = decodeText(savedContent);
                encoding = decoded.encoding;

                this.language = isJson(documentName, decoded.text) ? 'json' : mainPanel.dataset.language;

                // the name of a web resource can be a path, e.g. new_/scripts/account.js
                const baseName = documentName.split('/').pop() || recordId;
                this.fileName = /\.\w+$/.test(baseName) ? baseName : baseName + '.' + fileExtensions[this.language];

                return decoded.text;
            },

            async save(text) {
                const content = encodeText(text, encoding);
                const response = await sendJson('PATCH', rowUrl, { content });

                if (response.ok) {
                    savedContent = content;
                }

                return response;
            },

            async publish() {
                const contentToPublish = savedContent;
                const response = await sendJson('POST', apiUrl + 'PublishXml', {
                    ParameterXml: `<importexportxml><webresources><webresource>{${recordId}}</webresource></webresources></importexportxml>`
                });

                if (response.ok) {
                    publishedContent = contentToPublish;
                }

                return response;
            },

            hasUnpublishedChanges: () => savedContent !== publishedContent,
        };
    }

    // There is no web resource type for json, it is stored as a script or as data. So json is recognized by its name or its text.
    function isJson(name, text) {
        if (/\.json$/i.test(name)) {
            return true;
        }

        if (!/^\s*[{\[]/.test(text)) {
            return false;
        }

        try {
            JSON.parse(text);
            return true;
        } catch {
            return false;
        }
    }

    // ---------------------------------------------------------------------
    // Text encoding of a web resource
    // ---------------------------------------------------------------------

    const byteOrderMarks = [
        { encoding: 'utf-8', bom: [0xef, 0xbb, 0xbf] },
        { encoding: 'utf-16le', bom: [0xff, 0xfe] },
        { encoding: 'utf-16be', bom: [0xfe, 0xff] },
    ];

    // The text of a base64 encoded file, and how it is encoded: utf-8, or utf-16 when it starts with that byte order mark.
    // Throws when the file is not text in that encoding, so saving can never garble it.
    function decodeText(base64) {
        const binary = atob(base64);
        const bytes = new Uint8Array(binary.length);

        for (let i = 0; i < binary.length; i++) {
            bytes[i] = binary.charCodeAt(i);
        }

        const mark = byteOrderMarks.find(m => m.bom.every((byte, i) => bytes[i] === byte));
        const encoding = { name: mark?.encoding ?? 'utf-8', bom: mark?.bom ?? [] };

        let text;
        try {
            // fatal: fail instead of replacing what cannot be decoded. ignoreBOM: the mark is cut off here, anything after it is text
            text = new TextDecoder(encoding.name, { fatal: true, ignoreBOM: true }).decode(bytes.subarray(encoding.bom.length));
        } catch {
            text = null;
        }

        // a null character is not text either, e.g. utf-16 without a byte order mark
        if (text == null || text.includes('\0')) {
            throw new Error('The content of this web resource is not utf-8 text (or utf-16 text with a byte order mark), so it cannot be edited here');
        }

        return { text, encoding };
    }

    // the opposite of decodeText
    function encodeText(text, encoding) {
        let textBytes;

        if (encoding.name === 'utf-8') {
            textBytes = new TextEncoder().encode(text);
        } else {
            textBytes = new Uint8Array(text.length * 2);
            const view = new DataView(textBytes.buffer);

            for (let i = 0; i < text.length; i++) {
                view.setUint16(i * 2, text.charCodeAt(i), encoding.name === 'utf-16le');
            }
        }

        const bytes = new Uint8Array(encoding.bom.length + textBytes.length);
        bytes.set(encoding.bom);
        bytes.set(textBytes, encoding.bom.length);

        // in chunks, a large file has too many bytes to pass as arguments at once
        const chunkSize = 0x8000;
        let binary = '';

        for (let i = 0; i < bytes.length; i += chunkSize) {
            binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
        }

        return btoa(binary);
    }

    // ---------------------------------------------------------------------
    // Xml
    // ---------------------------------------------------------------------

    // Monaco formats and checks json, javascript, css and html by itself. Xml is only highlighted, so it is formatted and checked here.

    const xmlWhitespace = /[ \t\r\n]+/g;
    const xmlWhitespaceOnly = /^[ \t\r\n]*$/;

    // a comment, a CDATA section, a processing instruction (or the xml declaration), a doctype, a tag, or text
    const xmlTokenPattern = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<!DOCTYPE[^\[>]*(?:\[[\s\S]*?\]\s*)?>|<(?:[^>"']|"[^"]*"|'[^']*')*>|[^<]+/g;

    // The first error of xml which is not well-formed: { line, column, message }. Null when it is well-formed (or empty).
    function findXmlError(text) {
        if (xmlWhitespaceOnly.test(text)) {
            return null;
        }

        const xmlDocument = new DOMParser().parseFromString(text, 'application/xml');
        const errorNode = xmlDocument.getElementsByTagNameNS('http://www.w3.org/1999/xhtml', 'parsererror')[0];

        if (!errorNode) {
            return null;
        }

        // the error is in a div between two headings, e.g. 'error on line 3 at column 8: Opening and ending tag mismatch: a line 3 and b'
        const errorText = (errorNode.querySelector('div') ?? errorNode).textContent.trim();
        const match = /error on line (\d+) at column (\d+): (.*)/.exec(errorText);

        return match
            ? { line: Number(match[1]), column: Number(match[2]), message: match[3].trim() }
            : { line: 1, column: 1, message: errorText };
    }

    /*
     * Indents well-formed xml: every element, comment and processing instruction on its own line.
     * Only whitespace between those is changed, because whitespace inside text can be meaningful:
     * an element with text (or CDATA, or xml:space="preserve") is kept as it is, including everything inside it.
     * Returns the text as it was when it has something that is not understood here.
     */
    function formatXml(text, indent, eol) {
        const tokens = text.match(xmlTokenPattern) ?? [];

        if (tokens.join('') !== text) {
            return text;
        }

        const isText = token => !token.startsWith('<');
        const isOpenTag = token => /^<[^!?\/]/.test(token) && !token.endsWith('/>');
        const isCloseTag = token => token.startsWith('</');

        // the index of the close tag of every open tag
        const closeIndexes = [];
        const openIndexes = [];

        for (let i = 0; i < tokens.length; i++) {
            if (isOpenTag(tokens[i])) {
                openIndexes.push(i);
            } else if (isCloseTag(tokens[i])) {
                if (openIndexes.length === 0) {
                    return text;
                }
                closeIndexes[openIndexes.pop()] = i;
            }
        }

        if (openIndexes.length > 0) {
            return text;
        }

        // true for an element which only has other elements, comments and processing instructions in it, those get their own lines
        function hasOnlyNodes(openIndex) {
            if (/\sxml:space\s*=\s*["']preserve["']/.test(tokens[openIndex])) {
                return false;
            }

            let hasNodes = false;

            for (let i = openIndex + 1; i < closeIndexes[openIndex]; i++) {
                const token = tokens[i];

                if (isText(token) ? !xmlWhitespaceOnly.test(token) : token.startsWith('<![CDATA[')) {
                    return false;
                }

                if (!isText(token)) {
                    hasNodes = true;
                }

                if (isOpenTag(token)) {
                    i = closeIndexes[i]; // what is inside a child is up to that child
                }
            }

            return hasNodes;
        }

        const lines = [];

        function formatNodes(from, to, depth) {
            for (let i = from; i < to; i++) {
                const token = tokens[i];

                if (isText(token) && xmlWhitespaceOnly.test(token)) {
                    continue; // the whitespace between nodes is replaced by the indentation
                }

                if (!isOpenTag(token)) {
                    lines.push(indent.repeat(depth) + token);
                    continue;
                }

                const closeIndex = closeIndexes[i];

                if (hasOnlyNodes(i)) {
                    lines.push(indent.repeat(depth) + token);
                    formatNodes(i + 1, closeIndex, depth + 1);
                    lines.push(indent.repeat(depth) + tokens[closeIndex]);
                } else {
                    lines.push(indent.repeat(depth) + tokens.slice(i, closeIndex + 1).join(''));
                }

                i = closeIndex;
            }
        }

        formatNodes(0, tokens.length, 0);

        // a file which ends with a line break keeps one
        const formatted = lines.join(eol) + (/\n[ \t\r]*$/.test(text) ? eol : '');

        // formatting only ever changes whitespace, never the xml itself
        if (formatted.replace(xmlWhitespace, '') !== text.replace(xmlWhitespace, '')) {
            console.warn('PrettifyMyWebApi: formatting this xml would change more than its whitespace, so it is left as it is');
            return text;
        }

        return formatted;
    }

    // shows the first error of xml which is not well-formed in the editor, like monaco does for the other languages
    function validateXml(model) {
        const error = findXmlError(model.getValue());
        const markers = [];

        if (error) {
            const line = Math.min(Math.max(error.line, 1), model.getLineCount());

            markers.push({
                severity: monaco.MarkerSeverity.Error,
                message: error.message,
                startLineNumber: line,
                startColumn: 1,
                endLineNumber: line,
                endColumn: model.getLineMaxColumn(line)
            });
        }

        monaco.editor.setModelMarkers(model, 'xml', markers);
    }

    function registerXmlSupport() {
        monaco.languages.registerDocumentFormattingEditProvider('xml', {
            provideDocumentFormattingEdits(model, options) {
                const text = model.getValue();
                const error = findXmlError(text);

                if (error) {
                    alert(`This XML is not well-formed, so it cannot be prettified. Line ${error.line}: ${error.message}`);
                    return [];
                }

                const formatted = formatXml(text, options.insertSpaces ? ' '.repeat(options.tabSize) : '\t', model.getEOL());

                return formatted === text ? [] : [{ range: model.getFullModelRange(), text: formatted }];
            }
        });

        const validationDelayMs = 500;

        // must be registered before the editors are created, so it sees their models
        monaco.editor.onDidCreateModel((model) => {
            if (model.getLanguageId() !== 'xml') {
                return;
            }

            let timeout = null;

            validateXml(model);
            model.onDidChangeContent(() => {
                clearTimeout(timeout);
                timeout = setTimeout(() => validateXml(model), validationDelayMs);
            });
        });
    }

    // ---------------------------------------------------------------------
    // Editor
    // ---------------------------------------------------------------------

    const editorDocument = editorType === 'webresource' ? createWebResourceDocument() : createFlowDocument();

    const regularEditorContainer = el('div', { id: 'regularEditorContainer', className: 'monacoContainer' });
    const diffEditorContainer = el('div', { id: 'diffEditorContainer', className: 'monacoContainer', style: { display: 'none' } });

    const showDifferenceInput = el('input', { type: 'checkbox', id: 'showDifferenceInput', className: 'showDifferenceInput' });
    const prettifyButton = el('button', { type: 'button' }, 'Prettify');
    const renameThingsButton = editorDocument.canRename ? el('button', { type: 'button' }, 'Rename variable/action') : null;
    const renameTextButton = el('button', { type: 'button' }, 'Find & Replace');
    const backupButton = el('button', { type: 'button' }, 'Create backup');
    const saveButton = el('button', { type: 'button' }, editorDocument.saveLabel);
    const saveAndPublishButton = editorDocument.publish ? el('button', { type: 'button' }, 'Save and publish') : null;
    const cancelEditButton = el('button', { type: 'button' }, 'Close editor');
    const unpublishedNote = el('span', {
        className: 'muted',
        title: `What was saved is not published yet. The editor shows what was saved, the ${editorDocument.label} itself still has the published content.`,
        style: { display: 'none' }
    }, 'Has unpublished changes');

    const container = el('section', { className: 'monacoContainer', style: { display: 'none' } },
        regularEditorContainer,
        diffEditorContainer,
        el('div', { className: 'monacoActions' },
            el('label', { className: 'monacoLabel', htmlFor: 'showDifferenceInput' }, 'Show differences'),
            showDifferenceInput,
            prettifyButton,
            renameThingsButton,
            renameTextButton,
            backupButton,
            saveButton,
            saveAndPublishButton,
            cancelEditButton,
            unpublishedNote));

    document.body.appendChild(container);

    // the edit action in the header, disabled until the editor has loaded
    const editLink = document.querySelector('.monacoEditLink');

    let regularEditor = null;
    let diffEditor = null;
    let editMode = 'regular';
    let originalValue = null; // what was loaded or saved last

    function getTheme() {
        return window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'vs-dark' : 'vs';
    }

    function createRegularEditor(value) {
        regularEditor = monaco.editor.create(regularEditorContainer, {
            value: value,
            language: editorDocument.language,
            automaticLayout: true,
            theme: getTheme()
        });

        window.regularEditor = regularEditor;
    }

    function createDiffEditor(original) {
        diffEditor = monaco.editor.createDiffEditor(diffEditorContainer, {
            automaticLayout: true,
            renderSideBySide: true,
            theme: getTheme()
        });
        diffEditor.setModel({
            original: monaco.editor.createModel(original, editorDocument.language),
            modified: monaco.editor.createModel(original, editorDocument.language),
        });

        window.diffEditor = diffEditor;
    }

    // the editor the user is currently typing in
    function getActiveEditor() {
        if (editMode === 'regular') {
            return regularEditor;
        } else if (editMode === 'diff') {
            return diffEditor.getModifiedEditor();
        }

        const err = 'Invalid editmode. Should not happen.';
        alert(err);
        throw err;
    }

    function getEditorValue() {
        return getActiveEditor().getModel().getValue();
    }

    function setEditorValue(value) {
        getActiveEditor().getModel().setValue(value);
    }

    function runEditorAction(actionId) {
        getActiveEditor().getAction(actionId).run();
    }

    function downloadFile(name, text) {
        const link = el('a', {
            href: 'data:text/plain;charset=utf-8,' + encodeURIComponent(text),
            download: name,
            style: { display: 'none' }
        });

        document.body.appendChild(link);
        link.click();
        link.remove();
    }

    async function alertErrorResponse(response, prefix = '') {
        const errorText = await response.text();
        console.error(`${prefix}${response.status} - ${errorText}`);
        window.alert(`${prefix}${response.status} - ${errorText}`);
    }

    // saves the text, and publishes it afterwards when asked to
    async function commitSave(text, publish) {
        const saveButtons = [saveButton, saveAndPublishButton].filter(Boolean);
        const activeButton = publish ? saveAndPublishButton : saveButton;
        const originalButtonText = activeButton.textContent;

        saveButtons.forEach(button => button.disabled = true);
        activeButton.textContent = 'Saving...';

        try {
            const saveResponse = await editorDocument.save(text);

            if (!saveResponse.ok) {
                await alertErrorResponse(saveResponse);
                return;
            }

            originalValue = text;
            diffEditor.getModel().original.setValue(text);

            if (!publish) {
                alert('Changes saved!');
                return;
            }

            activeButton.textContent = 'Publishing...';

            const publishResponse = await editorDocument.publish();

            if (publishResponse.ok) {
                alert('Changes saved and published!');
            } else {
                await alertErrorResponse(publishResponse, 'The changes were saved, but publishing them failed: ');
            }
        } catch (err) {
            // e.g. no connection
            console.error(err);
            alert(err?.message ?? String(err));
        } finally {
            saveButtons.forEach(button => button.disabled = false);
            activeButton.textContent = originalButtonText;
            showUnpublishedNote();
        }
    }

    function showUnpublishedNote() {
        setVisible(unpublishedNote, editorDocument.hasUnpublishedChanges?.() === true);
    }

    function toggleDiffMode() {
        // carry the current value over to the editor that is about to be shown
        const value = getEditorValue();

        editMode = showDifferenceInput.checked ? 'diff' : 'regular';
        setEditorValue(value);

        setVisible(regularEditorContainer, editMode === 'regular');
        setVisible(diffEditorContainer, editMode === 'diff');
    }

    function renameSelection() {
        const activeEditor = getActiveEditor();
        let selection = activeEditor.getModel().getValueInRange(activeEditor.getSelection());

        if (selection == null || selection === '') {
            alert('To use this method, first select the action or variable name to replace in the editor.');
            return;
        }

        selection = selection.replaceAll("'", '').replaceAll('"', '');

        const newName = prompt('Please enter a new name for : ' + selection, selection);
        if (newName != null && newName !== '') {
            const newValue = getEditorValue()
                .replaceAll(`'${selection}'`, `'${newName}'`)
                .replaceAll(`"${selection}"`, `"${newName}"`);

            setEditorValue(newValue);
        }
    }

    function openEditor() {
        setVisible(container, true);

        for (const panel of document.getElementsByClassName('panel')) {
            panel.style.display = 'none';
        }
    }

    function loadMonaco() {
        require.config({ paths: { vs: chromeRuntimeUrl + 'libs/monaco' } });

        return new Promise((resolve, reject) => require(['vs/editor/editor.main'], resolve, reject));
    }

    function initEditor(text) {
        originalValue = text;

        monaco.languages.json.jsonDefaults.setDiagnosticsOptions({
            validate: true,
            schemas: [
                {
                    fileMatch: ['*'],
                    schema: {}
                }
            ]
        });

        // Syntax errors only. The hints of monaco (e.g. an unused variable) need the whole script to be analyzed after every change,
        // and its workers run in the thread of this page (a page cannot start a worker of an extension), where that freezes a large script.
        monaco.languages.typescript.javascriptDefaults.setDiagnosticsOptions({
            noSemanticValidation: true,
            noSyntaxValidation: false,
            noSuggestionDiagnostics: true
        });

        if (editorDocument.language === 'xml') {
            registerXmlSupport();
        }

        createRegularEditor(originalValue);
        createDiffEditor(originalValue);

        prettifyButton.textContent = 'Prettify ' + languageLabels[editorDocument.language];
        showUnpublishedNote();

        showDifferenceInput.addEventListener('change', toggleDiffMode);
        prettifyButton.addEventListener('click', () => runEditorAction('editor.action.formatDocument'));
        renameTextButton.addEventListener('click', () => runEditorAction('editor.action.startFindReplaceAction'));
        renameThingsButton?.addEventListener('click', renameSelection);
        backupButton.addEventListener('click', () => downloadFile(editorDocument.fileName, originalValue));

        saveButton.addEventListener('click', async () => {
            if (confirm(`Save this ${editorDocument.label}?`)) {
                await commitSave(getEditorValue(), false);
            }
        });

        saveAndPublishButton?.addEventListener('click', async () => {
            if (confirm(`Save and publish this ${editorDocument.label}?`)) {
                await commitSave(getEditorValue(), true);
            }
        });

        // monaco throws up when re-initializing so just reload
        // also, reloading makes sure we don't end up with invalid content or anything
        cancelEditButton.addEventListener('click', () => window.location.reload());

        editLink.addEventListener('click', openEditor);
        editLink.classList.remove('disabled');
        editLink.title = editorDocument.editTitle;
    }

    // the text is loaded first: when it cannot be edited, monaco is not needed
    editorDocument.load()
        .then(text => loadMonaco().then(() => initEditor(text)))
        .catch((err) => {
            // the edit action stays disabled, and says why
            console.error(err);
            editLink.title = err?.message ?? String(err);
        });
})()
