(async function () {
    // #p: prettify, #pf: a flow from Power Automate, #pr: related rows, #pq: rows with find open
    if (!['#p', '#pf', '#pr', '#pq'].includes(window.location.hash)) {
        return;
    }

    // ---------------------------------------------------------------------
    // Constants
    // ---------------------------------------------------------------------

    const formattedValueType = '@OData.Community.Display.V1.FormattedValue';
    const navigationPropertyType = '@Microsoft.Dynamics.CRM.associatednavigationproperty';
    const lookupType = '@Microsoft.Dynamics.CRM.lookuplogicalname';
    const metaDataKey = '@Microsoft.Dynamics.CRM.globalmetadataversion';
    const contextKey = '@odata.context';
    const etagKey = '@odata.etag';
    const totalRecordCountKey = '@Microsoft.Dynamics.CRM.totalrecordcount';
    const totalRecordCountLimitExceededKey = '@Microsoft.Dynamics.CRM.totalrecordcountlimitexceeded';
    const odataCountKey = '@odata.count';
    const nextLinkKey = '@odata.nextLink';
    const pagingCookieKey = '@Microsoft.Dynamics.CRM.fetchxmlpagingcookie'; // the next page of a FetchXML query
    const moreRecordsKey = '@Microsoft.Dynamics.CRM.morerecords';

    const annotationTypes = [formattedValueType, navigationPropertyType, lookupType];
    const hiddenKeys = [contextKey, metaDataKey, etagKey];
    const hiddenCollectionKeys = [...hiddenKeys, totalRecordCountKey, totalRecordCountLimitExceededKey, pagingCookieKey, moreRecordsKey];

    const emptyGuid = '00000000-0000-0000-0000-000000000000';
    const guidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

    // row search in the lookup and impersonation inputs
    const maxSearchResults = 8; // keep it small to prevent overloading the database
    const searchDelayMs = 300;
    const settingsStorageKey = 'pfwaSettings';
    const impersonationDocsUrl = 'https://learn.microsoft.com/en-us/power-apps/developer/data-platform/webapi/impersonate-another-user-web-api#how-to-impersonate-a-user';

    const odataJsonHeaders = {
        'accept': 'application/json',
        'content-type': 'application/json',
        'OData-MaxVersion': '4.0',
        'OData-Version': '4.0',
    };


    // maps Dataverse attribute types to the data type of a plain text input
    const textInputTypes = {
        String: 'string',
        EntityName: 'string',
        Memo: 'memo',
        Integer: 'int',
        Decimal: 'decimal',
        Money: 'money',
        Double: 'float',
        DateTime: 'datetime',
        Uniqueidentifier: 'uid',
    };

    const relationshipFilterFields = {
        manyToMany: ['Entity1LogicalName', 'Entity2LogicalName', 'IntersectEntityName', 'Entity1IntersectAttribute', 'Entity2IntersectAttribute', 'Entity1NavigationPropertyName', 'Entity2NavigationPropertyName', 'SchemaName'],
        oneToMany: ['ReferencedAttribute', 'ReferencedEntity', 'ReferencingAttribute', 'ReferencingEntity', 'ReferencedEntityNavigationPropertyName', 'ReferencingEntityNavigationPropertyName', 'SchemaName'],
    };

    // The Web Api is on the origin of this page (protocol, host and port, for on-prem). Online and on-prem with IFD,
    // the path starts with /api/data/. On-prem without IFD, it starts with the organization, e.g. /contoso/api/data/.
    // The organization is the only segment that can come before /api/data/, and which characters it may contain is not
    // documented, so anything but a slash is accepted.
    const apiPathMatch = /^(\/[^\/]+)?\/api\/data\/v\d+\.\d+\//.exec(window.location.pathname);

    if (apiPathMatch == null) {
        alert('It seems you are not viewing a form or the dataverse odata web api. If you think this is an error, please contact the author of the extension and he will fix it asap.');
        return;
    }

    // All requests and links are built on these absolute urls, so they always stay on the origin of this page.
    // e.g. https://contoso.crm4.dynamics.com/api/data/v9.2/ or, on-prem, https://my-env:1234/contoso/api/data/v9.1/
    const apiUrl = window.location.origin + apiPathMatch[0];

    // the forms and views of this environment, e.g. https://contoso.crm4.dynamics.com/ or https://my-env:1234/contoso/
    const appUrl = window.location.origin + (apiPathMatch[1] ?? '') + '/';

    // the path of this page after apiUrl, e.g. accounts(id)/contact_customer_accounts
    const resourcePath = window.location.pathname.slice(apiPathMatch[0].length);

    // true for an absolute url on the origin of this page
    function isOnThisOrigin(url) {
        try {
            return new URL(url).origin === window.location.origin;
        } catch {
            return false;
        }
    }

    // ---------------------------------------------------------------------
    // State
    // ---------------------------------------------------------------------

    const state = {
        mode: 'read', // 'read' | 'update' | 'create'
        originalRecord: null, // untouched copy of the response of the main panel
        currentPluralName: null,
        originalPluralName: null, // the plural name of the parent row when browsing a many to one relationship
        isManyToOneContext: false,
        titleSet: false,
        copyBusy: false,
        foundNavigationProperties: [],
        mainView: null,
        find: null, // the query find edits, see createFind
        findSlot: null, // where find is rendered, above the rows
        findRequest: null,
        findProblems: null,
        updatePageActions: null, // sets the actions in the header, which change when find opens or closes
        lastCollection: null, // the rows of the page, to show them in another layout
        lastCollectionPluralName: null,
    };

    const memoizedCalls = {};

    // A user facing validation error. Shown as an alert, after which the edit controls are reset.
    class UserError extends Error { }

    // ---------------------------------------------------------------------
    // DOM helpers
    // ---------------------------------------------------------------------

    // Creates an element. Children can be nodes, strings (become text nodes), arrays, or null/false (skipped).
    // Options: className, dataset, style, on (event handlers), and any other element property.
    function el(tag, options = {}, ...children) {
        const { className, dataset, style, on, ...properties } = options;
        const element = document.createElement(tag);

        if (className) {
            element.className = className;
        }
        if (dataset) {
            Object.assign(element.dataset, dataset);
        }
        if (style) {
            Object.assign(element.style, style);
        }
        for (const [eventName, handler] of Object.entries(on ?? {})) {
            element.addEventListener(eventName, handler);
        }

        appendChildren(element, children);

        // assign properties after the children, so that select.value can match the appended options
        Object.assign(element, properties);

        return element;
    }

    function appendChildren(parent, children) {
        for (const child of children.flat(Infinity)) {
            if (child != null && child !== false) {
                parent.append(child);
            }
        }
        return parent;
    }

    function setVisible(element, visible) {
        element.classList.toggle('pfwa-hidden', !visible);
    }

    // An action which runs onClick when clicked. While onClick runs, the action is busy: it stays in place,
    // greyed out, and ignores clicks. Actions never hide themselves, so a double click can't land on
    // another action that moved under the cursor. An action can also be disabled for longer, e.g. while saving.
    function actionLink(text, onClick, className) {
        const link = el('a', {
            className,
            href: '#',
            on: {
                click: async (e) => {
                    e.preventDefault();

                    if (link.classList.contains('busy') || link.classList.contains('disabled')) {
                        return;
                    }

                    link.classList.add('busy');

                    try {
                        await onClick(e);
                    } finally {
                        link.classList.remove('busy');
                    }
                }
            }
        }, text);

        return link;
    }

    /*
     * Layout rule: an action sits on the line of the thing it acts on.
     * - actions on a row (or lookup) are the first line inside its braces: '{' / 'new tab · form' / 'key: value' / '}'
     * - actions on the page are in the header, the sticky line at the top of a panel
     * The data itself is only 'key: value'.
     */

    // secondary text, e.g. the row count in the header
    function createMuted(text) {
        return el('span', { className: 'muted' }, text);
    }

    // the actions on a row, as the first line inside its braces, e.g. 'new tab · form · preview'
    function createActionRow(actions, extraClass) {
        const visibleActions = actions.filter(Boolean);
        return visibleActions.length === 0 ? null : el('div', { className: ['pfwa-row', 'actionRow', 'actions', extraClass].filter(Boolean).join(' ') }, visibleActions);
    }

    // actions after a value on the same line, e.g. a solutionid's 'new tab'
    function createInlineActions(actions) {
        return el('span', { className: 'inlineActions actions' }, actions);
    }

    // The sticky line at the top of a panel: what is shown on the left, the actions on the page on the right.
    // The read parts are shown normally, the edit parts while editing (see .readOnly and .editOnly).
    // While editing, the edit options and the changes to commit are shown below the line.
    function createHeader() {
        const header = {
            readContext: el('span', { className: 'headerContext readOnly' }),
            editContext: el('span', { className: 'headerContext editOnly' }),
            readActions: el('span', { className: 'headerActions actions readOnly' }),
            editActions: el('span', { className: 'headerActions actions editOnly' }),
            editBody: el('div', { className: 'headerBody editOnly' }), // below the line: the edit options and the changes to commit
        };

        header.element = el('div', { className: 'pfwa-toolbar' }, header.readContext, header.editContext, header.readActions, header.editActions, header.editBody);

        return header;
    }

    function setActions(container, actions) {
        container.replaceChildren(...actions.filter(Boolean));
    }

    // a row of the json-like output, e.g. 'key: value'. Pass null as key for array items.
    // The key can be a string or a node, e.g. a copyable key.
    function createRow(key, ...content) {
        const keyNodes = key == null ? null : [typeof key === 'string' ? el('span', { className: 'keySpan' }, key) : key, ': '];
        return el('div', { className: 'pfwa-row' }, keyNodes, content);
    }

    // an indented block of rows, e.g. the contents of an object
    function createBlock(rows) {
        return el('div', { className: 'pfwa-block' }, rows);
    }


    // ---------------------------------------------------------------------
    // Web Api
    // ---------------------------------------------------------------------

    // GET request for json. With memoize, a successful response is remembered for as long as the page is open.
    // The request itself is remembered while it runs, so identical requests made at the same time are sent once.
    function odataFetch(url, memoize) {
        if (memoize && memoizedCalls.hasOwnProperty(url)) {
            return memoizedCalls[url];
        }

        const request = (async () => {
            const response = await fetch(url, { headers: { 'Prefer': 'odata.include-annotations="*"', 'Cache-Control': 'no-cache' } });
            const responseJson = await response.json();

            // a failed response is not remembered, so the request is retried the next time
            if (memoize && !response.ok) {
                delete memoizedCalls[url];
            }

            return responseJson;
        })();

        if (memoize) {
            memoizedCalls[url] = request;
            request.catch(() => delete memoizedCalls[url]);
        }

        return request;
    }

    async function alertErrorResponse(response) {
        const errorText = await response.text();
        console.error(`${response.status} - ${errorText}`);
        window.alert(`${response.status} - ${errorText}`);
    }

    // returns true when the request succeeded, alerts the error otherwise
    async function sendRequest(url, method, body) {
        const options = { method };

        if (body !== undefined) {
            options.headers = { ...odataJsonHeaders, 'If-Match': '*' };
            options.body = JSON.stringify(body);
        }

        const response = await fetch(url, options);

        if (!response.ok) {
            await alertErrorResponse(response);
            return false;
        }
        return true;
    }

    // ---------------------------------------------------------------------
    // Metadata
    // ---------------------------------------------------------------------

    // Table definitions are loaded lazily: a filtered query per table when its primary attributes are needed,
    // and the list of all table names only when a name mapping is needed that is not known yet.

    const retrievedEntityDefinitions = []; // definitions retrieved by the filtered queries

    // filterProperty: LogicalName or EntitySetName
    async function retrieveEntityDefinition(filterProperty, value) {
        const json = await odataFetch(`${apiUrl}EntityDefinitions?$select=LogicalName,EntitySetName,PrimaryIdAttribute,PrimaryNameAttribute&$filter=(${filterProperty} eq '${value}')`, true);
        const entity = json.value?.[0];

        if (entity && !retrievedEntityDefinitions.includes(entity)) {
            retrievedEntityDefinitions.push(entity);
        }

        return entity;
    }

    function findEntityByLogicalName(logicalName) {
        return retrieveEntityDefinition('LogicalName', logicalName);
    }

    function findEntityByPluralName(pluralName) {
        return retrieveEntityDefinition('EntitySetName', pluralName);
    }

    // LogicalName and EntitySetName of all tables
    async function retrieveAllTableNames() {
        const json = await odataFetch(apiUrl + 'EntityDefinitions?$select=EntitySetName,LogicalName', true);

        return json.value ?? [];
    }

    // finds the table by one of its names, without a request when its definition was retrieved before
    async function findTableName(nameProperty, value) {
        return retrievedEntityDefinitions.find(e => e[nameProperty] === value)
            ?? (await retrieveAllTableNames()).find(e => e[nameProperty] === value);
    }

    async function retrievePluralName(logicalName) {
        return (await findTableName('LogicalName', logicalName))?.EntitySetName;
    }

    async function retrieveLogicalName(pluralName) {
        return (await findTableName('EntitySetName', pluralName))?.LogicalName;
    }

    // returns an empty object when the plural name does not belong to a table, e.g. for sdk messages
    async function retrieveEntityInfo(pluralName) {
        const entity = await findEntityByPluralName(pluralName);

        if (entity == null) {
            return {};
        }

        return {
            logicalName: entity.LogicalName,
            primaryIdAttribute: entity.PrimaryIdAttribute,
            primaryNameAttribute: entity.PrimaryNameAttribute
        };
    }

    // the rows of a metadata response. Throws the error of Dataverse when the request failed, e.g. a missing privilege
    function readMetadataRows(json) {
        if (json.error) {
            throw new Error(json.error.message);
        }

        return json.value;
    }

    // validityProperty: IsValidForUpdate, IsValidForCreate
    async function retrieveAttributes(logicalName, validityProperty) {
        const json = await odataFetch(`${apiUrl}EntityDefinitions(LogicalName='${logicalName}')/Attributes?$filter=${validityProperty} eq true`, true);

        return readMetadataRows(json);
    }

    // metadataType: PicklistAttributeMetadata, MultiSelectPicklistAttributeMetadata, StateAttributeMetadata, etc.
    async function retrieveOptionSetAttributes(logicalName, metadataType) {
        const json = await odataFetch(`${apiUrl}EntityDefinitions(LogicalName='${logicalName}')/Attributes/Microsoft.Dynamics.CRM.${metadataType}?$select=LogicalName&$expand=OptionSet,GlobalOptionSet`, true);

        return readMetadataRows(json);
    }

    // the columns a row search can filter on with contains() (primary name column first),
    // and whether the results can be ordered by modifiedon
    async function retrieveSearchMetadata(logicalName) {
        const [entity, json] = await Promise.all([
            findEntityByLogicalName(logicalName),
            odataFetch(`${apiUrl}EntityDefinitions(LogicalName='${logicalName}')/Attributes?$select=LogicalName,AttributeType,AttributeOf,IsValidForAdvancedFind`, true)
        ]);

        const attributes = readMetadataRows(json) ?? []; // throws when the request failed, so it is retried
        const primaryName = entity?.PrimaryNameAttribute;

        // AttributeOf is set for helper columns like 'owneridname', those cannot be filtered on
        const otherColumns = attributes
            .filter(a => (a.AttributeType === 'String' || a.AttributeType === 'Memo') && a.AttributeOf == null && a.IsValidForAdvancedFind?.Value && a.LogicalName !== primaryName)
            .map(a => a.LogicalName)
            .sort();

        return {
            entity,
            primaryName,
            searchColumns: primaryName ? [primaryName, ...otherColumns] : otherColumns,
            hasModifiedOn: attributes.some(a => a.LogicalName === 'modifiedon')
        };
    }

    async function retrieveEditableAttributes(logicalName, isCreateMode) {
        const updateableAttributes = await retrieveAttributes(logicalName, 'IsValidForUpdate');

        if (!isCreateMode) {
            return updateableAttributes;
        }

        const creatableAttributes = [...await retrieveAttributes(logicalName, 'IsValidForCreate')];

        // the statecode is creatable but not listed as such, so add it 'manually'
        const stateCodeAttribute = updateableAttributes.find(a => a.LogicalName === 'statecode');
        if (stateCodeAttribute != null && !creatableAttributes.some(a => a.LogicalName === 'statecode')) {
            creatableAttributes.push(stateCodeAttribute);
        }

        return creatableAttributes;
    }

    async function retrieveEntityClientMetadata(logicalName) {
        const requestUrl = apiUrl + "GetClientMetadata(ClientMetadataQuery=@ClientMetadataQuery)?@ClientMetadataQuery={'MetadataType':'entity','MetadataSubtype':'{\"" + logicalName + "\":[\"merged\"]}'}";

        const json = await odataFetch(requestUrl, true);

        return JSON.parse(json.Metadata);
    }

    async function retrieveNavigationProperty(lookupEntitylogicalName, fieldName) {
        const currentRecordLogicalName = await retrieveLogicalName(state.currentPluralName);

        const metadata = await retrieveEntityClientMetadata(currentRecordLogicalName);

        if (metadata.Entities.length != 1) {
            alert(`Something went wrong with retrieving the navigation property for ${currentRecordLogicalName}/${lookupEntitylogicalName}/${fieldName}: ${metadata.Entities.length} entities found. This should not happen.`);
            return null;
        }

        const relations = metadata.Entities[0].ManyToOneRelationships.filter(rel => fieldName === 'ownerid'
            ? rel.ReferencingAttribute === fieldName
            : rel.ReferencingEntity === currentRecordLogicalName && rel.ReferencedEntity === lookupEntitylogicalName && rel.ReferencingAttribute === fieldName);

        if (relations.length != 1) {
            alert(`Something went wrong with retrieving the navigation property for ${currentRecordLogicalName}/${lookupEntitylogicalName}/${fieldName}: ${relations.length} relations found. This should not happen.`);
            return null;
        }

        return relations[0].ReferencingEntityNavigationPropertyName;
    }

    async function retrieveRelationships() {
        const currentRecordLogicalName = await retrieveLogicalName(state.currentPluralName);

        const metadata = await retrieveEntityClientMetadata(currentRecordLogicalName);

        if (metadata.Entities.length != 1) {
            return null;
        }

        const { ManyToManyRelationships, OneToManyRelationships, ManyToOneRelationships } = metadata.Entities[0];

        return { ManyToManyRelationships, OneToManyRelationships, ManyToOneRelationships };
    }

    async function retrieveRelationshipDefinition(relationShipName) {
        const relationships = await retrieveRelationships();
        const combined = [...relationships.ManyToManyRelationships, ...relationships.ManyToOneRelationships, ...relationships.OneToManyRelationships];
        const matches = combined.filter(r =>
            r.SchemaName === relationShipName ||
            r.Entity1NavigationPropertyName === relationShipName ||
            r.Entity2NavigationPropertyName === relationShipName ||
            r.ReferencedEntityNavigationPropertyName === relationShipName ||
            r.ReferencingEntityNavigationPropertyName === relationShipName
        );

        return matches.length === 1 ? matches[0] : null;
    }

    function findOptionSet(attributesMetadata, logicalName) {
        const attributeMetadata = attributesMetadata.find(a => a.LogicalName === logicalName);

        return attributeMetadata ? (attributeMetadata.GlobalOptionSet || attributeMetadata.OptionSet) : null;
    }

    // ---------------------------------------------------------------------
    // Value helpers
    // ---------------------------------------------------------------------

    function stripBraces(guid) {
        return guid?.replace('{', '')?.replace('}', '');
    }

    function isNumber(n) {
        return typeof n == 'number' && !isNaN(n) && isFinite(n);
    }

    function determineType(value) {
        if (isNumber(value)) {
            return 'number';
        } else if (value === null) { // null check is explicit here (===) to prevent matching undefined (which renders as string)
            return 'null';
        } else if (typeof value === 'boolean') {
            return 'boolean';
        }
        return 'string';
    }

    function isAnnotation(key) {
        return annotationTypes.some(type => key.includes(type));
    }

    function isObject(value) {
        return value !== null && typeof value === 'object';
    }

    // values are rendered on a single line, so show line breaks as \n
    function formatDisplayText(value) {
        return String(value).replaceAll('\r\n', '\\n').replaceAll('\n', '\\n');
    }

    // underscore prefixed keys (lookups) last, the rest alphabetically
    function sortKeys(keys) {
        return [...keys].sort((key1, key2) => {
            const key1Underscore = key1.startsWith('_');
            const key2Underscore = key2.startsWith('_');
            if (key1Underscore && !key2Underscore) {
                return 1;
            } else if (!key1Underscore && key2Underscore) {
                return -1;
            }
            return key1 > key2 ? 1 : -1;
        });
    }

    // _parentaccountid_value => parentaccountid
    function lookupFieldName(key) {
        return key.replace(/^_/, '').replace(/_value$/, '');
    }

    // ---------------------------------------------------------------------
    // Links
    // ---------------------------------------------------------------------

    // Action labels are short and lowercase, the tooltip explains what they do

    // opens the row in the Web Api in a new tab
    function createWebApiLink(guid, pluralName) {
        return el('a', { target: '_blank', title: 'Open this row in the Web Api in a new tab', href: `${apiUrl}${pluralName}(${stripBraces(guid)})#p` }, 'new tab');
    }

    function createFormLink(logicalName, guid) {
        return el('a', { target: '_blank', title: 'Open this row in a form in a new tab', href: `${appUrl}main.aspx?etn=${logicalName}&id=${guid}&pagetype=entityrecord` }, 'form');
    }

    // the actions on a row of a collection or a preview, e.g. 'new tab · form · disassociate'
    function createRowActions(logicalName, pluralName, recordId, relationship) {
        if (!logicalName) {
            return [];
        }

        if (recordId == null || recordId === '') {
            return [createMuted('could not generate links')];
        }

        return [
            createWebApiLink(recordId, pluralName),
            createFormLink(logicalName, recordId),
            relationship ? createDisassociateLink(relationship, pluralName, recordId) : null
        ];
    }

    function createDisassociateLink(relationship, pluralName, recordId) {
        const id = stripBraces(recordId);
        let disassociate = null;

        if (state.isManyToOneContext) {
            disassociate = () => disassociateRowManyToOne(relationship.ReferencingEntityNavigationPropertyName);
        } else if (relationship.RelationshipType === 1) {
            disassociate = () => disassociateRowManyToMany(pluralName, id);
        } else if (relationship.RelationshipType === 0) {
            disassociate = () => disassociateRowOneToMany(pluralName, id, relationship.ReferencingEntityNavigationPropertyName);
        } else {
            return null;
        }

        const link = actionLink('disassociate', () => disassociate(), 'dangerLink');
        link.title = 'Remove the relationship between this row and the parent row';

        return link;
    }

    // ---------------------------------------------------------------------
    // Fields
    // ---------------------------------------------------------------------

    // A tooltip for everything that can be copied (an element with a copyText), showing exactly what will be copied.
    // One listener for the whole page sets it when hovering, because there is nothing to copy while editing.
    function showCopyTooltip(event) {
        const element = event.target.closest('.field, .copyableKey');

        if (element?.copyText == null) {
            return;
        }

        const maxLength = 100;
        const text = element.copyText;

        element.title = element.closest('.editing') ? '' : 'Click to copy: ' + (text.length > maxLength ? text.slice(0, maxLength) + '…' : text);
    }

    /*
     * A value which can be copied to the clipboard by clicking it. Only the raw value is copied, not the display text.
     * The whole field is clickable, but only the part which is copied is underlined on hover.
     * Options:
     *   label: display only text in front of the value, e.g. 'Name: '
     *   formattedValue: display only text after the value, shown dimmed
     *   extraClasses: additional css classes
     * A very long text (the value with its formatted value), e.g. the description of an email, is cut off at the edge
     * of the page with '…', followed by 'show all' (not in the header, which cuts off by itself).
     * Clicking the field still copies the full value.
     */
    function createField(cls, value, { label, formattedValue, extraClasses = [] } = {}) {
        const text = String(value);
        const displayText = formatDisplayText(value);
        const formattedText = formattedValue == null ? null : ' : ' + formatDisplayText(formattedValue);
        const length = displayText.length + (formattedText?.length ?? 0);
        const isLong = length > longValueLength && !extraClasses.includes('inlineField');

        // the text parts together, so that a long text is cut off once, at its end
        const fieldText = el('span', { className: 'fieldText' },
            label,
            el('span', { className: 'copyValue' }, displayText),
            formattedText == null ? null : el('span', { className: 'formattedValue' }, formattedText));

        const field = el('span', { className: [cls, 'field', ...extraClasses, isLong ? 'longValue' : null].filter(Boolean).join(' ') },
            fieldText,
            isLong ? createShowAllLink(length) : null);

        field.copyText = text;
        field.addEventListener('click', () => copyFieldToClipboard(field, text));

        return field;
    }

    // texts with more characters than this are cut off, see .longValue
    const longValueLength = 200;
    const minCutOffLength = 20;

    // A shorter text which is still wider than its panel is cut off as well, so the page does not scroll sideways.
    // Runs after rendering, when the layout changes for a preview, and when the window is resized.
    function cutOffOverflowingFields() {
        const overflowing = [];

        // undo the earlier cut offs (unless all is shown), the panel may be wider now
        for (const field of document.querySelectorAll('.cutOffByWidth:not(.showingAll)')) {
            field.classList.remove('longValue', 'cutOffByWidth');
            field.querySelector(':scope > .showAllLink')?.remove();
        }

        // all positions are read first and the fields changed afterwards, so the layout is calculated once
        for (const panel of document.querySelectorAll('.panel')) {
            const panelRect = panel.getBoundingClientRect();
            const contentRight = panelRect.left + panel.clientWidth + panel.scrollLeft - parseFloat(getComputedStyle(panel).paddingRight);

            for (const field of panel.querySelectorAll('.pfwa-row > .field:not(.longValue, .inlineField), .pfwa-row > b > .field:not(.longValue, .inlineField)')) {
                // a short text like 'null' after a long column name is not worth cutting off
                if (field.textContent.length >= minCutOffLength && field.getBoundingClientRect().right > contentRight) {
                    overflowing.push(field);
                }
            }
        }

        for (const field of overflowing) {
            field.classList.add('longValue', 'cutOffByWidth');
            field.append(createShowAllLink(field.textContent.length));
        }
    }

    let cutOffTimeout = null;
    window.addEventListener('resize', () => {
        clearTimeout(cutOffTimeout);
        cutOffTimeout = setTimeout(cutOffOverflowingFields, 200);
    });
    // Shows all of a text which was cut off, wrapped to the width of the page, or cuts it off again.
    // link.setShowAll(false) cuts it off from elsewhere, e.g. when editing starts.
    function createShowAllLink(length) {
        const link = el('a', {
            className: 'showAllLink',
            href: '#',
            on: {
                click: (e) => {
                    e.preventDefault();
                    e.stopPropagation(); // not a click on the field, which copies it

                    setShowAll(!link.parentElement.classList.contains('showingAll'));
                }
            }
        });

        function setShowAll(showAll) {
            link.parentElement?.classList.toggle('showingAll', showAll);
            link.textContent = showAll ? 'show less' : 'show all';
            link.title = showAll ? 'Cut it off again' : `Show all ${length} characters`;
        }

        setShowAll(false);
        link.setShowAll = setShowAll;

        return link;
    }

    // a column name which copies itself to the clipboard when clicked
    function createCopyableKey(key) {
        const keySpan = el('span', { className: 'keySpan copyableKey' }, key);
        keySpan.copyText = key;

        keySpan.addEventListener('click', async () => {
            // no copying while editing, same as fields
            if (keySpan.closest('.editing')) {
                return;
            }

            try {
                await navigator.clipboard.writeText(key);
                keySpan.classList.add('copied');
                setTimeout(() => keySpan.classList.remove('copied'), 400);
            } catch {
                alert('Failed to copy');
            }
        });

        return keySpan;
    }

    // A field, followed by the container which receives its editor when the row is edited (only in the main view).
    // The editor is next to the field instead of inside it, so it is laid out the same for short and long values.
    // Returns [field, editor container].
    function createEditableField(cls, value, fieldName, view, fieldOptions) {
        const field = createField(cls, value, fieldOptions);
        const editorContainer = view ? el('span', { className: 'fieldEditor' }) : null;

        view?.slots.set(fieldName, { kind: 'field', fieldName, element: editorContainer });

        return [field, editorContainer];
    }

    // the container which receives the lookup edit controls when the row is edited
    function createLookupSlot(view, key, guid, lookupLogicalName) {
        const element = el('span', { className: 'lookupEdit' });
        const fieldName = lookupFieldName(key);

        view?.slots.set(fieldName, {
            kind: 'lookup',
            fieldName,
            element,
            id: stripBraces(guid) ?? null,
            lookupType: lookupLogicalName ?? null
        });

        return element;
    }

    async function copyFieldToClipboard(field, text) {
        // no copying while editing, and prevent weird issues with double clicking
        if (field.closest('.editing') || state.copyBusy) {
            return;
        }

        state.copyBusy = true;

        try {
            await navigator.clipboard.writeText(text);

            field.classList.add('copied');

            setTimeout(() => {
                field.classList.remove('copied');
                state.copyBusy = false;
            }, 400);
        } catch {
            state.copyBusy = false;
            alert('Failed to copy');
        }
    }

    // ---------------------------------------------------------------------
    // Rendering
    // ---------------------------------------------------------------------

    /*
     * Render options:
     *   logicalName, pluralName, primaryIdAttribute, primaryNameAttribute: metadata of the rendered table (null for nested objects)
     *   relationship: the relationship definition when browsing related rows
     *   view: the main view to register editable fields in, null when not editable
     * The actions on a row are rendered by the caller, as the first line inside its braces.
     */
    const nestedRenderOptions = {};

    // the 'key: value' rows of a row: nested objects and arrays are listed first, followed by the columns
    async function renderPropertyRows(record, options) {
        const nestedRows = [];
        const columnRows = [];
        const consumedKeys = new Set(); // annotations which are rendered as part of another key

        for (const key of sortKeys(Object.keys(record))) {
            if (consumedKeys.has(key) || hiddenKeys.includes(key)) {
                continue;
            }

            const value = record[key];

            if (isObject(value)) {
                nestedRows.push(createRow(key, await renderNestedValue(value)));
            } else if (isAnnotation(key)) {
                // an annotation without a matching column
                nestedRows.push(createRow(key, formatDisplayText(value)));
            } else {
                columnRows.push(createRow(createCopyableKey(key), await renderPropertyValue(record, key, options, consumedKeys)));
            }
        }

        return [...nestedRows, ...columnRows];
    }

    async function renderNestedValue(value) {
        if (!Array.isArray(value)) {
            return ['{', createBlock(await renderPropertyRows(value, nestedRenderOptions)), '}'];
        }

        const items = [];
        for (const item of value) {
            items.push(createRow(null, isObject(item) ? await renderNestedValue(item) : createField(determineType(item), item)));
        }

        return ['[', createBlock(items), ']'];
    }

    async function renderPropertyValue(record, key, options, consumedKeys) {
        const value = record[key];
        const cls = determineType(value);
        const { view } = options;

        if (record[key + lookupType]) {
            [formattedValueType, navigationPropertyType, lookupType].forEach(type => consumedKeys.add(key + type));

            return await renderLookupValue(record, key, view);
        }

        if (key.startsWith('_') && key.endsWith('_value')) {
            // a lookup without a value
            return [createField(cls, value, { extraClasses: ['lookupField'] }), createLookupSlot(view, key, null, null)];
        }

        const formattedValue = record[key + formattedValueType];
        if (formattedValue) {
            consumedKeys.add(key + formattedValueType);

            // toString the value because it can be a number. The formattedValue is always a string
            const isDifferent = value?.toString() !== formattedValue;

            return createEditableField(cls, value, key, view, isDifferent ? { formattedValue } : undefined);
        }

        if (options.logicalName !== 'solution' && key === 'solutionid' && value != null) {
            return [createEditableField(cls, value, key, view), createInlineActions([createWebApiLink(value, 'solutions')])];
        }

        if (key === options.primaryIdAttribute) {
            return el('b', {}, createField('primarykey', value));
        }

        if (key === options.primaryNameAttribute) {
            const [field, editorContainer] = createEditableField(cls, value, key, view);
            return [el('b', {}, field), editorContainer];
        }

        return createEditableField(cls, value, key, view);
    }

    async function renderLookupValue(record, key, view) {
        const guid = record[key];
        const formattedValue = record[key + formattedValueType];
        const navigationProperty = record[key + navigationPropertyType];
        const lookupLogicalName = record[key + lookupType];

        state.foundNavigationProperties.push(navigationProperty);

        const pluralName = await retrievePluralName(lookupLogicalName);
        const id = stripBraces(guid);

        const previewLink = actionLink('preview', () => previewRecord(pluralName, id));
        previewLink.title = 'Show this row next to the current one';

        const lookupDisplay = el('span', { className: 'lookupDisplay' },
            '{',
            createBlock([
                createActionRow([createWebApiLink(id, pluralName), createFormLink(lookupLogicalName, guid), previewLink]),
                createRow(null, createField('guid', id)),
                createRow(null, createField(determineType(formattedValue), formattedValue, { label: 'Name: ' })),
                createRow(null, createField(determineType(lookupLogicalName), lookupLogicalName, { label: 'LogicalName: ' })),
                createRow(null, createField(determineType(navigationProperty), navigationProperty, { label: 'NavigationProperty: ' })),
            ]),
            '}');

        // in edit mode, only the name is displayed
        const lookupName = el('span', { className: 'lookupEdit' }, createField('string', formattedValue, { extraClasses: ['lookupField'] }));

        return [lookupDisplay, lookupName, createLookupSlot(view, key, guid, lookupLogicalName)];
    }

    // Collections: the remaining top level keys (e.g. @odata.nextLink) followed by the rows, each with its actions as its first line
    async function renderCollectionRows(json, options) {
        const { logicalName, pluralName, primaryIdAttribute, relationship } = options;
        const rows = [];

        for (const key of Object.keys(json)) {
            if (key === 'value' || hiddenCollectionKeys.includes(key)) {
                continue;
            }

            const value = json[key];
            rows.push(createRow(key, isObject(value) ? await renderNestedValue(value) : createField(determineType(value), value)));
        }

        const records = [];
        for (const record of json.value) {
            const actions = createRowActions(logicalName, pluralName, record[primaryIdAttribute], relationship);
            records.push(createRow(null, '{', createBlock([createActionRow(actions), ...await renderPropertyRows(record, options)]), '}'));
        }

        rows.push(createRow('value', '[', createBlock(records), ']'));

        return rows;
    }

    // the next page opens in the same tab, like paging usually does
    function createNextPageLink(nextLink) {
        // the server returns an absolute url, it has to be the Web Api of this page like all other links
        if (!isOnThisOrigin(nextLink)) {
            console.warn('PrettifyMyWebApi: the next page is not on this origin: ' + nextLink);
            return null;
        }

        return el('a', { href: nextLink + '#p', title: 'Open the next page of rows' }, 'next page');
    }

    // e.g. '50 rows', '50 of 1234 rows' or '50 of 5000+ rows'
    // The total count is only known when it is requested with $count=true, it is -1 otherwise
    function describeRowCount(json) {
        const rowCount = json.value.length;
        const totalCount = isNumber(json[odataCountKey]) ? json[odataCountKey] : json[totalRecordCountKey];
        const isLimitExceeded = json[totalRecordCountLimitExceededKey] === true;

        if (!isNumber(totalCount) || totalCount < 0 || (totalCount === rowCount && !isLimitExceeded)) {
            return `${rowCount} rows`;
        }

        return `${rowCount} of ${totalCount}${isLimitExceeded ? '+' : ''} rows`;
    }

    // Determines whether the url browses a relationship, e.g. /accounts(id)/contact_customer_accounts
    // and if so, switches the context to the related table
    async function resolveRelationshipContext(pluralName, entity, isSingleColumnValueOnly) {
        const context = { relationship: null, pluralName, entity };

        // the second part of this statement is a bit weird
        // but we do this to check if the context is 'manually' expanded on a relationship
        const isInferred = !isSingleColumnValueOnly && location.pathname.includes(')/');
        if (location.hash !== '#pr' && !isInferred) {
            return context;
        }

        const relationshipName = location.pathname.split('/').pop();

        try {
            const relationship = await retrieveRelationshipDefinition(relationshipName);

            if (relationship == null) {
                throw `Relationship not found`;
            }

            const current = entity.logicalName;
            let relatedLogicalName = null;

            if (relationship.RelationshipType === 1) {
                const { Entity1LogicalName: first, Entity2LogicalName: second } = relationship;

                if (first !== current && second === current) {
                    relatedLogicalName = first;
                } else if (first === current && second !== current) {
                    relatedLogicalName = second;
                } else if (first !== current && second !== current) {
                    throw `Cannot map relationship to either ${first} or ${second}`;
                }
                // else: self referencing table. No need to override the context
            } else if (relationship.RelationshipType === 0) {
                const { ReferencingEntity: referencing, ReferencedEntity: referenced } = relationship;

                if (referencing !== current && referenced === current) {
                    relatedLogicalName = referencing;
                } else if (referencing === current && referenced !== current) {
                    relatedLogicalName = referenced;
                    state.originalPluralName = pluralName;
                    state.isManyToOneContext = true;
                } else if (referencing !== current && referenced !== current) {
                    throw `Cannot map relationship to either ${referencing} or ${referenced}`;
                }
                // else: self referencing table. No need to override the context
            } else {
                throw `Cannot handle RelationshipType ${relationship.RelationshipType}`;
            }

            context.relationship = relationship;

            const relatedPluralName = relatedLogicalName ? await retrievePluralName(relatedLogicalName) : null;
            if (relatedPluralName) {
                // override the context to be the related table
                context.pluralName = relatedPluralName;
                context.entity = await retrieveEntityInfo(relatedPluralName);
                state.currentPluralName = relatedPluralName;
            }
        } catch (err) {
            if (!isInferred) {
                alert(`Something went wrong with retrieving the relationship definition for '${relationshipName}'. Error message: ${err}`);
            }
        }

        return context;
    }

    function setTitle(title) {
        if (!state.titleSet) {
            document.title = title;
            state.titleSet = true;
        }
    }

    // Renders a Web Api response into the container: the header, followed by the response. Returns the rendered panel and its header.
    async function renderPanel(json, container, initialPluralName, { isPreview = false, isCreateMode = false } = {}) {
        if (!isPreview) {
            state.mode = isCreateMode ? 'create' : 'read';
            if (!isCreateMode) {
                state.originalRecord = structuredClone(json);
            }
        }

        const isMultiple = Array.isArray(json.value);
        const isSingleColumnValueOnly = Object.keys(json).length === 2 && Boolean(json[contextKey]) && 'value' in json;

        const initialEntity = await retrieveEntityInfo(initialPluralName);

        if (window.location.hash === '#pf' && json.value?.length === 1) {
            // a flow was opened from Power Automate, redirect to the single row
            const recordId = json.value[0][initialEntity.primaryIdAttribute];
            window.location.href = apiUrl + initialPluralName + '(' + recordId + ')#p';
            return null;
        }

        // a preview shows a single row of its own table, the relationship in the url belongs to the main page
        const { relationship, pluralName, entity } = isPreview
            ? { relationship: null, pluralName: initialPluralName, entity: initialEntity }
            : await resolveRelationshipContext(initialPluralName, initialEntity, isSingleColumnValueOnly);
        const { logicalName } = entity;
        const view = isPreview ? null : { panel: null, slots: new Map(), editMenu: null, editors: [], lockedControls: [] };

        const recordOptions = {
            logicalName,
            pluralName,
            primaryIdAttribute: entity.primaryIdAttribute,
            primaryNameAttribute: entity.primaryNameAttribute,
            relationship,
            view: null,
        };

        const header = createHeader();
        const canCreateOrBrowse = !isPreview && relationship == null && logicalName && !isCreateMode;

        // find edits the query of a plain list of rows, e.g. accounts?$filter=..., also when the query failed
        const isPlainCollection = /^[A-Za-z0-9_]+$/.test(resourcePath);
        const canFind = canCreateOrBrowse && isPlainCollection && (isMultiple || json.error != null);
        const isTable = isMultiple && !isPreview && getCollectionLayout() === 'table';

        if (isMultiple && !isPreview) {
            state.lastCollection = json;
            state.lastCollectionPluralName = initialPluralName;
        }

        let rows;
        let rowActions = []; // the actions on the main row, its first line
        let singleRecordId = null;

        if (!logicalName) {
            // sdk messages other than retrieve or retrievemultiple
            header.readContext.append(initialPluralName);
            rows = await renderPropertyRows(json, { ...recordOptions, relationship: null });
        } else if (isMultiple) {
            const title = relationship != null ? 'related ' + pluralName : pluralName;
            setTitle(title);
            header.readContext.append(title, ' ', createMuted(describeRowCount(json)));
            rows = isTable ? null : await renderCollectionRows(json, recordOptions);
        } else {
            setTitle(logicalName);
            singleRecordId = json[entity.primaryIdAttribute];
            const hasRecordId = singleRecordId != null && singleRecordId !== '';

            rows = await renderPropertyRows(json, { ...recordOptions, view });

            if (isCreateMode) {
                header.readContext.append('new ' + logicalName);
            } else {
                header.readContext.append(isPreview ? 'preview ' + logicalName : logicalName);

                // the primary name in bold, e.g. 'contact · Amie Gonzales'. Only the table name (and no dot) when the row has no name
                const primaryName = json[entity.primaryNameAttribute];

                if (primaryName != null && primaryName !== '') {
                    header.readContext.append(el('span', { className: 'separator' }, '·'), el('b', {}, createField(determineType(primaryName), primaryName, { extraClasses: ['inlineField'] })));
                } else if (isSingleColumnValueOnly) {
                    header.readContext.append(' ', createMuted(location.pathname.split('/').pop()));
                }
            }

            if (isPreview) {
                rowActions = createRowActions(logicalName, pluralName, singleRecordId, null);
            } else if (isCreateMode || hasRecordId) {
                const editPluralName = await retrievePluralName(logicalName);
                const id = isCreateMode ? null : stripBraces(singleRecordId);
                const menu = createEditMenu(view, { logicalName, pluralName: editPluralName, id, isCreateMode, header });

                if (!isCreateMode) {
                    rowActions = [
                        createFormLink(logicalName, singleRecordId),
                        menu.editLink,
                        canCreateOrBrowse && !isSingleColumnValueOnly ? createRelationshipsLink(logicalName) : null,
                        relationship ? createDisassociateLink(relationship, pluralName, singleRecordId) : null,
                        createDeleteLink(editPluralName, id),
                    ];
                }
            }
        }

        state.findSlot = canFind ? el('div', { className: 'findSlot' }) : null;

        // as a table, the rows are shown without the braces of the response
        const body = isTable
            ? renderCollectionTable(json, recordOptions, true)
            : ['{', createBlock([createActionRow(rowActions, 'readOnly'), ...rows]), '}'];

        const panel = el('pre', { className: isPreview ? 'pfwa-root' : 'pfwa-root mainPanel panel' },
            header.element,
            state.findSlot,
            body);

        container.replaceChildren(panel);

        // also the main panel, which became narrower when a preview opened
        cutOffOverflowingFields();

        if (isPreview) {
            return { panel, header };
        }

        document.body.classList.remove('bodyPreviewed');

        view.panel = panel;
        state.mainView = view;

        const newRowLink = canCreateOrBrowse ? actionLink('new row', () => handleCreateNewRecord(logicalName)) : null;

        if (newRowLink) {
            newRowLink.title = 'Create a new row in this table';
        }

        // a row opens find on its table, a list of rows opens find on its query
        let findLink = null;
        if (canFind) {
            findLink = actionLink('find', () => openFind(initialPluralName, logicalName));
            findLink.title = 'Filter, sort and choose the columns of these rows';
        } else if (canCreateOrBrowse && !isMultiple && singleRecordId != null && !isSingleColumnValueOnly
            && (logicalName === 'savedquery' || logicalName === 'userquery') && typeof json.returnedtypecode === 'string' && typeof json.fetchxml === 'string') {
            // a view opens its own query in find, on the table it shows
            const viewPluralName = await retrievePluralName(json.returnedtypecode);
            if (viewPluralName) {
                const viewParameter = logicalName === 'savedquery' ? 'savedQuery' : 'userQuery';
                findLink = el('a', { href: buildQueryUrl(viewPluralName, [[viewParameter, stripBraces(singleRecordId)]]) + findHash, title: `Open the query of this view in find` }, 'find');
            }
        } else if (canCreateOrBrowse && !isMultiple && singleRecordId != null && !isSingleColumnValueOnly) {
            const fetch = xmlElement('fetch', { count: '50' }, [xmlElement('entity', { name: logicalName }, [xmlElement('all-attributes')])]);
            findLink = el('a', { href: buildQueryUrl(initialPluralName, [['fetchXml', renderXml(fetch)]]) + findHash, title: `Find rows of ${logicalName}` }, 'find');
        }

        const rawJsonLink = isCreateMode ? null : el('a', { href: window.location.href.split('#')[0], title: 'Show the response of the Web Api as is' }, 'raw json');
        const nextPageLink = !isMultiple ? null
            : typeof json[nextLinkKey] === 'string' ? createNextPageLink(json[nextLinkKey])
                : json[moreRecordsKey] === true ? createFetchNextPageLink(json[pagingCookieKey]) : null;
        const layoutLink = isMultiple ? createLayoutLink() : null;

        state.updatePageActions = () => setActions(header.readActions, state.find?.open && canFind
            ? [...createFindActions(), nextPageLink, layoutLink, rawJsonLink]
            : [nextPageLink, findLink, layoutLink, newRowLink, rawJsonLink]);
        state.updatePageActions();

        const clientdata = state.originalRecord?.clientdata;
        // not for a new row, where originalRecord is still the flow which was open
        if (!isMultiple && !isCreateMode && pluralName === 'workflows' && typeof clientdata === 'string' && clientdata.startsWith('{"')) {
            createMonacoEditorControls(panel, header, singleRecordId, clientdata);
        }

        // find stays open when the rows are shown in another layout, and opens with the page on #pq
        if (canFind && (state.find?.open || window.location.hash === findHash)) {
            await openFind(initialPluralName, logicalName);
        } else if (!canFind && window.location.hash === findHash) {
            history.replaceState(null, '', window.location.pathname + window.location.search + '#p');
        }

        return { panel, header };
    }

    function createRelationshipsLink(logicalName) {
        const link = actionLink('relationships', () => handleBrowseRelationships(logicalName));
        link.title = 'Browse the relationships of this row';

        return link;
    }

    function createDeleteLink(pluralName, id) {
        const link = actionLink('delete', () => deleteRecord(pluralName, id), 'dangerLink');
        link.title = 'Delete this row';

        return link;
    }

    // ---------------------------------------------------------------------
    // Edit menu
    // ---------------------------------------------------------------------

    /*
     * The edit controls of the main row:
     *   editLink: the 'edit' action, on the first line of the row
     *   in the header while editing: what is edited, the number of changes, save and cancel,
     *   and below that the options, the impersonation inputs and the changes to commit
     */
    function createEditMenu(view, { logicalName, pluralName, id, isCreateMode, header }) {
        function createCheckbox(label, title, checked = false) {
            const input = el('input', { type: 'checkbox', checked });
            return { input, label: el('label', { className: 'editOption', title }, input, label) };
        }

        const previewChanges = createCheckbox('preview changes', 'Show the changes before committing the save', true);
        const bypassPlugins = createCheckbox('bypass plugins', 'Bypass custom plugin execution');
        const bypassFlows = createCheckbox('bypass flows', 'Bypass Power Automate flow execution');
        const impersonate = createCheckbox('impersonate', isCreateMode ? 'Create as another user' : 'Update as another user');
        const rememberSettings = createCheckbox('remember', 'Remember these settings for this environment');

        const impersonationField = el('select', { on: { change: () => setImpersonationField(impersonationField.value) } },
            el('option', { value: 'systemuserid' }, 'systemuserid'),
            el('option', { value: 'azureactivedirectoryobjectid' }, 'azureactivedirectoryobjectid'));
        const impersonationLabel = el('span', { className: 'impersonationIdFieldLabel' }, 'systemuserid:');
        const userSearch = createRecordSearch({
            getLogicalName: () => 'systemuser',
            getIdColumn: () => impersonationField.value,
            placeholder: 'Search a user, or paste a guid'
        });

        const impersonateDiv = el('div', { className: 'impersonateDiv pfwa-hidden' },
            el('div', {}, 'Base impersonation on this field: ', impersonationField, '  ', el('i', {}, el('a', { href: impersonationDocsUrl, target: '_blank' }, "What's this?"))),
            el('div', {}, 'Search users by: ', userSearch.searchBySelect),
            el('div', {}, impersonationLabel, userSearch.element, userSearch.preview));

        const editLink = actionLink('edit', () => editRecord(logicalName, pluralName, id, isCreateMode));
        editLink.title = 'Edit the columns of this row';

        const saveLink = actionLink('save', async () => {
            setHeaderState('saving');
            await submitEdit(pluralName, id, isCreateMode);
        }, 'primaryLink');
        const cancelLink = actionLink('cancel', () => reloadPage(pluralName));
        // below the changes, away from 'save' in the header, so a double click on 'save' does not commit
        const commitLink = actionLink('commit save', async () => {
            const { changes, impersonateHeader } = menu.pendingSave;
            await commitSave(pluralName, id, changes, impersonateHeader, isCreateMode, true);
        }, 'primaryLink');
        commitLink.title = 'Save the changes listed above';
        const backLink = actionLink('back', () => resetSubmitControls());
        backLink.title = 'Go back to editing';

        const changeCount = createMuted('');

        const savingNote = createMuted(' · saving…');

        // The header always shows 'save · cancel' while editing, so nothing moves under the cursor:
        // editing: both active, confirm: save disabled (committing is below the changes),
        // saving: both disabled, until the page is replaced (after a successful save) or the save fails and editing resumes.
        function setHeaderState(headerState) {
            const isSaving = headerState === 'saving';
            const isCommitting = isSaving && menu.pendingSave != null;

            for (const link of [cancelLink, commitLink, backLink]) {
                link.classList.toggle('disabled', isSaving);
            }

            saveLink.classList.toggle('disabled', headerState !== 'editing');

            setVisible(savingNote, isSaving);
            setVisible(commitActions, headerState === 'confirm' || isCommitting);
        }

        setActions(header.editActions, [saveLink, cancelLink]);

        header.editContext.append((isCreateMode ? 'new ' : 'editing ') + logicalName, ' ', changeCount, savingNote);

        const previewContainer = el('div', { className: 'previewChangesDiv' });
        const commitActions = el('div', { className: 'commitActions actions pfwa-hidden' }, commitLink, backLink); // 'commit save · back', in the same order as 'save · cancel'

        const options = el('div', { className: 'editOptions' },
            [previewChanges, bypassPlugins, bypassFlows, impersonate, rememberSettings].map(checkbox => checkbox.label));

        header.editBody.append(options, impersonateDiv, previewContainer, commitActions);
        setHeaderState('editing');

        function setImpersonationEnabled(enabled) {
            impersonate.input.checked = enabled;
            setVisible(impersonateDiv, enabled);

            if (enabled) {
                userSearch.prepare();
            }
        }

        function setImpersonationField(field) {
            impersonationField.value = field;
            impersonationLabel.textContent = field + ':';
            userSearch.search();
        }

        function setImpersonatedUser(field, userId) {
            setImpersonationEnabled(true);
            userSearch.input.value = userId;
            setImpersonationField(field);
        }

        impersonate.input.addEventListener('change', () => setImpersonationEnabled(impersonate.input.checked));

        const menu = {
            editLink,
            changeCount,
            previewContainer,
            setHeaderState,
            pendingSave: null, // the changes which are previewed, saved when committing
            bypassPlugins: bypassPlugins.input,
            bypassFlows: bypassFlows.input,
            previewChanges: previewChanges.input,
            impersonate: impersonate.input,
            impersonationField,
            impersonationSearch: userSearch,
            rememberSettings: rememberSettings.input,
            setImpersonatedUser,
        };

        view.editMenu = menu;

        return menu;
    }

    function applySettings(menu) {
        let savedSettings = null;

        try {
            savedSettings = JSON.parse(localStorage.getItem(settingsStorageKey));
        } catch {
            // ignore
        }

        if (!savedSettings) {
            return;
        }

        menu.rememberSettings.checked = true;

        if (savedSettings.CallerObjectId) {
            menu.setImpersonatedUser('azureactivedirectoryobjectid', savedSettings.CallerObjectId);
        } else if (savedSettings.MSCRMCallerID) {
            menu.setImpersonatedUser('systemuserid', savedSettings.MSCRMCallerID);
        }

        menu.bypassPlugins.checked = !!savedSettings.bypassCustomPluginExecution;
        menu.bypassFlows.checked = !!savedSettings.bypassFlowExecution;
        menu.previewChanges.checked = !!savedSettings.wasPreviewEnabled;
    }

    function saveSettings(menu, impersonateHeader, bypassCustomPluginExecution, bypassFlowExecution, wasPreviewEnabled) {
        try {
            if (!menu.rememberSettings.checked) {
                localStorage.removeItem(settingsStorageKey);
                return;
            }

            const settings = { ...impersonateHeader, wasPreviewEnabled };

            if (bypassCustomPluginExecution) {
                settings.bypassCustomPluginExecution = true;
            }

            if (bypassFlowExecution) {
                settings.bypassFlowExecution = true;
            }

            localStorage.setItem(settingsStorageKey, JSON.stringify(settings));
        } catch {
            // ignore
        }
    }

    // ---------------------------------------------------------------------
    // Editors
    //
    // An editor is created for every editable column and appended to its slot.
    // Editors have a fieldName, a dataType and a read() method which returns the
    // value to save or throws a UserError. Lookup editors have readChange() instead.
    // ---------------------------------------------------------------------

    function initialValue(fieldName) {
        return state.mode === 'update' ? state.originalRecord[fieldName] : null;
    }

    function createEditor(attribute, slot, optionSets) {
        const attributeType = attribute.AttributeType;
        const isLookup = attributeType === 'Lookup' || attributeType === 'Customer' || attributeType === 'Owner';

        // a lookup editor needs a lookup slot and vice versa
        if (isLookup !== (slot.kind === 'lookup')) {
            return null;
        }

        if (textInputTypes.hasOwnProperty(attributeType)) {
            return createTextEditor(slot, textInputTypes[attributeType]);
        }

        const optionSetOf = (metadataList) => findOptionSet(metadataList, attribute.LogicalName);

        switch (attributeType) {
            case 'Owner':
                return createLookupEditor(slot, ['systemuser', 'team']);
            case 'Lookup':
            case 'Customer': // account or contact
                // not all lookups are targeted to a table apparently, skip if there are no targets
                return attribute.Targets.length > 0 ? createLookupEditor(slot, attribute.Targets) : null;
            case 'Picklist': {
                const optionSet = optionSetOf(optionSets.picklist);
                return optionSet && createOptionSetEditor(slot, optionSet.Options, { nullable: true, editable: true });
            }
            case 'State': {
                const optionSet = optionSetOf(optionSets.state);
                return optionSet && createOptionSetEditor(slot, optionSet.Options, { nullable: false, editable: false });
            }
            case 'Status': {
                const optionSet = optionSetOf(optionSets.status);
                return optionSet && createOptionSetEditor(slot, optionSet.Options, { nullable: false, editable: true, isStatus: true });
            }
            case 'Boolean': {
                const optionSet = optionSetOf(optionSets.boolean);
                return optionSet && createBooleanEditor(slot, optionSet.FalseOption, optionSet.TrueOption);
            }
            case 'Virtual': {
                const optionSet = attribute.AttributeTypeName?.Value === 'MultiSelectPicklistType' ? optionSetOf(optionSets.multiSelect) : null;
                return optionSet && createMultiSelectEditor(slot, optionSet.Options);
            }
            default:
                return null;
        }
    }

    function createTextEditor(slot, dataType) {
        const { fieldName } = slot;
        const value = initialValue(fieldName);
        const input = el(dataType === 'memo' ? 'textarea' : 'input', { value: value ?? '' });

        // in some very rare cases, dataverse will return an empty string instead of null
        const isEmptyString = value === '';

        // a textarea goes on a line of its own, below the row
        slot.element.append(dataType === 'memo' ? el('div', { className: 'memoEditor' }, input) : input);

        return {
            fieldName,
            dataType,
            read: () => parseTextInput(fieldName, dataType, input.value, isEmptyString)
        };
    }

    function parseTextInput(fieldName, dataType, rawValue, isEmptyString) {
        switch (dataType) {
            case 'string':
            case 'memo':
            case 'uid':
                return rawValue === '' && !isEmptyString ? null : rawValue;
            case 'int':
                if (rawValue === '') {
                    return null;
                }
                if (!/^-?\d+$/.test(rawValue)) {
                    throw new UserError(`${fieldName} is a whole number. The value ${rawValue} is not compatible.`);
                }
                return parseInt(rawValue);
            case 'decimal':
            case 'money':
            case 'float':
                if (rawValue === '') {
                    return null;
                }
                if (rawValue.includes(',')) {
                    throw new UserError(`${fieldName} is a column of type '${dataType}' and contains a comma (,). Use a dot (.) as the separator.`);
                }
                if (!/^-?[0-9]\d*(\.\d+)?$/.test(rawValue)) {
                    throw new UserError(`${fieldName} is a column of type '${dataType}'. The value ${rawValue} is not compatible.`);
                }
                return parseFloat(rawValue);
            case 'datetime':
                return rawValue === '' ? null : rawValue;
            default:
                throw new UserError(`Unknown data type '${dataType}' for field ${fieldName}. This should not happen.`);
        }
    }

    // the text of the option with this value, e.g. '1 : Bill To'
    function describeSelectOption(select, value) {
        return [...select.options].find(o => o.value === String(value))?.textContent ?? String(value);
    }

    function createOptionSetEditor(slot, options, { nullable, editable, isStatus = false }) {
        const { fieldName } = slot;
        const value = initialValue(fieldName);
        const select = el('select', { disabled: !editable });

        if (nullable) {
            select.append(el('option', { value: 'null' }, 'null')); // empty option for clearing it
        }

        for (const option of options) {
            const optionElement = el('option', { value: String(option.Value) }, option.Value + ' : ' + option.Label?.UserLocalizedLabel?.Label);

            if (option.State != null) {
                optionElement.dataset.state = String(option.State);
            }

            select.append(optionElement);
        }

        if (value != null && !options.some(o => o.Value === value)) {
            select.append(el('option', { value: String(value) }, value + ' : (unmapped)'));
        }

        if (value != null) {
            select.value = String(value);
        }

        if (isStatus) {
            // keep the statecode in sync with the selected status
            select.addEventListener('change', () => {
                const neededState = select.selectedOptions[0]?.dataset.state;
                const stateSelect = state.mainView.editors.find(e => e.fieldName === 'statecode')?.select;

                if (neededState != null && stateSelect && [...stateSelect.options].some(o => o.value === neededState)) {
                    stateSelect.value = neededState;
                }
            });
        }

        slot.element.append(select);

        return {
            fieldName,
            dataType: 'option',
            select,
            describe: (optionValue) => describeSelectOption(select, optionValue),
            read: () => {
                if (!select.value) {
                    // the select needs to contain a value always, if not, an error happened
                    throw new UserError('there was an error parsing the field ' + fieldName);
                }
                return select.value === 'null' ? null : parseInt(select.value);
            }
        };
    }

    function createBooleanEditor(slot, falseOption, trueOption) {
        const { fieldName } = slot;
        const value = initialValue(fieldName);

        const select = el('select', {},
            el('option', { value: 'null' }, 'null'), // empty option for clearing it
            el('option', { value: 'false' }, 'false : ' + (falseOption?.Label?.UserLocalizedLabel?.Label ?? 'false')),
            el('option', { value: 'true' }, 'true : ' + (trueOption?.Label?.UserLocalizedLabel?.Label ?? 'true')));

        select.value = typeof value === 'boolean' ? String(value) : 'null';

        slot.element.append(select);

        return {
            fieldName,
            dataType: 'bool',
            describe: (boolValue) => describeSelectOption(select, boolValue),
            read: () => {
                switch (select.value) {
                    case 'null': return null;
                    case 'true': return true;
                    case 'false': return false;
                    default: throw new UserError('there was an error parsing the field ' + fieldName);
                }
            }
        };
    }

    function createMultiSelectEditor(slot, options) {
        const { fieldName } = slot;
        const selectedValues = initialValue(fieldName)?.split(',') ?? [];

        // a select which only displays the selected labels, the options are shown in a custom dropdown
        const summaryOption = el('option', { className: 'pfwa-hidden' });
        const fakeSelect = el('select', {}, summaryOption);

        const sortedOptions = [...options].sort((a, b) => a.Value - b.Value);

        const checkboxes = sortedOptions.map(option => ({
            option,
            input: el('input', {
                type: 'checkbox',
                className: 'multiSelectInput',
                checked: selectedValues.includes(option.Value?.toString()),
                on: { change: () => updateSummary() }
            })
        }));

        const dropdown = el('div', { className: 'multiSelectDiv pfwa-hidden' },
            checkboxes.map(({ option, input }) => el('div', { className: 'multiSelectSubDiv' }, input, option.Value + ' : ' + option.Label?.UserLocalizedLabel?.Label)));

        function updateSummary() {
            const labels = checkboxes.filter(c => c.input.checked).map(c => String(c.option.Label?.UserLocalizedLabel?.Label));
            summaryOption.textContent = labels.length > 0 ? labels.join(', ') : '(no options selected)';
        }

        fakeSelect.addEventListener('mousedown', (e) => {
            // prevent the native dropdown from opening
            e.preventDefault();

            setVisible(dropdown, true);
            showOverlay(() => setVisible(dropdown, false));
        });

        updateSummary();

        slot.element.append(el('span', { className: 'multiSelectEditor' }, fakeSelect, dropdown));

        return {
            fieldName,
            dataType: 'multiselectoption',
            // e.g. '1 : Red, 3 : Blue'
            describe: (values) => values.split(',').map(value => {
                const option = options.find(o => String(o.Value) === value);
                return value + ' : ' + (option ? option.Label?.UserLocalizedLabel?.Label : '(unmapped)');
            }).join(', '),
            read: () => {
                const values = checkboxes.filter(c => c.input.checked).map(c => c.option.Value);
                // normalize to null if no options checked
                return values.length > 0 ? values.join(',') : null;
            }
        };
    }

    // A combined input which holds the id of a row. Typing text searches the rows of a table on the
    // 'search by' column, a pasted guid is looked up as id directly. When no row has that id, the guid
    // is searched for as text, as it can also be the content of a column. Picking a result puts its id in the input.
    // getLogicalName: the table to search. getIdColumn(entity): the column whose value goes into the input.
    function createRecordSearch({ getLogicalName, getIdColumn, placeholder }) {
        const input = el('input', {
            placeholder,
            autocomplete: 'off',
            spellcheck: false,
            on: {
                input: () => scheduleSearch(),
                keydown: (e) => onKeyDown(e),
                focus: () => setResultsOpen(items.length > 0 || emptyMessage != null),
                blur: () => setResultsOpen(false)
            }
        });

        const searchBySelect = el('select', { className: 'searchBySelect', on: { change: () => searchAgain() } });
        const results = el('div', { className: 'recordSearchResults pfwa-hidden', on: { mousedown: (e) => e.preventDefault() } }); // keep the focus on the input
        const preview = el('span', { className: 'lookupPreview' });
        const element = el('span', { className: 'recordSearch' }, input, results);

        let metadataPromise = null;
        let items = []; // { id, name, matchedValue }
        let emptyMessage = null;
        let activeIndex = -1;
        let searchTimer = null;
        let requestNumber = 0; // responses of outdated requests are ignored

        function loadMetadata() {
            if (metadataPromise != null) {
                return metadataPromise;
            }

            const promise = retrieveSearchMetadata(getLogicalName()).then(metadata => {
                // the table changed while loading: the options of the new table are filled by its own request
                if (promise !== metadataPromise) {
                    return metadata;
                }

                const previous = searchBySelect.value;
                searchBySelect.replaceChildren(...metadata.searchColumns.map(column =>
                    el('option', { value: column }, column === metadata.primaryName ? column + ' (primary column)' : column)));
                searchBySelect.disabled = metadata.searchColumns.length === 0;

                if (metadata.searchColumns.includes(previous)) {
                    searchBySelect.value = previous;
                }
                return metadata;
            });

            // a failed request is retried the next time
            promise.catch(() => {
                if (promise === metadataPromise) {
                    metadataPromise = null;
                }
            });

            metadataPromise = promise;
            return promise;
        }

        // accepts guids wrapped in braces, as copied from some places
        function currentText() {
            return input.value.trim().replace(/^\{(.*)\}$/, '$1');
        }

        function scheduleSearch() {
            clearTimeout(searchTimer);
            searchTimer = setTimeout(() => search(), searchDelayMs);
        }

        function searchAgain() {
            if (input.value.trim()) {
                search();
            }
        }

        async function fetchRows(metadata, idColumn, filter, top) {
            const { entity, primaryName } = metadata;
            const searchColumn = searchBySelect.value;
            const columns = [...new Set([idColumn, primaryName, searchColumn].filter(Boolean))];

            let url = `${apiUrl}${entity.EntitySetName}?$select=${columns.join(',')}&$filter=${filter}&$top=${top}`;

            // most recently changed rows first
            if (top > 1 && metadata.hasModifiedOn) {
                url += '&$orderby=modifiedon desc';
            }

            const json = await odataFetch(url, false);

            if (json.error) {
                throw new Error(json.error.message);
            }

            return json.value.map(row => ({
                id: row[idColumn],
                name: primaryName ? row[primaryName] : null,
                matchedValue: searchColumn !== primaryName ? row[searchColumn] : null
            }));
        }

        async function search() {
            clearTimeout(searchTimer);

            const request = ++requestNumber;
            const text = currentText();

            if (!text) {
                preview.textContent = '';
                showResults([], null);
                return;
            }

            // the previous results stay visible until the new ones arrive
            preview.textContent = 'searching...';

            let outcome;
            try {
                outcome = await findRows(text);
            } catch (error) {
                outcome = { status: error.message, rows: [] };
            }

            if (request !== requestNumber) {
                return;
            }

            if (outcome.resolvedId) {
                input.value = outcome.resolvedId; // without braces
                notifyChanged();
            }

            preview.textContent = outcome.status;
            showResults(outcome.rows, outcome.message ?? null);
        }

        // returns the preview status text, the rows to pick from and an optional message for when there are no rows
        async function findRows(text) {
            const metadata = await loadMetadata();

            if (metadata.entity == null) {
                return { status: 'table ' + getLogicalName() + ' not found', rows: [] };
            }

            const idColumn = getIdColumn(metadata.entity);
            const isGuid = guidPattern.test(text);

            if (isGuid) {
                const [row] = await fetchRows(metadata, idColumn, `${idColumn} eq ${text}`, 1);

                if (row) {
                    return { status: row.name ?? '(no name)', rows: [], resolvedId: text };
                }
            }

            // a guid which is not an id is searched for as text, as it can also be the content of a column
            const status = isGuid ? 'no row found with this id' : '';
            const searchColumn = searchBySelect.value;

            if (!searchColumn) {
                return { status: isGuid ? status : 'this table has no searchable columns', rows: [] };
            }

            let filter = `contains(${searchColumn},'${encodeURIComponent(text.replaceAll(`'`, `''`))}')`;

            // e.g. users without an azureactivedirectoryobjectid cannot be picked
            if (idColumn !== metadata.entity.PrimaryIdAttribute) {
                filter += ` and ${idColumn} ne null`;
            }

            const rows = await fetchRows(metadata, idColumn, filter, maxSearchResults);

            return { status, rows, message: rows.length === 0 ? `No rows found where ${searchColumn} contains '${text}'` : null };
        }

        function showResults(rows, message) {
            items = rows;
            emptyMessage = message;
            activeIndex = -1;

            results.replaceChildren();
            appendChildren(results, [
                rows.map((row, index) => el('div', { className: 'recordSearchItem', on: { click: () => pick(index), mousemove: () => setActive(index) } },
                    el('div', { className: 'recordSearchName' }, row.name ?? '(no name)'),
                    row.matchedValue != null ? el('div', { className: 'recordSearchDetail' }, searchBySelect.value + ': ' + row.matchedValue) : null,
                    el('div', { className: 'recordSearchDetail' }, row.id))),
                message != null ? el('div', { className: 'recordSearchEmpty' }, message) : null]);

            // results which arrive after the user left the input are shown when it gets the focus again
            setResultsOpen(document.activeElement === input && (rows.length > 0 || message != null));
        }

        function setResultsOpen(open) {
            setVisible(results, open);
        }

        function setActive(index) {
            activeIndex = index;
            [...results.children].forEach((child, i) => child.classList.toggle('active', i === index));
        }

        function pick(index) {
            const row = items[index];

            requestNumber++; // ignore searches which are still running
            clearTimeout(searchTimer);

            input.value = row.id;
            preview.textContent = row.name ?? '(no name)';
            showResults([], null);
            notifyChanged();
        }

        // a value set from code fires no event, this lets e.g. the number of changes in the header update
        function notifyChanged() {
            input.dispatchEvent(new Event('change', { bubbles: true }));
        }

        function onKeyDown(e) {
            const isOpen = !results.classList.contains('pfwa-hidden');

            if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
                if (items.length === 0) {
                    return;
                }
                e.preventDefault();
                setResultsOpen(true);

                const step = e.key === 'ArrowDown' ? 1 : -1;
                setActive(isOpen ? (activeIndex + step + items.length) % items.length : (step === 1 ? 0 : items.length - 1));
            } else if (e.key === 'Enter') {
                e.preventDefault();

                if (isOpen && activeIndex >= 0) {
                    pick(activeIndex);
                } else {
                    search();
                }
            } else if (e.key === 'Escape' && isOpen) {
                e.preventDefault();
                setResultsOpen(false);
            }
        }

        return {
            input,
            searchBySelect,
            preview,
            element,
            search,
            // call when the table changed, to load its searchable columns and search again
            tableChanged: () => {
                metadataPromise = null;
                searchAgain();
            },
            clear: () => {
                requestNumber++;
                clearTimeout(searchTimer);
                input.value = '';
                preview.textContent = '';
                showResults([], null);
            },
            // loads the 'search by' options in advance
            prepare: () => loadMetadata().catch(error => preview.textContent = error.message),
            value: currentText
        };
    }

    function createLookupEditor(slot, targets) {
        const { fieldName } = slot;
        const initialTable = slot.lookupType ?? targets[0];

        const tableSelect = el('select', { className: 'lookupSelectTable', disabled: targets.length < 2, on: { change: () => onTableChanged() } },
            targets.map(target => el('option', { value: target }, target)));
        tableSelect.value = initialTable;

        const search = createRecordSearch({
            getLogicalName: () => tableSelect.value,
            getIdColumn: (entity) => entity.PrimaryIdAttribute,
            placeholder: 'Search, or paste a guid'
        });

        const editPanel = el('div', { className: 'lookupEditMenuDiv pfwa-hidden' },
            el('div', { className: 'lookupEditRow' }, 'Table: ', tableSelect),
            el('div', { className: 'lookupEditRow' }, 'Search by: ', search.searchBySelect),
            el('div', { className: 'lookupEditRow' }, 'Row:', search.element, search.preview));

        const makeNullNotice = el('div', { className: 'makeLookupNullDiv pfwa-hidden' }, el('b', {}, 'Lookup will be cleared (will be set to null)'));

        const editLink = actionLink('edit', () => beginEdit('update'));
        editLink.title = 'Point this lookup to another row';
        const clearLink = actionLink('clear', () => beginEdit('makenull'));
        clearLink.title = 'Clear this lookup (set it to null)';
        const undoLink = actionLink('undo', () => undo());
        undoLink.title = 'Undo the changes to this lookup';

        // e.g. 'edit · clear · undo', undo is only shown when the lookup was changed
        setVisible(undoLink, false);

        const links = el('span', { className: 'lookupEditLinks actions' }, editLink, clearLink, undoLink);

        slot.element.append(links, makeNullNotice, editPanel);

        const editor = {
            fieldName,
            dataType: 'lookup',
            editMode: null, // null | 'update' | 'makenull'
            logicalName: initialTable,
            navigationProperty: null,
            readChange
        };

        async function syncSelectedTable() {
            editor.logicalName = tableSelect.value;
            editor.navigationProperty = await retrieveNavigationProperty(tableSelect.value, fieldName);
        }

        async function onTableChanged() {
            search.tableChanged();
            search.prepare();
            await syncSelectedTable();
        }

        async function beginEdit(editMode) {
            const navigationProperty = await retrieveNavigationProperty(editor.logicalName, fieldName);

            if (navigationProperty == null) {
                // user was already alerted at this point
                return;
            }

            editor.navigationProperty = navigationProperty;
            editor.editMode = editMode;

            if (editMode === 'makenull') {
                search.clear();
            } else {
                search.prepare();
            }

            setVisible(makeNullNotice, editMode === 'makenull');
            setVisible(editPanel, editMode === 'update');
            setVisible(undoLink, true);
        }

        function undo() {
            editor.editMode = null;
            search.clear();

            setVisible(undoLink, false);
            setVisible(makeNullNotice, false);
            setVisible(editPanel, false);
        }

        // returns null when the lookup was not touched
        async function readChange() {
            if (editor.editMode !== 'update' && editor.editMode !== 'makenull') {
                return null;
            }

            if (!tableSelect.value) {
                throw new UserError('Error for lookup field: ' + fieldName + '. No table was selected. This should not be possible.');
            }

            const originalValue = slot.id != null ? `/${await retrievePluralName(initialTable)}(${slot.id})` : null;

            if (editor.editMode === 'makenull') {
                return { originalValue, value: null };
            }

            const inputValue = search.value();

            if (inputValue === '') {
                throw new UserError('Error for lookup field: ' + fieldName + '. The field was marked for update but it is empty. If you do not want to edit this field, hit "undo changes".');
            }

            if (!guidPattern.test(inputValue)) {
                throw new UserError('Error for lookup field: ' + fieldName + '. The value ' + inputValue + ' is not a valid guid. Pick a row from the search results, or paste a guid.');
            }

            return { originalValue, value: `/${await retrievePluralName(tableSelect.value)}(${inputValue})` };
        }

        // make sure the navigation property matches the selected table
        syncSelectedTable();

        return editor;
    }

    // a transparent layer which closes a custom dropdown when clicking outside of it
    function showOverlay(onClose) {
        const overlay = el('div', {
            id: 'transParentOverlay',
            on: {
                click: () => {
                    overlay.remove();
                    onClose();
                }
            }
        });

        document.body.appendChild(overlay);
    }

    // ---------------------------------------------------------------------
    // Edit, create, delete
    // ---------------------------------------------------------------------

    async function editRecord(logicalName, pluralName, id, isCreateMode) {
        const view = state.mainView;
        state.mode = isCreateMode ? 'create' : 'update';

        // long values are cut off again while editing, the editors show all of them
        for (const link of view.panel.querySelectorAll('.showingAll > .showAllLink')) {
            link.setShowAll(false);
        }

        try {
            if (!isCreateMode) {
                await addMissingStateOrStatus(view, pluralName, id);
            }

            await createEditors(view, logicalName, isCreateMode);
        } catch (error) {
            // show the plain error, and cancel the edit once it is dismissed
            console.error(error);
            alert(error?.message ?? String(error));
            await reloadPage(pluralName);
            return;
        }

        view.panel.classList.add('editing');

        applySettings(view.editMenu);

        // keep the number of changes in the header up to date
        let countTimeout = null;
        const scheduleCount = () => {
            clearTimeout(countTimeout);
            countTimeout = setTimeout(() => updateChangeCount(view, isCreateMode), 150);
        };

        for (const eventName of ['input', 'change', 'click']) {
            view.panel.addEventListener(eventName, scheduleCount);
        }

        updateChangeCount(view, isCreateMode);
    }

    // A status belongs to a state, so statecode and statuscode are edited together: when the row shows only one of them,
    // the current value of the other is retrieved and shown next to it, only while editing.
    async function addMissingStateOrStatus(view, pluralName, id) {
        const record = state.originalRecord;
        const present = ['statecode', 'statuscode'].filter(name => name in record);

        if (present.length !== 1 || !view.slots.has(present[0])) {
            return;
        }

        const [presentName] = present;
        const missingName = presentName === 'statecode' ? 'statuscode' : 'statecode';

        const json = await odataFetch(`${apiUrl}${pluralName}(${id})?$select=${missingName}`, false);

        if (json.error) {
            throw new Error(json.error.message);
        }

        record[missingName] = json[missingName] ?? null; // the value the change is compared with

        const slotsBefore = [...view.slots];
        const row = createRow(createCopyableKey(missingName),
            await renderPropertyValue(json, missingName, { view }, new Set()),
            createMuted(`  not selected, edited together with ${presentName}`));
        row.classList.add('editOnly');

        // in the same place as when both are selected: statecode first
        const presentRow = view.slots.get(presentName).element.closest('.pfwa-row');
        const missingFirst = missingName === 'statecode';
        presentRow[missingFirst ? 'before' : 'after'](row);

        // the slots are in the displayed order, so that the changes are listed in that order
        const missingSlot = view.slots.get(missingName);
        view.slots = new Map(slotsBefore.flatMap(entry => entry[0] !== presentName
            ? [entry]
            : missingFirst ? [[missingName, missingSlot], entry] : [entry, [missingName, missingSlot]]));
    }

    // creates an editor for every editable column of the row
    async function createEditors(view, logicalName, isCreateMode) {
        const attributes = await retrieveEditableAttributes(logicalName, isCreateMode);

        const [picklist, multiSelect, stateOptions, status, boolean] = await Promise.all([
            retrieveOptionSetAttributes(logicalName, 'PicklistAttributeMetadata'),
            retrieveOptionSetAttributes(logicalName, 'MultiSelectPicklistAttributeMetadata'),
            retrieveOptionSetAttributes(logicalName, 'StateAttributeMetadata'),
            retrieveOptionSetAttributes(logicalName, 'StatusAttributeMetadata'),
            retrieveOptionSetAttributes(logicalName, 'BooleanAttributeMetadata'),
        ]);
        const optionSets = { picklist, multiSelect, state: stateOptions, status, boolean };

        const attributesByName = new Map(attributes.map(a => [a.LogicalName, a]));

        // stageid causes many issues for some reason, just leave it out
        attributesByName.delete('stageid');

        // slots are iterated in the order they are displayed, so that changes are listed in the same order
        view.editors = [];

        for (const [fieldName, slot] of view.slots) {
            const attribute = attributesByName.get(fieldName);
            const editor = attribute ? createEditor(attribute, slot, optionSets) : null;

            if (editor) {
                view.editors.push(editor);
            }
        }
    }

    // e.g. '2 changes' or '1 change · invalid value'
    async function updateChangeCount(view, isCreateMode) {
        let count = 0;
        let hasInvalidValue = false;

        for (const editor of view.editors) {
            try {
                if (await readEditorChange(editor, isCreateMode)) {
                    count++;
                }
            } catch (error) {
                if (!(error instanceof UserError)) {
                    throw error;
                }
                hasInvalidValue = true;
            }
        }

        view.editMenu.changeCount.textContent = `${count} ${count === 1 ? 'change' : 'changes'}${hasInvalidValue ? ' · invalid value' : ''}`;
    }

    // disables all controls while previewing changes, so that no edits can be made after previewing
    function setControlsLocked(view, locked) {
        if (locked) {
            view.lockedControls = [...view.panel.querySelectorAll('input, select, textarea')].filter(c => !c.disabled);
            view.lockedControls.forEach(c => c.disabled = true);
        } else {
            view.lockedControls.forEach(c => c.disabled = false);
            view.lockedControls = [];
        }

        view.panel.classList.toggle('locked', locked);
    }

    function resetSubmitControls() {
        const view = state.mainView;
        const menu = view.editMenu;

        menu.setHeaderState('editing');
        menu.pendingSave = null;
        menu.previewContainer.replaceChildren();

        setControlsLocked(view, false);
    }

    function hasChanged(value, originalValue, dataType) {
        if (value === originalValue || (value === '' && originalValue == null)) {
            return false;
        }

        if (dataType === 'memo') {
            return originalValue?.replaceAll('\r\n', '\n') !== value;
        }

        return true;
    }

    // returns { column, payloadKey, oldValue, newValue } when the value of the editor changed, null otherwise
    // throws a UserError when the value is invalid
    async function readEditorChange(editor, isCreateMode) {
        if (editor.dataType === 'lookup') {
            const change = await editor.readChange();

            if (change == null || !hasChanged(change.value, change.originalValue, 'lookup')) {
                return null;
            }

            return {
                column: editor.navigationProperty,
                payloadKey: `${editor.navigationProperty}@odata.bind`,
                oldValue: change.originalValue,
                newValue: change.value
            };
        }

        // if not found for some reason, normalize to null to prevent issues
        const originalValue = isCreateMode ? null : (state.originalRecord[editor.fieldName] ?? null);
        const value = editor.read();

        return hasChanged(value, originalValue, editor.dataType)
            ? { column: editor.fieldName, payloadKey: editor.fieldName, oldValue: originalValue, newValue: value, describe: editor.describe }
            : null;
    }

    // returns a list of { column, payloadKey, oldValue, newValue }
    async function collectChanges(editors, isCreateMode) {
        const changes = [];

        for (const editor of editors) {
            const change = await readEditorChange(editor, isCreateMode);

            if (change) {
                changes.push(change);
            }
        }

        return changes;
    }

    function readImpersonationHeader(menu) {
        if (!menu.impersonate.checked) {
            return {};
        }

        const field = menu.impersonationField.value;
        const userId = menu.impersonationSearch.value();

        if (userId == null || userId === '') {
            throw new UserError('User impersonation was checked, but ' + field + ' is empty');
        }

        if (!guidPattern.test(userId)) {
            throw new UserError('User impersonation input error: ' + userId + ' is not a valid guid. Pick a user from the search results, or paste a guid.');
        }

        if (field === 'systemuserid') {
            return { MSCRMCallerID: userId };
        } else if (field === 'azureactivedirectoryobjectid') {
            return { CallerObjectId: userId };
        }

        throw new UserError('This should not happen. Wrong value in impersonateAnotherUserSelect: ' + field);
    }

    async function submitEdit(pluralName, id, isCreateMode) {
        const view = state.mainView;
        let changes;
        let impersonateHeader;

        try {
            changes = await collectChanges(view.editors, isCreateMode);
            impersonateHeader = readImpersonationHeader(view.editMenu);
        } catch (error) {
            if (!(error instanceof UserError)) {
                resetSubmitControls();
                throw error;
            }

            alert(error.message);
            resetSubmitControls();
            return;
        }

        if (view.editMenu.previewChanges.checked) {
            previewChanges(changes, pluralName, id, impersonateHeader, isCreateMode);
        } else {
            await commitSave(pluralName, id, changes, impersonateHeader, isCreateMode, false);
        }
    }

    function previewChanges(changes, pluralName, id, impersonateHeader, isCreateMode) {
        const view = state.mainView;

        setControlsLocked(view, true);

        // the changes are listed in the header, with 'commit save' below them
        view.editMenu.pendingSave = { changes, impersonateHeader };
        view.editMenu.setHeaderState('confirm');

        view.editMenu.previewContainer.replaceChildren(changes.length > 0
            ? createChangesTable(changes, isCreateMode)
            : el('div', {}, createMuted('no changes')));
    }

    function createChangesTable(changes, isCreateMode) {
        const table = el('table', { id: 'previewTable' });

        const columns = isCreateMode ? ['column', 'new'] : ['column', 'old', 'new'];
        // option values are shown with their label, e.g. '1 : Bill To'
        const cellText = (change, value) => value == null ? '(empty)' : change.describe?.(value) ?? String(value);

        table.append(
            el('thead', {}, el('tr', {}, columns.map(column => el('td', {}, column)))),
            el('tbody', {}, changes.map(change => el('tr', {},
                el('td', {}, change.column),
                isCreateMode ? null : el('td', {}, cellText(change, change.oldValue)),
                el('td', {}, cellText(change, change.newValue))))));

        return table;
    }

    async function commitSave(pluralName, id, changes, impersonateHeader, isCreateMode, wasPreviewEnabled) {
        const menu = state.mainView.editMenu;
        const bypassCustomPluginExecution = menu.bypassPlugins.checked;
        const bypassFlowExecution = menu.bypassFlows.checked;

        const headers = {
            ...odataJsonHeaders,
            ...(isCreateMode ? { 'Prefer': 'return=representation' } : { 'If-Match': '*' }),
            ...impersonateHeader
        };

        if (bypassCustomPluginExecution) {
            headers['MSCRM.BypassCustomPluginExecution'] = true;
        }

        if (bypassFlowExecution) {
            headers['MSCRM.SuppressCallbackRegistrationExpanderJob'] = true;
        }

        saveSettings(menu, impersonateHeader, bypassCustomPluginExecution, bypassFlowExecution, wasPreviewEnabled);

        menu.setHeaderState('saving');

        let response;

        try {
            response = await fetch(isCreateMode ? apiUrl + pluralName : apiUrl + pluralName + '(' + id + ')', {
                method: isCreateMode ? 'POST' : 'PATCH',
                headers,
                body: JSON.stringify(Object.fromEntries(changes.map(change => [change.payloadKey, change.newValue])))
            });
        } catch (error) {
            // no response at all, e.g. offline. Nothing was saved, so editing resumes
            alert(error?.message ?? String(error));
            resetSubmitControls();
            return;
        }

        // the save failed, editing resumes with the changes kept
        if (!response.ok) {
            await alertErrorResponse(response);
            resetSubmitControls();
            return;
        }

        if (isCreateMode) {
            const json = await response.json();
            const { primaryIdAttribute } = await retrieveEntityInfo(pluralName);
            window.location.href = apiUrl + pluralName + '(' + json[primaryIdAttribute] + ')#p';
        } else {
            await reloadPage(pluralName);
        }

        // the actions stay disabled until the page is replaced
    }

    async function handleCreateNewRecord(logicalName) {
        let creatableAttributes;

        try {
            creatableAttributes = await retrieveAttributes(logicalName, 'IsValidForCreate');
        } catch (error) {
            alert(error.message);
            return;
        }

        const emptyRecord = {};

        for (const attribute of creatableAttributes) {
            const isLookup = ((attribute.AttributeType === 'Lookup' || attribute.AttributeType === 'Customer') && attribute.Targets.length > 0) || attribute.AttributeType === 'Owner';
            emptyRecord[isLookup ? '_' + attribute.LogicalName + '_value' : attribute.LogicalName] = null;
        }

        // 'manually' add this in, because we want to be able to see this
        // it's not listed as creatable, but it actually is
        emptyRecord['statecode'] = null;

        await renderPanel(emptyRecord, document.body, state.currentPluralName, { isCreateMode: true });
        await editRecord(logicalName, state.currentPluralName, null, true);
    }

    async function deleteRecord(pluralName, id) {
        if (!confirm('Are you sure you want to delete this row?')) {
            return;
        }

        const response = await fetch(apiUrl + pluralName + '(' + id + ')', { method: 'DELETE' });

        if (response.status === 204) {
            if (confirm('Row was deleted. Click OK to close this page.')) {
                window.close();
            }
        } else {
            const json = await response.json();

            if (json.error) {
                alert(json.error.message);
            }
        }
    }

    async function disassociate(sendDisassociateRequest) {
        if (!confirm('Are you sure you want to disassociate this row?')) {
            return;
        }

        if (await sendDisassociateRequest()) {
            alert('Row was disassociated. This page will now reload.');
            window.location.reload();
        }
    }

    function disassociateRowManyToOne(navigationProperty) {
        return disassociate(() => {
            const recordId = location.pathname.split(')')[0].split('(')[1];
            return sendRequest(apiUrl + state.originalPluralName + '(' + recordId + ')', 'PATCH', { [navigationProperty + '@odata.bind']: null });
        });
    }

    function disassociateRowOneToMany(pluralName, id, navigationProperty) {
        return disassociate(() => sendRequest(apiUrl + pluralName + '(' + id + ')', 'PATCH', { [navigationProperty + '@odata.bind']: null }));
    }

    function disassociateRowManyToMany(pluralName, id) {
        return disassociate(() => {
            // resourcePath is the relationship of this page, e.g. accounts(id)/contactleads_association
            return sendRequest(apiUrl + resourcePath + '/$ref?$id=' + apiUrl + pluralName + '(' + id + ')', 'DELETE');
        });
    }

    async function reloadPage(pluralName) {
        if (pluralName === 'workflows') {
            window.location.reload(); // the monaco editor fails us when re-initializing, so just reload
        } else {
            await makeItPretty();
        }
    }

    // ---------------------------------------------------------------------
    // Preview
    // ---------------------------------------------------------------------

    // While previewing, the main panel scrolls by itself instead of the page. These keep the same rows in view when switching.
    function enterPreviewLayout(mainPanel) {
        if (mainPanel.classList.contains('prePreviewed')) {
            return; // already previewing another row, the main panel keeps its own scroll position
        }

        const scrolledPastPanelTop = -mainPanel.getBoundingClientRect().top;

        mainPanel.classList.add('prePreviewed');
        document.body.classList.add('bodyPreviewed');

        mainPanel.scrollTop = scrolledPastPanelTop;
    }

    function leavePreviewLayout(mainPanel) {
        const scrolledPastPanelTop = mainPanel.scrollTop;

        mainPanel.classList.remove('prePreviewed');
        document.body.classList.remove('bodyPreviewed');

        window.scrollTo(window.scrollX, mainPanel.getBoundingClientRect().top + window.scrollY + scrolledPastPanelTop);

        // the main panel is wide again
        cutOffOverflowingFields();
    }

    async function previewRecord(pluralName, id) {
        const mainPanel = state.mainView.panel;
        enterPreviewLayout(mainPanel);

        const previewPanel = el('div', { className: 'panel previewPanel prePreviewed' });
        document.body.appendChild(previewPanel);

        const response = await odataFetch(apiUrl + pluralName + '(' + id + ')', false);

        const { header } = await renderPanel(response, previewPanel, pluralName, { isPreview: true });

        const closeLink = actionLink('close', () => {
            if (document.getElementsByClassName('previewPanel').length === 1) {
                leavePreviewLayout(mainPanel);
            }

            previewPanel.remove();
        });
        closeLink.title = 'Close this preview';

        setActions(header.readActions, [closeLink]);

        // only scroll sideways to bring the preview into view (when there are multiple), never the main panel
        previewPanel.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }

    // ---------------------------------------------------------------------
    // Relationship browser
    // ---------------------------------------------------------------------

    async function handleBrowseRelationships(logicalName) {
        const relationships = await retrieveRelationships();
        if (relationships == null) {
            alert(`An error occurred while retrieving relationships. Cannot continue.`);
            return;
        }

        const relationshipsDiv = el('div', { className: 'relationshipList' });
        const filterInput = el('input', {
            type: 'text',
            on: { input: () => renderRelationships(relationshipsDiv, relationships, filterInput.value, logicalName) }
        });

        document.body.replaceChildren(el('pre', { id: 'relationshipBrowser' },
            el('button', { className: 'closeRelationshipsButton', on: { click: () => window.location.reload() } }, 'Close relationships'),
            el('h3', {}, 'Filter relationships'),
            filterInput,
            relationshipsDiv));

        renderRelationships(relationshipsDiv, relationships, null, logicalName);

        filterInput.focus();
    }

    function filterRelationships(relationships, fields, filter) {
        return relationships.filter(r => fields.some(field => r[field]?.toLowerCase()?.includes(filter)));
    }

    function renderRelationships(container, relationships, filter, logicalName) {
        let manyToMany = relationships.ManyToManyRelationships;
        let oneToMany = relationships.OneToManyRelationships;
        let manyToOne = relationships.ManyToOneRelationships;

        if (filter) {
            const lowerCaseFilter = filter.toLowerCase();

            manyToMany = filterRelationships(manyToMany, relationshipFilterFields.manyToMany, lowerCaseFilter);
            oneToMany = filterRelationships(oneToMany, relationshipFilterFields.oneToMany, lowerCaseFilter);
            manyToOne = filterRelationships(manyToOne, relationshipFilterFields.oneToMany, lowerCaseFilter);
        }

        container.replaceChildren();
        appendChildren(container, [
            el('h2', {}, 'Many to Many Relationships'),
            manyToMany.map(r => createManyToManyRelationshipLink(r, logicalName)),
            el('h2', {}, 'Many to One Relationships (lookups)'),
            manyToOne.map(r => createManyToOneRelationshipLink(r, logicalName)),
            el('h2', {}, 'One to Many Relationships'),
            oneToMany.map(r => createOneToManyRelationshipLink(r, logicalName))
        ]);
    }

    function createManyToManyRelationshipLink(relationship, logicalName) {
        if (relationship.Entity1LogicalName === logicalName) {
            return createRelationshipLink(relationship.Entity1NavigationPropertyName);
        } else if (relationship.Entity2LogicalName === logicalName) {
            return createRelationshipLink(relationship.Entity2NavigationPropertyName);
        }

        alert(`Could find the navigation property for many to many relationship ${relationship.SchemaName}`);
        return null;
    }

    function createManyToOneRelationshipLink(relationship, logicalName) {
        if (relationship.ReferencingEntity !== logicalName) {
            alert(`Could find the navigation property for many to one relationship '${relationship.SchemaName}'`);
            return null;
        }

        const navigationProperty = relationship.ReferencingEntityNavigationPropertyName;
        const link = createRelationshipLink(navigationProperty);

        // there is nothing to browse when the lookup is empty
        if (state.originalRecord['_' + navigationProperty + '_value'] == null && !state.foundNavigationProperties.includes(navigationProperty)) {
            link.removeAttribute('href');
            link.classList.add('disabledLink');
        }

        return link;
    }

    function createOneToManyRelationshipLink(relationship, logicalName) {
        if (relationship.ReferencedEntity === logicalName) {
            return createRelationshipLink(relationship.ReferencedEntityNavigationPropertyName);
        }

        alert(`Could find the navigation property for one to many relationship '${relationship.SchemaName}'`);
        return null;
    }

    function createRelationshipLink(navigationProperty) {
        return el('a', { className: 'relationshipLink', target: '_blank', href: apiUrl + resourcePath + '/' + navigationProperty + '#pr' }, navigationProperty);
    }

    // ---------------------------------------------------------------------
    // Flow editor (monaco)
    // ---------------------------------------------------------------------

    function checkIfJsonViewerEnabled() {
        try {
            if (navigator.userAgent.match(/edg/i)) {
                return document.body.getAttribute('data-code-mirror') != null || document.getElementById('settings_button') != null || document.getElementById('code_folding') != null;
            }
        } catch {
            // do nothing
        }
        return false;
    }

    function loadPageScript(path, onLoad) {
        document.head.appendChild(el('script', { type: 'text/javascript', src: chrome.runtime.getURL(path), on: onLoad ? { load: onLoad } : {} }));
    }

    // Adds 'edit flow' to the actions in the header. It is disabled until the editor has loaded:
    // the editor runs in the page context (initMonaco.js), which activates the link and handles its clicks.
    function createMonacoEditorControls(mainPanel, header, recordId, clientdata) {
        if (checkIfJsonViewerEnabled()) {
            header.readActions.append(el('span', { className: 'muted', title: 'Currently, editing Flows is only possible in Chrome. Work in progress.' }, 'edit flow'));
            return;
        }

        header.readActions.append(el('a', {
            className: 'editFlowLink disabled',
            href: '#',
            title: 'Loading the flow editor…',
            on: { click: (e) => e.preventDefault() }
        }, 'edit flow'));

        // the editor runs in the page context, pass the data it needs through the dataset
        Object.assign(mainPanel.dataset, {
            chromeRuntimeUrl: chrome.runtime.getURL(''),
            flowName: state.originalRecord.name,
            recordId,
            apiUrl,
            clientdata
        });

        loadPageScript('libs/monaco/loader.js', () => loadPageScript('libs/monaco/initMonaco.js'));
    }

    // ---------------------------------------------------------------------
    // Find
    // ---------------------------------------------------------------------

    /*
     * Find builds a FetchXML query on the table of the page: a filter, the columns, the sort and the rows per page.
     * The query lives in the url as ?fetchXml=: 'run' opens it with #pq, which shows the rows with find open above them.
     * So back, bookmarks and shared links work, and find keeps nothing of its own between pages.
     * Find also opens the query of a view (?savedQuery= or ?userQuery=), and reads an OData query ($filter, $select, ...),
     * which it runs as FetchXML from then on.
     *
     * The filter is a tree of nodes:
     *   group:     { kind: 'group', match, children }               match: 'all', 'any' or 'none' of the children match
     *   condition: { kind: 'condition', column, operator, value, values, valueColumn }   operator: a FetchXML operator
     *   lookup:    { kind: 'lookup', navigation, match, children }   conditions on the row a lookup column points to
     *   related:   { kind: 'related', navigation, quantifier, match, children }
     *              conditions on the rows which point to this row, quantifier: 'any', 'all' or 'none' of them match
     * Lookups and related rows are written as link-entity elements inside the filter, with link-type any, not any or all.
     * FetchXML has no 'not': a group of which none match is written with the opposite of each of its conditions.
     * writeFetch writes the query as FetchXML, readFetch reads it back.
     */

    const findHash = '#pq';
    const findCachePrefix = 'pfwaFind:';
    const layoutStorageKey = 'pfwaCollectionLayout';
    const maxUrlLength = 32768; // of a GET request to the Web API

    // the operators which compare a column with a value, or with another column of the same row (valueof)
    const comparisonOperators = ['eq', 'ne', 'gt', 'ge', 'lt', 'le'];

    // contains is not a FetchXML operator: it is written as like '%value%'
    const likeOperators = { 'contains': 'like', 'not-contain': 'not-like' };

    // find escapes the wildcards in the values of these operators, so a value is matched as it was typed
    const wildcardOperators = ['contains', 'not-contain', 'begins-with', 'not-begin-with', 'ends-with', 'not-end-with'];

    const dateOperators = ['today', 'yesterday', 'tomorrow', 'this-week', 'this-month', 'this-year', 'last-week', 'last-month', 'last-year', 'next-week', 'next-month', 'next-year', 'last-seven-days', 'next-seven-days'];
    const dateXOperators = ['last-x-hours', 'last-x-days', 'last-x-weeks', 'last-x-months', 'last-x-years', 'next-x-hours', 'next-x-days', 'next-x-weeks', 'next-x-months', 'next-x-years', 'olderthan-x-minutes', 'olderthan-x-hours', 'olderthan-x-days', 'olderthan-x-weeks', 'olderthan-x-months', 'olderthan-x-years'];
    const fiscalOperators = ['this-fiscal-year', 'this-fiscal-period', 'last-fiscal-year', 'last-fiscal-period', 'next-fiscal-year', 'next-fiscal-period'];
    const fiscalXOperators = ['last-x-fiscal-years', 'last-x-fiscal-periods', 'next-x-fiscal-years', 'next-x-fiscal-periods'];
    const userOperators = ['eq-userid', 'ne-userid', 'eq-userteams', 'eq-useroruserteams', 'eq-useroruserhierarchy', 'eq-useroruserhierarchyandteams', 'eq-businessid', 'ne-businessid', 'eq-userlanguage'];
    const listOperators = ['in', 'not-in', 'contain-values', 'not-contain-values'];
    const pairOperators = ['between', 'not-between', 'in-fiscal-period-and-year', 'in-or-before-fiscal-period-and-year', 'in-or-after-fiscal-period-and-year'];
    const oneValueOperators = [...comparisonOperators, ...Object.keys(likeOperators), 'like', 'not-like', 'begins-with', 'not-begin-with', 'ends-with', 'not-end-with',
        'on', 'on-or-after', 'on-or-before', 'above', 'under', 'not-under', 'eq-or-above', 'eq-or-under', 'in-fiscal-year', 'in-fiscal-period'];
    const noValueOperators = ['null', 'not-null', ...dateOperators, ...fiscalOperators, ...userOperators];
    const knownOperators = new Set([...oneValueOperators, ...noValueOperators, ...dateXOperators, ...fiscalXOperators, ...listOperators, ...pairOperators]);

    // FetchXML has no 'not', so a condition in a group of which none match is written as its opposite.
    // These are exact opposites, also for rows without a value: neither 'eq' nor 'ne' matches those.
    const oppositeOperators = new Map([
        ['eq', 'ne'], ['gt', 'le'], ['ge', 'lt'], ['like', 'not-like'], ['contains', 'not-contain'], ['begins-with', 'not-begin-with'], ['ends-with', 'not-end-with'],
        ['in', 'not-in'], ['between', 'not-between'], ['null', 'not-null'], ['contain-values', 'not-contain-values'], ['eq-userid', 'ne-userid'],
        ['eq-businessid', 'ne-businessid'], ['under', 'not-under'],
    ].flatMap(([a, b]) => [[a, b], [b, a]]));

    const findOperatorLabels = {
        'eq': 'equals', 'ne': 'does not equal', 'gt': 'is greater than', 'ge': 'is greater than or equal to', 'lt': 'is less than', 'le': 'is less than or equal to',
        'contains': 'contains', 'not-contain': 'does not contain', 'begins-with': 'begins with', 'not-begin-with': 'does not begin with', 'ends-with': 'ends with', 'not-end-with': 'does not end with',
        'like': 'is like', 'not-like': 'is not like',
        'null': 'does not contain data', 'not-null': 'contains data',
        'in': 'is one of', 'not-in': 'is not one of', 'between': 'is between', 'not-between': 'is not between',
        'contain-values': 'contains', 'not-contain-values': 'does not contain',
        'on': 'on', 'on-or-after': 'on or after', 'on-or-before': 'on or before',
        'last-seven-days': 'in the last 7 days', 'next-seven-days': 'in the next 7 days',
        'eq-userid': 'equals current user', 'ne-userid': 'does not equal current user', 'eq-userteams': `equals current user's teams`,
        'eq-useroruserteams': 'equals current user or their teams', 'eq-useroruserhierarchy': 'equals current user or their reporting hierarchy',
        'eq-businessid': `equals current user's business unit`, 'ne-businessid': `does not equal current user's business unit`,
    };

    // for dates, greater and less than read as after and before
    const dateOperatorLabels = { gt: 'after', ge: 'on or after the time', lt: 'before', le: 'on or before the time' };

    // e.g. last-x-days => 'in the last x days', this-week => 'this week'
    function operatorLabel(operator, type) {
        if (type === 'date' && dateOperatorLabels[operator]) {
            return dateOperatorLabels[operator];
        }

        return findOperatorLabels[operator] ?? operator
            .replace(/^last-x-/, 'in the last x ')
            .replace(/^next-x-/, 'in the next x ')
            .replace(/^olderthan-x-/, 'older than x ')
            .replaceAll('-', ' ');
    }

    // what an operator compares with: nothing, one value, a number of units, two values or a list of values.
    // An operator find does not know, e.g. from a view, keeps the values it was read with.
    function findValueKind(operator, node) {
        if (noValueOperators.includes(operator)) {
            return 'none';
        } else if (dateXOperators.includes(operator) || fiscalXOperators.includes(operator)) {
            return 'x';
        } else if (pairOperators.includes(operator)) {
            return 'two';
        } else if (listOperators.includes(operator)) {
            return 'list';
        } else if (knownOperators.has(operator) || node == null) {
            return 'one';
        }
        return node.values?.length ? 'list' : node.value ? 'one' : 'none';
    }

    // the operators which can be used on a column, as Advanced Find offers them
    function findOperatorsFor(type, column) {
        const empty = ['not-null', 'null'];
        const targets = column?.targets ?? [];

        switch (type) {
            case 'text': return ['eq', 'ne', 'contains', 'not-contain', 'begins-with', 'not-begin-with', 'ends-with', 'not-end-with', 'like', 'not-like', 'in', 'not-in', ...empty];
            case 'number': return ['eq', 'ne', 'gt', 'ge', 'lt', 'le', 'between', 'not-between', 'in', 'not-in', ...empty];
            case 'date': return ['on', 'on-or-after', 'on-or-before', 'gt', 'lt', ...dateOperators, ...dateXOperators, 'between', ...empty];
            case 'choice': return ['eq', 'ne', 'in', 'not-in', ...empty];
            case 'choices': return ['contain-values', 'not-contain-values', ...empty];
            case 'id': return ['eq', 'ne', 'in', 'not-in', ...empty];
            case 'lookup': return [
                'eq', 'ne', 'in', 'not-in',
                ...(targets.includes('systemuser') ? ['eq-userid', 'ne-userid'] : []),
                ...(targets.includes('team') ? ['eq-userteams', 'eq-useroruserteams'] : []),
                ...(targets.includes('businessunit') ? ['eq-businessid', 'ne-businessid'] : []),
                ...empty];
            default: return ['eq', 'ne', ...empty];
        }
    }

    // ---------------------------------------------------------------------
    // Find: metadata
    // ---------------------------------------------------------------------

    // the types of columns find knows how to filter on, from the AttributeType of a column
    function findColumnType(attribute) {
        switch (attribute.AttributeType) {
            case 'String': case 'Memo': case 'EntityName': return 'text';
            case 'Integer': case 'BigInt': case 'Decimal': case 'Double': case 'Money': return 'number';
            case 'DateTime': return 'date';
            case 'Boolean': return 'boolean';
            case 'Picklist': case 'State': case 'Status': return 'choice';
            case 'Lookup': case 'Customer': case 'Owner': return 'lookup';
            case 'Uniqueidentifier': return 'id';
            case 'Virtual': return attribute.AttributeTypeName?.Value === 'MultiSelectPicklistType' ? 'choices' : null;
            default: return null; // e.g. files, images and party lists
        }
    }

    const findTypeLabels = { text: 'text', number: 'number', date: 'date and time', boolean: 'yes or no', choice: 'choice', choices: 'choices', lookup: 'lookup', id: 'unique identifier' };

    const findTables = new Map(); // logical name => promise of the table, a failed load is retried the next time

    function retrieveFindTable(logicalName) {
        if (!findTables.has(logicalName)) {
            const promise = loadFindTable(logicalName);
            promise.catch(() => findTables.delete(logicalName));
            findTables.set(logicalName, promise);
        }

        return findTables.get(logicalName);
    }

    // a table as find needs it: its columns with their types, the targets of its lookups and the options of its choices,
    // the lookups to filter through and the related rows to filter on, with the columns which join them
    async function loadFindTable(logicalName) {
        if (!/^[a-z0-9_]+$/i.test(logicalName)) {
            throw new Error('unknown table: ' + logicalName);
        }

        const definition = `${apiUrl}EntityDefinitions(LogicalName='${logicalName}')`;
        const relationshipsQuery = '?$select=LogicalName&$expand='
            + 'ManyToOneRelationships($select=ReferencingAttribute,ReferencingEntityNavigationPropertyName,ReferencedEntity,ReferencedAttribute),'
            + 'OneToManyRelationships($select=ReferencedEntityNavigationPropertyName,ReferencingEntity,ReferencingAttribute,ReferencedAttribute),'
            + 'ManyToManyRelationships($select=Entity1LogicalName,Entity2LogicalName,Entity1NavigationPropertyName,Entity2NavigationPropertyName,IntersectEntityName,Entity1IntersectAttribute,Entity2IntersectAttribute)';

        const [entity, attributesJson, lookupsJson, relationshipsJson, ...optionSetAttributes] = await Promise.all([
            findEntityByLogicalName(logicalName),
            odataFetch(`${definition}/Attributes?$select=LogicalName,AttributeType,AttributeTypeName,AttributeOf,DisplayName,IsValidForAdvancedFind&$filter=IsValidForRead eq true`, true),
            odataFetch(`${definition}/Attributes/Microsoft.Dynamics.CRM.LookupAttributeMetadata?$select=LogicalName,Targets`, true),
            odataFetch(definition + relationshipsQuery, true),
            ...['PicklistAttributeMetadata', 'MultiSelectPicklistAttributeMetadata', 'StateAttributeMetadata', 'StatusAttributeMetadata', 'BooleanAttributeMetadata']
                .map(metadataType => retrieveOptionSetAttributes(logicalName, metadataType)),
        ]);

        if (relationshipsJson.error) {
            throw new Error(relationshipsJson.error.message);
        }

        const targets = new Map(readMetadataRows(lookupsJson).map(a => [a.LogicalName, a.Targets ?? []]));
        const optionSets = new Map(optionSetAttributes.flat().map(a => [a.LogicalName, a.GlobalOptionSet ?? a.OptionSet]));
        const columns = new Map();

        // AttributeOf is set for helper columns like 'owneridname', those cannot be filtered on
        for (const attribute of readMetadataRows(attributesJson)) {
            const type = findColumnType(attribute);

            if (type == null || attribute.AttributeOf != null) {
                continue;
            }

            columns.set(attribute.LogicalName, {
                name: attribute.LogicalName,
                type,
                label: attribute.DisplayName?.UserLocalizedLabel?.Label ?? null,
                hiddenInAdvancedFind: attribute.IsValidForAdvancedFind?.Value === false,
                targets: targets.get(attribute.LogicalName) ?? [],
                optionSet: optionSets.get(attribute.LogicalName) ?? null,
            });
        }

        // a lookup of this table: <link-entity name="table" from="targetAttribute" to="column">
        const lookups = (relationshipsJson.ManyToOneRelationships ?? [])
            .filter(r => r.ReferencingEntityNavigationPropertyName)
            .map(r => ({ navigation: r.ReferencingEntityNavigationPropertyName, table: r.ReferencedEntity, column: r.ReferencingAttribute, targetAttribute: r.ReferencedAttribute }));

        // rows of another table which point to this one: <link-entity name="table" from="column" to="parentAttribute">
        const collections = (relationshipsJson.OneToManyRelationships ?? [])
            .filter(r => r.ReferencedEntityNavigationPropertyName)
            .map(r => ({ navigation: r.ReferencedEntityNavigationPropertyName, table: r.ReferencingEntity, column: r.ReferencingAttribute, parentAttribute: r.ReferencedAttribute }));

        // many to many: through the intersect table, <link-entity name="intersect" from="intersectFrom"><link-entity name="table" to="intersectTo">.
        // A relationship of a table with itself has both sides.
        for (const r of relationshipsJson.ManyToManyRelationships ?? []) {
            const sides = [[r.Entity1LogicalName, r.Entity1NavigationPropertyName, r.Entity2LogicalName, r.Entity1IntersectAttribute, r.Entity2IntersectAttribute],
                [r.Entity2LogicalName, r.Entity2NavigationPropertyName, r.Entity1LogicalName, r.Entity2IntersectAttribute, r.Entity1IntersectAttribute]];

            for (const [self, navigation, other, intersectFrom, intersectTo] of sides) {
                if (self === logicalName && navigation) {
                    collections.push({ navigation, table: other, manyToMany: true, intersect: r.IntersectEntityName, intersectFrom, intersectTo });
                }
            }
        }

        const byName = (a, b) => (a.column ?? a.table).localeCompare(b.column ?? b.table) || a.table.localeCompare(b.table);

        return {
            logicalName,
            entitySetName: entity?.EntitySetName,
            primaryIdAttribute: entity?.PrimaryIdAttribute ?? logicalName + 'id',
            columns: new Map([...columns].sort(([a], [b]) => a.localeCompare(b))),
            lookups: lookups.sort(byName),
            collections: collections.sort((a, b) => a.table.localeCompare(b.table) || (a.column ?? a.intersect).localeCompare(b.column ?? b.intersect)),
            lookupByNavigation: new Map(lookups.map(l => [l.navigation, l])),
            collectionByNavigation: new Map(collections.map(c => [c.navigation, c])),
        };
    }

    // the table of every node with children: the root and groups are on the table of their parent,
    // a lookup on the table it points to, related rows on their own table. Null when it is not known.
    const findNodeTables = new WeakMap();

    async function resolveFindTables(node, table) {
        findNodeTables.set(node, table);

        await Promise.all((node.children ?? []).filter(child => child.children).map(async child => {
            let childTable = table;

            if (child.kind === 'lookup' || child.kind === 'related') {
                const relationship = child.kind === 'lookup'
                    ? table?.lookupByNavigation.get(child.navigation)
                    : table?.collectionByNavigation.get(child.navigation);

                childTable = relationship ? await retrieveFindTable(relationship.table).catch(() => null) : null;
            }

            await resolveFindTables(child, childTable);
        }));
    }

    // ---------------------------------------------------------------------
    // Find: FetchXML elements
    // ---------------------------------------------------------------------

    // An element of FetchXML: { name, attributes: [[name, value]], children, text }. Attributes without a value are left out.
    function xmlElement(name, attributes = {}, children = [], text = null) {
        return {
            name,
            attributes: Object.entries(attributes).filter(([, value]) => value != null && value !== ''),
            children: children.filter(Boolean),
            text,
        };
    }

    // attribute values are between double quotes, so a ' stays readable
    function escapeXml(text) {
        return String(text).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
    }

    // compact for the url, or indented to read
    function renderXml(element, pretty = false, depth = 0) {
        const indent = pretty ? '  '.repeat(depth) : '';
        const attributes = element.attributes.map(([name, value]) => ` ${name}="${escapeXml(value)}"`).join('');

        if (element.text != null) {
            return `${indent}<${element.name}${attributes}>${escapeXml(element.text)}</${element.name}>`;
        }

        if (element.children.length === 0) {
            return `${indent}<${element.name}${attributes}${pretty ? ' />' : '/>'}`;
        }

        const children = element.children.map(child => renderXml(child, pretty, depth + 1));

        return pretty
            ? `${indent}<${element.name}${attributes}>\n${children.join('\n')}\n${indent}</${element.name}>`
            : `<${element.name}${attributes}>${children.join('')}</${element.name}>`;
    }

    // an element of a parsed document as a FetchXML element, e.g. a link-entity which is kept as it is
    function fromDomElement(node) {
        const element = xmlElement(node.tagName, Object.fromEntries([...node.attributes].map(a => [a.name, a.value])), [...node.children].map(fromDomElement));

        if (node.children.length === 0 && node.textContent !== '') {
            element.text = node.textContent;
        }

        return element;
    }

    function parseXml(text) {
        const doc = new DOMParser().parseFromString(text, 'application/xml');

        if (doc.getElementsByTagName('parsererror').length) {
            throw new Error('the FetchXML is not valid XML');
        }

        return doc;
    }

    // matched as typed: % _ and [ are wildcards in like, begins-with and ends-with, [%] is a %
    function escapeWildcards(text) {
        return text.replace(/[%_[]/g, '[$&]');
    }

    function unescapeWildcards(text) {
        return text.replace(/\[([%_[])\]/g, '$1');
    }

    function hasWildcards(text) {
        return /[%_[]/.test(text.replace(/\[[%_[]\]/g, ''));
    }

    // ---------------------------------------------------------------------
    // Find: writing FetchXML
    // ---------------------------------------------------------------------

    const datePattern = /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:\d{2})?)?$/;
    const numberPattern = /^-?\d+(\.\d+)?$/;

    // _parentcustomerid_value, as OData names a lookup, is the column parentcustomerid
    function stripLookupProperty(name) {
        return /^_.+_value$/.test(name) ? lookupFieldName(name) : name;
    }

    // The query as FetchXML, and the problems which keep it from running, e.g. a missing value
    function writeFetch(find) {
        const problems = [];
        const scope = { table: find.table };

        const columns = find.columns.map(stripLookupProperty);
        const orders = find.sort.filter(s => s.column).map(s => xmlElement('order', { attribute: stripLookupProperty(s.column), descending: s.direction === 'desc' ? 'true' : null }));
        const filter = writeGroupElement(find.filter, scope, false, problems);

        const rows = String(find.rows ?? '').trim();
        if (rows && (!/^\d+$/.test(rows) || rows === '0' || Number(rows) > 5000)) {
            problems.push('rows per page: needs a whole number up to 5000');
        }

        const entity = xmlElement('entity', { name: find.logicalName }, [
            ...(columns.length ? columns.map(name => xmlElement('attribute', { name })) : [xmlElement('all-attributes')]),
            ...orders,
            filter,
            ...find.kept,
        ]);

        const fetch = xmlElement('fetch', { count: rows, returntotalrecordcount: find.count ? 'true' : null, ...find.fetchAttributes }, [entity]);

        return { element: fetch, problems };
    }

    // A filter of the children of a group. negated writes the opposite of the group, as FetchXML has no 'not':
    // none of [a, b] is all of [not a, not b], the opposite of all of [a, b] is any of [not a, not b].
    function writeGroupElement(group, scope, negated, problems) {
        const negateChildren = (group.match === 'none') !== negated;
        const isOr = (group.match === 'any') !== negated;
        const children = group.children.map(child => writeNodeElement(child, scope, negateChildren, problems)).filter(Boolean);

        if (children.length === 0) {
            return null;
        }

        // a filter of only a filter is that filter
        if (children.length === 1 && children[0].name === 'filter') {
            return children[0];
        }

        return xmlElement('filter', { type: isOr ? 'or' : 'and' }, children);
    }

    function writeNodeElement(node, scope, negated, problems) {
        switch (node.kind) {
            case 'condition':
                return writeConditionElement(node, scope, negated, problems);
            case 'group':
                return writeGroupElement(node, { table: findNodeTables.get(node) ?? scope.table }, negated, problems);
            case 'lookup':
                return writeLookupElement(node, scope, negated, problems);
            case 'related':
                return writeRelatedElement(node, scope, negated, problems);
        }
        return null;
    }

    // conditions on the row a lookup points to: <link-entity link-type="any"> in the filter, 'not any' for its opposite
    function writeLookupElement(node, scope, negated, problems) {
        const lookup = scope.table?.lookupByNavigation.get(node.navigation);
        const table = findNodeTables.get(node) ?? null;

        if (!lookup) {
            problems.push(`${node.navigation} is not a lookup of ${scope.table?.logicalName ?? 'this table'}`);
            return null;
        }

        const filter = writeGroupElement(node, { table }, false, problems);

        return xmlElement('link-entity', {
            name: lookup.table,
            from: lookup.targetAttribute ?? table?.primaryIdAttribute,
            to: lookup.column,
            'link-type': negated ? 'not any' : 'any'
        }, [filter]);
    }

    // Conditions on related rows. The FetchXML link types: any, not any, and all, which means:
    // related rows exist, and none of them match the filter. So 'all related rows match' is written with the opposite filter.
    function writeRelatedElement(node, scope, negated, problems) {
        const relationship = scope.table?.collectionByNavigation.get(node.navigation);
        const table = findNodeTables.get(node) ?? null;

        if (!relationship) {
            problems.push(`${node.navigation} is not a relationship of ${scope.table?.logicalName ?? 'this table'}`);
            return null;
        }

        const label = describeRelationship(relationship);
        const quantifier = negated ? { any: 'none', none: 'any', all: 'not all' }[node.quantifier] : node.quantifier;
        const link = (linkType, filter) => writeRelatedLink(relationship, scope.table, table, linkType, filter);

        if (quantifier === 'any' || quantifier === 'none') {
            return link(quantifier === 'any' ? 'any' : 'not any', writeGroupElement(node, { table }, false, problems));
        }

        const oppositeFilter = writeGroupElement(node, { table }, true, problems);

        if (!oppositeFilter) {
            problems.push(`${label}: add the conditions all related rows match`);
            return null;
        }

        if (relationship.manyToMany) {
            problems.push(`${label}: 'all related rows match' is not available for a many-to-many relationship`);
            return null;
        }

        // not all of them match: there are no related rows, or one which does not match
        return quantifier === 'all'
            ? link('all', oppositeFilter)
            : xmlElement('filter', { type: 'or' }, [link('not any', null), link('any', oppositeFilter)]);
    }

    function writeRelatedLink(relationship, parentTable, table, linkType, filter) {
        if (relationship.manyToMany) {
            return xmlElement('link-entity', { name: relationship.intersect, from: relationship.intersectFrom, to: parentTable.primaryIdAttribute, 'link-type': linkType, intersect: 'true' }, [
                xmlElement('link-entity', { name: relationship.table, from: table?.primaryIdAttribute ?? relationship.table + 'id', to: relationship.intersectTo }, [filter])
            ]);
        }

        return xmlElement('link-entity', { name: relationship.table, from: relationship.column, to: relationship.parentAttribute ?? parentTable.primaryIdAttribute, 'link-type': linkType }, [filter]);
    }

    // e.g. 'contact via parentcustomerid', or 'systemuser via teammembership'
    function describeRelationship(relationship) {
        return `${relationship.table} via ${relationship.column ?? relationship.intersect}`;
    }

    function writeConditionElement(node, scope, negated, problems) {
        const column = scope.table?.columns.get(node.column);
        const type = column?.type ?? node.literalType ?? 'text';
        const problem = message => problems.push(`${node.column} ${operatorLabel(node.operator, type)}: ${message}`);
        let operator = node.operator;

        if (negated) {
            operator = oppositeOperators.get(node.operator);

            if (!operator) {
                problem(`cannot be in a group of which none match: FetchXML has no opposite of ${node.operator}`);
                return null;
            }
        }

        const attributes = { attribute: node.column, operator: likeOperators[operator] ?? operator };
        const children = [];
        const kind = findValueKind(node.operator, node);
        const isKnown = knownOperators.has(node.operator);

        if (node.valueColumn != null) {
            // a column of the same row, e.g. modifiedon gt createdon
            if (!node.valueColumn) {
                problem('needs a column to compare with');
            }
            attributes.valueof = node.valueColumn;
        } else if (kind === 'one') {
            let value = isKnown ? checkValue(type, node.value, problem) : node.value;

            if (wildcardOperators.includes(operator)) {
                value = escapeWildcards(value);
            }
            if (likeOperators[operator]) {
                value = `%${value}%`;
            }
            attributes.value = value;

            // the name of the row a lookup points to, as Advanced Find writes it
            if (type === 'lookup' && node.valueName) {
                attributes.uiname = node.valueName;
                attributes.uitype = node.valueTable ?? (column?.targets.length === 1 ? column.targets[0] : null);
            }
        } else if (kind === 'x') {
            const value = String(node.value ?? '').trim();
            if (!/^\d+$/.test(value)) {
                problem('needs a whole number');
            }
            attributes.value = value;
        } else if (kind === 'two' || kind === 'list') {
            const values = (node.values ?? []).map(v => isKnown ? checkValue(type === 'choices' ? 'choice' : type, v, problem) : v);

            if (kind === 'two' && values.length !== 2) {
                problem('needs two values');
            } else if (values.length === 0) {
                problem('needs at least one value');
            }
            children.push(...values.map(value => xmlElement('value', {}, [], value)));
        }

        return xmlElement('condition', attributes, children);
    }

    // checks a value for the type of its column, returns it trimmed (text as is)
    function checkValue(type, value, problem) {
        const raw = value == null ? '' : String(value);
        const text = type === 'text' ? raw : raw.trim();

        if (text === '') {
            problem('needs a value');
        } else if (type === 'number' && !numberPattern.test(text)) {
            problem('needs a number');
        } else if (type === 'date' && !datePattern.test(text)) {
            problem('needs a date, e.g. 2026-01-31');
        } else if (type === 'choice' && !/^-?\d+$/.test(text)) {
            problem('needs the number of a choice');
        } else if ((type === 'lookup' || type === 'id') && !guidPattern.test(stripBraces(text))) {
            problem('needs an id');
        } else if (type === 'boolean' && text !== '0' && text !== '1') {
            problem('needs 0 or 1');
        }

        return type === 'lookup' || type === 'id' ? stripBraces(text) : text;
    }

    // ---------------------------------------------------------------------
    // Find: reading FetchXML
    // ---------------------------------------------------------------------

    // Reads a FetchXML query into find. Throws when it uses something find cannot show, then it is edited as text.
    // Link-entities which only return columns, e.g. those of a view, are kept as they are.
    async function readFetch(text, table) {
        const fetch = parseXml(text).documentElement;
        const entity = fetch.tagName === 'fetch' ? [...fetch.children].find(child => child.tagName === 'entity') : null;

        if (entity == null) {
            throw new Error('the FetchXML has no <fetch><entity>');
        }
        if (fetch.getAttribute('aggregate') === 'true') {
            throw new Error('find cannot show a query with aggregates');
        }
        if (table && entity.getAttribute('name') !== table.logicalName) {
            throw new Error(`the FetchXML queries ${entity.getAttribute('name')}, this page shows ${table.logicalName}`);
        }

        const query = { columns: [], sort: [], rows: '', count: false, fetchAttributes: {}, kept: [] };

        for (const { name, value } of fetch.attributes) {
            if (name === 'count' || name === 'top') {
                query.rows = value; // a page of this size is the same rows as top, and it can be followed by the next page
            } else if (name === 'returntotalrecordcount') {
                query.count = value === 'true';
            } else if (name !== 'page' && name !== 'paging-cookie') {
                query.fetchAttributes[name] = value;
            }
        }

        let filter = null;
        const joins = [];

        for (const child of entity.children) {
            switch (child.tagName) {
                case 'attribute':
                    if (child.attributes.length !== 1 || !child.getAttribute('name')) {
                        throw new Error('find cannot show columns with an alias or an aggregate');
                    }
                    query.columns.push(child.getAttribute('name'));
                    break;
                case 'all-attributes':
                    break;
                case 'order':
                    if (!child.getAttribute('attribute') || child.getAttribute('alias')) {
                        throw new Error('find cannot show a sort on an alias');
                    }
                    query.sort.push({ column: child.getAttribute('attribute'), direction: child.getAttribute('descending') === 'true' ? 'desc' : 'asc' });
                    break;
                case 'filter':
                    filter = await readFilterElement(child, table);
                    break;
                case 'link-entity': {
                    const node = await readJoin(child, table);
                    if (node) {
                        joins.push(node);
                    } else {
                        query.kept.push(fromDomElement(child));
                    }
                    break;
                }
                default:
                    throw new Error(`find cannot show <${child.tagName}>`);
            }
        }

        // an inner join with a filter also has to match, next to the filter of the table
        filter ??= newGroup('all');
        query.filter = joins.length === 0 ? filter
            : filter.match === 'all' ? newGroup('all', [...filter.children, ...joins])
                : newGroup('all', [filter, ...joins]);

        return query;
    }

    // A link-entity of the table outside the filter: an inner join with conditions is read as conditions on a lookup
    // or on related rows. Returns null for a join which only returns columns, e.g. an outer join in a view, which is kept.
    async function readJoin(element, table) {
        const linkType = element.getAttribute('link-type') ?? 'inner';
        const hasFilter = element.getElementsByTagName('filter').length > 0;
        const hasColumns = element.querySelector('attribute, all-attributes, order') != null;

        if (linkType === 'outer' || !hasFilter) {
            return null;
        }
        if (hasColumns) {
            throw new Error(`find cannot show a link-entity ${element.getAttribute('name')} with both columns and conditions`);
        }

        return readLink(element, table);
    }

    function newGroup(match, children = []) {
        return { kind: 'group', match, children };
    }

    async function readFilterElement(element, table) {
        const children = [];

        for (const child of element.children) {
            if (child.tagName === 'condition') {
                children.push(readCondition(child, table));
            } else if (child.tagName === 'filter') {
                children.push(await readFilterElement(child, table));
            } else if (child.tagName === 'link-entity') {
                children.push(await readLink(child, table));
            } else {
                throw new Error(`find cannot show <${child.tagName}> in a filter`);
            }
        }

        return newGroup(element.getAttribute('type') === 'or' ? 'any' : 'all', children);
    }

    // What a link type means for the related rows. Inner joins (and their variants) have at least one matching row,
    // 'not all' is the same as any, see the FetchXML documentation.
    const linkQuantifiers = { 'any': 'any', 'not any': 'none', 'all': 'all', 'not all': 'any', 'inner': 'any', 'exists': 'any', 'in': 'any', 'matchfirstrowusingcrossapply': 'any' };

    // a link-entity as conditions on the row a lookup points to, or on related rows
    async function readLink(element, table) {
        const name = element.getAttribute('name');
        const from = element.getAttribute('from');
        const to = element.getAttribute('to');
        const quantifier = linkQuantifiers[element.getAttribute('link-type') ?? 'inner'];

        if (quantifier == null) {
            throw new Error(`find cannot show a link-entity ${name} with link-type ${element.getAttribute('link-type')} here`);
        }

        const lookup = table?.lookups.find(l => l.table === name && l.column === to && (!from || from === l.targetAttribute));
        const collection = lookup ? null : table?.collections.find(c => !c.manyToMany && c.table === name && c.column === from && (!to || to === c.parentAttribute));
        const manyToMany = lookup || collection ? null : table?.collections.find(c => c.manyToMany && c.intersect === name && (!from || from === c.intersectFrom));
        const relationship = lookup ?? collection ?? manyToMany;

        if (relationship == null) {
            throw new Error(`find does not know the relationship of link-entity ${name} (from ${from}, to ${to})`);
        }

        // many to many: the conditions are on the table behind the intersect table
        let content = element;
        if (manyToMany) {
            const links = [...element.children].filter(child => child.tagName === 'link-entity');
            if (links.length !== 1 || links[0].getAttribute('name') !== manyToMany.table || [...element.children].some(child => child.tagName === 'filter')) {
                throw new Error(`find cannot show this link-entity ${name}`);
            }
            content = links[0];
        }

        const relatedTable = await retrieveFindTable(relationship.table).catch(() => null);
        let group = await readLinkContent(content, relatedTable);

        // 'all' is: related rows exist, and none of them match its filter. So all of them match the opposite of it.
        if (quantifier === 'all') {
            group = negateGroup(group);

            if (group == null) {
                throw new Error(`find cannot show the link-entity ${name} with link-type all: FetchXML has no opposite of its filter`);
            }
        }

        if (lookup) {
            const node = { kind: 'lookup', navigation: lookup.navigation, match: group.match, children: group.children };
            return quantifier === 'none' ? newGroup('none', [node]) : node;
        }

        return { kind: 'related', navigation: relationship.navigation, quantifier, match: group.match, children: group.children };
    }

    // the conditions of a link-entity: its filter, and the link-entities inside it which have to match as well
    async function readLinkContent(element, table) {
        let group = newGroup('all');
        const joins = [];

        for (const child of element.children) {
            if (child.tagName === 'filter') {
                group = await readFilterElement(child, table);
            } else if (child.tagName === 'link-entity') {
                joins.push(await readLink(child, table));
            } else {
                throw new Error(`find cannot show <${child.tagName}> in the link-entity ${element.getAttribute('name')}`);
            }
        }

        if (joins.length === 0) {
            return group;
        }

        return group.match === 'all' ? newGroup('all', [...group.children, ...joins]) : newGroup('all', [group, ...joins]);
    }

    function readCondition(element, table) {
        if (element.getAttribute('entityname')) {
            throw new Error(`find cannot show a condition on the link-entity ${element.getAttribute('entityname')} outside of it`);
        }

        const valueColumn = element.getAttribute('valueof');
        if (valueColumn?.includes('.')) {
            throw new Error(`find cannot compare with the column ${valueColumn} of another table`);
        }

        const column = table?.columns.get(element.getAttribute('attribute'));
        const node = {
            kind: 'condition',
            column: element.getAttribute('attribute'),
            operator: element.getAttribute('operator'),
            value: element.getAttribute('value') ?? '',
            values: [...element.children].filter(child => child.tagName === 'value').map(child => child.textContent),
            valueColumn,
            valueName: element.getAttribute('uiname'),
            valueTable: element.getAttribute('uitype'),
        };

        if (!node.column || !node.operator) {
            throw new Error('find cannot show a condition without an attribute and an operator');
        }

        const { operator, value } = node;

        // like '%text%' is 'contains text'. A value with other wildcards stays a like
        const inner = /^%(.*)%$/s.exec(value);
        if ((operator === 'like' || operator === 'not-like') && inner && !hasWildcards(inner[1])) {
            node.operator = operator === 'like' ? 'contains' : 'not-contain';
            node.value = unescapeWildcards(inner[1]);
        } else if (wildcardOperators.includes(operator)) {
            if (!hasWildcards(value)) {
                node.value = unescapeWildcards(value);
            } else {
                // the same pattern as a like, which find does not escape
                const negate = operator.startsWith('not-');
                node.operator = negate ? 'not-like' : 'like';
                node.value = /begin/.test(operator) ? value + '%' : '%' + value;
            }
        }

        if (column?.type === 'boolean') {
            node.value = { true: '1', false: '0' }[node.value] ?? node.value;
        } else if (column?.type === 'lookup' || column?.type === 'id') {
            node.value = stripBraces(node.value);
            node.values = node.values.map(stripBraces);
        }

        return node;
    }

    // The opposite of a node: the opposite of all of [a, b] is any of [not a, not b].
    // Null when FetchXML has no opposite of it, e.g. of a condition on a date this week.
    function negateNode(node) {
        switch (node.kind) {
            case 'condition': {
                const opposite = oppositeOperators.get(node.operator);
                return opposite ? { ...node, operator: opposite } : null;
            }
            case 'group':
                return negateGroup(node);
            case 'related':
                return node.quantifier === 'all' ? null : { ...node, quantifier: node.quantifier === 'any' ? 'none' : 'any' };
            default:
                return null; // a lookup
        }
    }

    function negateGroup(group) {
        if (group.match === 'none') {
            return newGroup('any', group.children);
        }

        const children = group.children.map(negateNode);

        return children.every(Boolean) ? newGroup(group.match === 'all' ? 'any' : 'all', children) : null;
    }

    // ---------------------------------------------------------------------
    // Find: reading an OData query
    // ---------------------------------------------------------------------

    // A page with an OData query, e.g. accounts?$filter=..., opens in find with that query, which runs as FetchXML from then on.
    // The OData functions and the Dataverse query functions become the FetchXML operators which do the same.

    const odataTextFunctions = { contains: 'contains', startswith: 'begins-with', endswith: 'ends-with' };
    const odataNegatedTextFunctions = { contains: 'not-contain', startswith: 'not-begin-with', endswith: 'not-end-with' };
    const odataQueryFunctions = {
        In: 'in', NotIn: 'not-in', Between: 'between', NotBetween: 'not-between', ContainValues: 'contain-values', DoesNotContainValues: 'not-contain-values',
        On: 'on', OnOrAfter: 'on-or-after', OnOrBefore: 'on-or-before', Last7Days: 'last-seven-days', Next7Days: 'next-seven-days',
        EqualUserId: 'eq-userid', NotEqualUserId: 'ne-userid', EqualUserTeams: 'eq-userteams', EqualUserOrUserTeams: 'eq-useroruserteams',
        EqualUserOrUserHierarchy: 'eq-useroruserhierarchy', EqualUserOrUserHierarchyAndTeams: 'eq-useroruserhierarchyandteams',
        EqualBusinessId: 'eq-businessid', NotEqualBusinessId: 'ne-businessid', EqualUserLanguage: 'eq-userlanguage',
        Above: 'above', AboveOrEqual: 'eq-or-above', Under: 'under', UnderOrEqual: 'eq-or-under', NotUnder: 'not-under',
    };

    // e.g. Microsoft.Dynamics.CRM.LastXDays => last-x-days, OlderThanXMonths => olderthan-x-months, ThisWeek => this-week
    function odataFunctionOperator(name) {
        const known = Object.keys(odataQueryFunctions).find(key => key.toLowerCase() === name.toLowerCase());
        const operator = known ? odataQueryFunctions[known] : name
            .replace(/^OlderThan/i, 'Olderthan')
            .replace(/([a-z])([A-Z])/g, '$1-$2')
            .replace(/X([A-Z])/g, 'x-$1')
            .toLowerCase();

        if (!knownOperators.has(operator)) {
            throw new Error(`find does not know the function ${name}`);
        }

        return operator;
    }

    // literals: strings, guids, dates and numbers. Identifiers include the namespace of the query functions
    const filterTokenPattern = /\s+|([(),\/:\[\]=])|('(?:[^']|'')*')|([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})(?![\w-])|(\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})?)?)(?![\w-])|(-?\d+(?:\.\d+)?)(?![\w-])|([a-z_][\w.]*)/iy;

    function tokenizeFilter(text) {
        const tokens = [];
        filterTokenPattern.lastIndex = 0;

        while (filterTokenPattern.lastIndex < text.length) {
            const start = filterTokenPattern.lastIndex;
            const match = filterTokenPattern.exec(text);

            if (match == null) {
                throw new Error(`find does not understand '${text.slice(start, start + 20)}'`);
            }

            const [, punctuation, string, guid, date, number, identifier] = match;

            if (punctuation) {
                tokens.push({ type: 'punctuation', value: punctuation });
            } else if (string) {
                tokens.push({ type: 'literal', literalType: 'text', value: string.slice(1, -1).replaceAll(`''`, `'`) });
            } else if (guid) {
                tokens.push({ type: 'literal', literalType: 'id', value: guid });
            } else if (date) {
                tokens.push({ type: 'literal', literalType: 'date', value: date });
            } else if (number) {
                tokens.push({ type: 'literal', literalType: 'number', value: number });
            } else if (identifier) {
                const lower = identifier.toLowerCase();

                if (lower === 'true' || lower === 'false') {
                    tokens.push({ type: 'literal', literalType: 'boolean', value: lower });
                } else if (lower === 'null') {
                    tokens.push({ type: 'literal', literalType: 'null', value: null });
                } else {
                    tokens.push({ type: 'identifier', value: identifier });
                }
            }
        }

        return tokens;
    }

    // Parses the part of the OData $filter syntax that find can show: and, or, not, parentheses, comparisons, contains,
    // startswith, endswith, the Dataverse query functions and any or all on related rows. Throws on anything else.
    function parseFilterText(text) {
        const tokens = tokenizeFilter(text);
        let position = 0;

        const peek = (offset = 0) => tokens[position + offset];
        const isWord = (token, word) => token?.type === 'identifier' && token.value.toLowerCase() === word;
        const isPunctuation = (token, value) => token?.type === 'punctuation' && token.value === value;

        function fail(message) {
            throw new Error(message ?? `find does not understand the $filter near '${tokens.slice(position, position + 4).map(t => t.value).join(' ')}'`);
        }

        function expect(value) {
            if (!isPunctuation(peek(), value)) {
                fail();
            }
            position++;
        }

        function identifier() {
            const token = tokens[position++];
            if (token?.type !== 'identifier') {
                position--;
                fail();
            }
            return token.value;
        }

        function parseOr() {
            const items = [parseAnd()];
            while (isWord(peek(), 'or')) {
                position++;
                items.push(parseAnd());
            }
            return items.length === 1 ? items[0] : { kind: 'or', items };
        }

        function parseAnd() {
            const items = [parseUnary()];
            while (isWord(peek(), 'and')) {
                position++;
                items.push(parseUnary());
            }
            return items.length === 1 ? items[0] : { kind: 'and', items };
        }

        function parseUnary() {
            if (isWord(peek(), 'not')) {
                position++;
                return { kind: 'not', item: parseUnary() };
            }
            return parsePrimary();
        }

        function parsePrimary() {
            if (isPunctuation(peek(), '(')) {
                position++;
                const item = parseOr();
                expect(')');
                return { kind: 'paren', item };
            }

            if (peek()?.type === 'identifier' && isPunctuation(peek(1), '(')) {
                return parseFunction();
            }

            const path = parsePath();

            if (path.kind === 'lambda') {
                return path;
            }

            const operator = peek()?.type === 'identifier' ? peek().value.toLowerCase() : null;

            if (!comparisonOperators.includes(operator)) {
                fail();
            }
            position++;

            return { kind: 'compare', path: path.parts, operator, value: parseValue() };
        }

        // e.g. primarycontactid/fullname, or a lambda: contact_customer_accounts/any(c:c/jobtitle eq 'x')
        function parsePath() {
            const parts = [identifier()];

            while (isPunctuation(peek(), '/')) {
                position++;
                const part = identifier();
                const quantifier = part.toLowerCase();

                if ((quantifier === 'any' || quantifier === 'all') && isPunctuation(peek(), '(')) {
                    position++;

                    if (isPunctuation(peek(), ')')) {
                        position++;
                        return { kind: 'lambda', path: parts, quantifier, variable: null, body: null };
                    }

                    const variable = identifier();
                    expect(':');
                    const body = parseOr();
                    expect(')');

                    return { kind: 'lambda', path: parts, quantifier, variable, body };
                }

                parts.push(part);
            }

            return { kind: 'path', parts };
        }

        function parseValue() {
            const token = peek();

            if (token?.type === 'literal') {
                position++;
                return { kind: 'literal', literalType: token.literalType, value: token.value };
            }

            const path = parsePath();
            if (path.kind !== 'path') {
                fail();
            }
            return { kind: 'column', path: path.parts };
        }

        // contains(name,'x'), or a query function with named parameters, e.g. Microsoft.Dynamics.CRM.In(PropertyName='x',PropertyValues=['a'])
        function parseFunction() {
            const name = identifier();
            const lower = name.toLowerCase();
            expect('(');

            if (odataTextFunctions[lower]) {
                const path = parsePath();
                expect(',');
                const value = parseValue();
                expect(')');

                if (path.kind !== 'path' || value.kind !== 'literal' || value.literalType !== 'text') {
                    fail();
                }

                return { kind: 'textFunction', name: lower, path: path.parts, value: value.value };
            }

            const prefix = 'microsoft.dynamics.crm.';
            if (!lower.startsWith(prefix)) {
                fail(`find does not know the function ${name}`);
            }

            const parameters = {};

            while (!isPunctuation(peek(), ')')) {
                const parameter = identifier();
                expect('=');
                parameters[parameter] = parseParameterValue();

                if (isPunctuation(peek(), ',')) {
                    position++;
                }
            }
            expect(')');

            return { kind: 'queryFunction', name: name.slice(prefix.length), parameters };
        }

        function parseParameterValue() {
            if (isPunctuation(peek(), '[')) {
                position++;
                const values = [];

                while (!isPunctuation(peek(), ']')) {
                    const token = tokens[position++];
                    if (token?.type !== 'literal') {
                        position--;
                        fail();
                    }
                    values.push(String(token.value));

                    if (isPunctuation(peek(), ',')) {
                        position++;
                    }
                }
                position++;

                return values;
            }

            const token = tokens[position++];
            if (token?.type !== 'literal') {
                position--;
                fail();
            }
            return String(token.value);
        }

        const expression = parseOr();

        if (position < tokens.length) {
            fail();
        }

        return expression;
    }

    function unwrapParentheses(expression) {
        while (expression.kind === 'paren') {
            expression = expression.item;
        }
        return expression;
    }

    // Reads a $filter into the tree of find. Throws when it uses something find cannot show.
    function readODataFilter(text) {
        if (!text.trim()) {
            return newGroup('all');
        }

        const filter = toGroup(parseFilterText(text), []);
        tidyFilter(filter);

        return filter;
    }

    // a group from an expression: 'a and b' is all of, 'a or b' is any of, 'not (a or b)' is none of
    function toGroup(expression, variables) {
        const inner = unwrapParentheses(expression);

        if (inner.kind === 'and' || inner.kind === 'or') {
            const match = inner.kind === 'and' ? 'all' : 'any';
            return newGroup(match, inner.items.map(item => toNode(item, match, variables)));
        }

        if (inner.kind === 'not' && unwrapParentheses(inner.item).kind === 'or') {
            return newGroup('none', unwrapParentheses(inner.item).items.map(item => toNode(item, 'none', variables)));
        }

        return newGroup('all', [toNode(inner, 'all', variables)]);
    }

    function toNode(expression, parentMatch, variables) {
        switch (expression.kind) {
            case 'paren': {
                const inner = unwrapParentheses(expression);
                const isGroup = inner.kind === 'and' || inner.kind === 'or' || (inner.kind === 'not' && unwrapParentheses(inner.item).kind === 'or');
                return isGroup ? toGroup(inner, variables) : toNode(inner, parentMatch, variables);
            }
            case 'and':
            case 'or':
                return toGroup(expression, variables);
            case 'not': {
                const item = unwrapParentheses(expression.item);

                if (item.kind === 'textFunction') {
                    return toCondition({ ...item, negate: true }, parentMatch, variables);
                } else if (item.kind === 'lambda' && item.quantifier === 'any') {
                    return toRelated(item, 'none', parentMatch, variables);
                } else if (item.kind === 'or') {
                    return toGroup(expression, variables);
                }
                return newGroup('none', [toNode(item, 'none', variables)]);
            }
            case 'lambda':
                return toRelated(expression, expression.quantifier, parentMatch, variables);
            default:
                return toCondition(expression, parentMatch, variables);
        }
    }

    // inside a lambda, paths start with its variable, e.g. c/jobtitle
    function stripVariable(path, variables) {
        if (variables.length === 0) {
            return path;
        }

        if (path.length < 2 || path[0] !== variables[variables.length - 1]) {
            throw new Error(`find does not understand '${path.join('/')}' inside any or all`);
        }

        return path.slice(1);
    }

    // a path through lookups, e.g. primarycontactid/createdby/fullname, becomes a lookup in a lookup with the condition.
    // They take the match of the group they are in, so their conditions are joined the same way as before.
    function wrapInLookups(navigations, node, parentMatch) {
        const match = parentMatch === 'none' ? 'any' : parentMatch;

        return navigations.reduceRight((child, navigation) => ({ kind: 'lookup', navigation, match, children: [child] }), node);
    }

    function toCondition(expression, parentMatch, variables) {
        const node = { kind: 'condition', column: null, operator: null, value: '', values: [], valueColumn: null, literalType: null };
        let path;

        if (expression.kind === 'compare') {
            const { value, operator } = expression;
            path = expression.path;

            if (value.kind === 'literal' && value.literalType === 'null') {
                if (operator !== 'eq' && operator !== 'ne') {
                    throw new Error(`find does not understand '${operator} null'`);
                }
                node.operator = operator === 'eq' ? 'null' : 'not-null';
            } else if (value.kind === 'column') {
                const valuePath = stripVariable(value.path, variables);
                const columnPath = stripVariable(path, variables);
                if (valuePath.slice(0, -1).join('/') !== columnPath.slice(0, -1).join('/')) {
                    throw new Error('find can only compare columns of the same row');
                }
                node.operator = operator;
                node.valueColumn = stripLookupProperty(valuePath[valuePath.length - 1]);
            } else {
                node.operator = operator;
                // yes or no is 1 or 0 in FetchXML
                node.value = value.literalType === 'boolean' ? (value.value === 'true' ? '1' : '0') : value.value;
                node.literalType = value.literalType;
            }
        } else if (expression.kind === 'textFunction') {
            path = expression.path;
            node.operator = (expression.negate ? odataNegatedTextFunctions : odataTextFunctions)[expression.name];
            node.value = expression.value;
            node.literalType = 'text';
        } else if (expression.kind === 'queryFunction') {
            const name = odataFunctionOperator(expression.name);
            const { PropertyName: propertyName, PropertyValue: propertyValue, PropertyValues: propertyValues } = expression.parameters;

            if (typeof propertyName !== 'string' || propertyName.includes('/') || variables.length) {
                throw new Error(`find can only use ${name} on a column of the table itself`);
            }

            path = [propertyName];
            node.operator = name;

            const kind = findValueKind(name);
            if (kind === 'one' || kind === 'x') {
                node.value = propertyValue ?? '';
            } else if (kind === 'two' || kind === 'list') {
                node.values = Array.isArray(propertyValues) ? propertyValues : [];
            }
        } else {
            throw new Error('find does not understand this $filter');
        }

        path = expression.kind === 'queryFunction' ? path : stripVariable(path, variables);
        node.column = stripLookupProperty(path[path.length - 1]);

        return wrapInLookups(path.slice(0, -1), node, parentMatch);
    }

    function toRelated(expression, quantifier, parentMatch, variables) {
        const path = stripVariable(expression.path, variables);
        const body = expression.body ? toGroup(expression.body, [...variables, expression.variable]) : newGroup('all');
        const node = { kind: 'related', navigation: path[path.length - 1], quantifier, match: body.match, children: body.children };

        return wrapInLookups(path.slice(0, -1), node, parentMatch);
    }

    // Conditions on the same lookup are brought together in one lookup, e.g. primarycontactid/firstname and
    // primarycontactid/lastname. A group which only holds a lookup joined the same way is that lookup.
    function tidyFilter(node) {
        if (!node.children) {
            return;
        }

        node.children.forEach(tidyFilter);

        const children = [];
        for (const child of node.children) {
            const same = child.kind === 'lookup' && children.find(c => c.kind === 'lookup' && c.navigation === child.navigation && c.match === child.match);

            if (same) {
                same.children.push(...child.children);
                tidyFilter(same);
            } else if (child.kind === 'group' && child.match !== 'none' && child.children.length === 1 && child.children[0].kind === 'lookup' && child.children[0].match === child.match) {
                children.push(child.children[0]);
            } else {
                children.push(child);
            }
        }

        node.children = children;
    }

    // ---------------------------------------------------------------------
    // Find: the query in the url
    // ---------------------------------------------------------------------

    // the parameters of a query string, decoded. Unlike URLSearchParams, a + stays a +, as OData does not use it for spaces
    function readQueryParameters(search) {
        return search.replace(/^\?/, '').split('&').filter(Boolean).map(part => {
            const index = part.indexOf('=');
            const [key, value] = index === -1 ? [part, ''] : [part.slice(0, index), part.slice(index + 1)];

            try {
                return [decodeURIComponent(key), decodeURIComponent(value)];
            } catch {
                return [key, value];
            }
        });
    }

    // encoded, but the characters of OData stay readable
    function encodeQueryValue(value) {
        return encodeURIComponent(value).replace(/%(2C|2F|3A|40|24|3D|5B|5D|27|28|29)/gi, (match) => decodeURIComponent(match));
    }

    function buildQueryUrl(pluralName, parameters) {
        return apiUrl + pluralName + (parameters.length ? '?' + parameters.map(([key, value]) => key + '=' + encodeQueryValue(value)).join('&') : '');
    }

    // the parameters find edits, the others are sent unchanged, except those of paging and views
    function splitList(text) {
        return text.split(',').map(part => part.trim()).filter(Boolean);
    }

    // The filter of the last runs, so a filter is shown the way it was built, e.g. a group of one condition.
    // A filter which is not remembered, e.g. from a bookmark, is read from the text.
    function rememberFilter(pluralName, text, filter) {
        try {
            sessionStorage.setItem(findCachePrefix + pluralName + ':' + text, JSON.stringify(filter));
        } catch {
            // ignore, e.g. a full storage
        }
    }

    function recallFilter(pluralName, text) {
        try {
            const filter = JSON.parse(sessionStorage.getItem(findCachePrefix + pluralName + ':' + text));
            return filter?.kind === 'group' && Array.isArray(filter.children) ? filter : null;
        } catch {
            return null;
        }
    }

    // e.g. 'the FetchXML is not valid XML' => 'The FetchXML is not valid XML'
    function sentence(text) {
        return text.charAt(0).toUpperCase() + text.slice(1);
    }

    // The query of the page as find edits it: a FetchXML query, the query of a view, or an OData query.
    // A query find cannot show is edited as FetchXML.
    async function createFind(pluralName, logicalName) {
        const parameters = readQueryParameters(window.location.search);
        const get = key => parameters.find(([k]) => k === key)?.[1];
        const notes = [];

        let table = null;
        try {
            table = await retrieveFindTable(logicalName);
        } catch (error) {
            notes.push(`The columns of ${logicalName} could not be loaded: ${error.message ?? error}`);
        }

        const find = {
            open: false,
            pluralName,
            logicalName,
            table,
            filter: newGroup('all'),
            columns: [],
            sort: [],
            rows: '',
            count: false,
            fetchAttributes: {}, // e.g. distinct, kept as they are
            kept: [], // link-entities which only return columns, kept as they are
            textMode: false,
            fetchText: '',
            notes,
            showProblems: false,
        };

        let fetchText = get('fetchXml');
        const savedQuery = get('savedQuery');
        const userQuery = get('userQuery');

        if (fetchText == null && (savedQuery ?? userQuery) != null) {
            const view = await retrieveView(savedQuery != null ? 'savedqueries' : 'userqueries', savedQuery ?? userQuery);

            if (view?.fetchxml) {
                fetchText = view.fetchxml;
                notes.push(`The query of the view ${view.name}.`);
            } else {
                notes.push(`The query of this view could not be loaded${view?.error ? ': ' + view.error : ''}, so find starts with an empty query.`);
            }
        }

        if (fetchText != null) {
            try {
                Object.assign(find, await readFetch(fetchText, table));
                find.filter = recallFilter(pluralName, fetchText) ?? find.filter;
            } catch (error) {
                find.textMode = true;
                find.fetchText = fetchText;
                notes.push(`${sentence(error.message)}, so the query is edited as FetchXML.`);
            }
        } else {
            readODataQuery(find, parameters);
        }

        await resolveFindTables(find.filter, table);

        return find;
    }

    // the FetchXML of a view, or the error why it could not be loaded
    async function retrieveView(entitySetName, id) {
        if (!guidPattern.test(stripBraces(id))) {
            return null;
        }

        const json = await odataFetch(`${apiUrl}${entitySetName}(${stripBraces(id)})?$select=fetchxml,name`, false);

        return json.error ? { error: json.error.message } : json;
    }

    // An OData query: its $filter, $select, $orderby, $top and $count, which find runs as FetchXML from now on
    function readODataQuery(find, parameters) {
        const get = key => parameters.find(([k]) => k === key)?.[1];
        const filterText = get('$filter') ?? '';

        try {
            find.filter = readODataFilter(filterText);
        } catch (error) {
            find.notes.push(`${sentence(error.message)}, so find starts without the $filter of this page: ${filterText}`);
        }

        find.columns = splitList(get('$select') ?? '').map(stripLookupProperty);
        find.sort = splitList(get('$orderby') ?? '').map(part => {
            const [column, direction] = part.split(/\s+/);
            return { column: stripLookupProperty(column), direction: direction?.toLowerCase() === 'desc' ? 'desc' : 'asc' };
        });
        find.rows = get('$top') ?? '';
        find.count = get('$count') === 'true';

        const ignored = parameters.map(([key]) => key).filter(key => !['$filter', '$select', '$orderby', '$top', '$count', '$skiptoken'].includes(key));
        if (ignored.length) {
            find.notes.push(`Find runs FetchXML, so ${ignored.join(', ')} of this page is left out.`);
        }
    }

    // the query to run: the FetchXML compact for the url and indented to read, and the problems which keep it from running
    function buildFindQuery(find) {
        let compact, pretty, problems;

        if (find.textMode) {
            pretty = find.fetchText.trim();
            compact = pretty.replace(/>\s+</g, '><');
            problems = pretty ? [] : ['The FetchXML is empty.'];
        } else {
            const written = writeFetch(find);
            compact = renderXml(written.element);
            pretty = renderXml(written.element, true);
            problems = written.problems;
        }

        const url = buildQueryUrl(find.pluralName, [['fetchXml', compact]]);

        if (url.length > maxUrlLength) {
            problems.push(`The url of this query is ${url.length} characters, the Web API accepts up to ${maxUrlLength}.`);
        }

        return { compact, pretty, url, problems };
    }

    function runFind() {
        const find = state.find;
        const query = buildFindQuery(find);

        if (query.problems.length) {
            find.showProblems = true;
            updateFindRequest();
            return;
        }

        if (!find.textMode) {
            rememberFilter(find.pluralName, query.compact, stripFindState(find.filter));
        }

        const url = query.url + findHash;

        if (url === window.location.href) {
            window.location.reload();
        } else {
            window.location.href = url;
        }
    }

    // the filter without what is only used while editing, e.g. which input gets the focus
    function stripFindState(filter) {
        return JSON.parse(JSON.stringify(filter, (key, value) => key === 'focus' || key === 'focusAdd' ? undefined : value));
    }

    // ---------------------------------------------------------------------
    // Find: the panel
    // ---------------------------------------------------------------------

    // Opens find above the rows of the page, with the query of the page
    async function openFind(pluralName, logicalName) {
        if (state.find == null || state.find.pluralName !== pluralName) {
            state.find = await createFind(pluralName, logicalName);
        }

        state.find.open = true;
        history.replaceState(null, '', window.location.pathname + window.location.search + findHash);

        // without a chosen layout, the rows become a table when find opens
        if (state.lastCollection && getCollectionLayout() === 'table' && !document.querySelector('.mainPanel :is(.resultsWrap, .resultsEmpty)')) {
            await renderPanel(state.lastCollection, document.body, state.lastCollectionPluralName);
            return;
        }

        renderFind();
        state.updatePageActions?.();
    }

    function closeFind() {
        state.find.open = false;
        history.replaceState(null, '', window.location.pathname + window.location.search + '#p');

        state.findSlot?.replaceChildren();
        state.updatePageActions?.();
    }

    async function resetFind() {
        state.find = await createFind(state.find.pluralName, state.find.logicalName);
        state.find.open = true;
        renderFind();
    }

    // 'run · reset · close find', in the header while find is open
    function createFindActions() {
        const runLink = actionLink('run', () => runFind(), 'primaryLink');
        runLink.title = 'Run this query (Enter)';

        const resetLink = actionLink('reset', () => resetFind());
        resetLink.title = 'Go back to the query of this page';

        const closeLink = actionLink('close find', () => closeFind());
        closeLink.title = 'Close find, the rows stay as they are';

        return [runLink, resetLink, closeLink];
    }

    // Renders find into its slot above the rows. Called again after every change of its structure;
    // typing a value only changes the query and the request.
    function renderFind() {
        const find = state.find;
        const slot = state.findSlot;

        if (!find?.open || !slot) {
            return;
        }

        const focusTargets = [];
        const rootScope = { table: find.table, focusTargets };

        const heading = el('div', { className: 'findHeading' },
            el('b', {}, find.textMode ? 'FetchXML' : 'Filter'),
            find.textMode ? null : createMatchSelect(find.filter, 'the filter'),
            el('span', { className: 'findHeadingActions actions' },
                find.textMode
                    ? actionLink('edit as conditions', () => switchToConditions())
                    : actionLink('edit as FetchXML', () => switchToText()),
                find.textMode ? null : actionLink('clear', () => {
                    find.filter = newGroup('all');
                    findNodeTables.set(find.filter, find.table);
                    renderFind();
                })));

        const main = el('div', { className: 'findFilter' },
            heading,
            find.notes.map(note => el('div', { className: 'findNote muted' }, note)),
            find.textMode ? createFetchTextEditor(find) : renderFindChildren(find.filter, rootScope));

        slot.replaceChildren(el('div', { className: 'findSection', on: { keydown: onFindKeyDown } },
            main,
            createFindOptions(find)));

        updateFindRequest();

        focusTargets[0]?.focus();
    }

    // the whole query as FetchXML text, e.g. to paste a query
    function switchToText() {
        const find = state.find;
        find.fetchText = buildFindQuery(find).pretty;
        find.textMode = true;
        renderFind();
    }

    async function switchToConditions() {
        const find = state.find;
        const isTextNote = note => note.endsWith('so the query is edited as FetchXML.');

        try {
            const query = await readFetch(find.fetchText, find.table);
            await resolveFindTables(query.filter, find.table);

            Object.assign(find, query, { textMode: false, notes: find.notes.filter(note => !isTextNote(note)) });
        } catch (error) {
            find.notes = [...find.notes.filter(note => !isTextNote(note)), `${sentence(error.message)}, so the query is edited as FetchXML.`];
        }

        renderFind();
    }

    function createFetchTextEditor(find) {
        return el('textarea', {
            className: 'findText',
            ariaLabel: 'FetchXML',
            spellcheck: false,
            value: find.fetchText,
            placeholder: `<fetch>\n  <entity name="${find.logicalName}">\n    ...`,
            on: {
                input: (e) => {
                    find.fetchText = e.target.value;
                    updateFindRequest();
                }
            }
        });
    }

    // Enter runs the query, except where Enter does something itself (a search, the add line, a text area).
    function onFindKeyDown(e) {
        if (e.key !== 'Enter' || e.isComposing) {
            return;
        }

        const isTextArea = e.target.tagName === 'TEXTAREA';
        const hasOwnEnter = e.target.closest('.recordSearch') || e.target.tagName === 'A';

        if (e.ctrlKey || e.metaKey || (!isTextArea && !hasOwnEnter)) {
            e.preventDefault();
            runFind();
        }
    }

    // 'all of the following match', 'any of …', 'none of …'
    function createMatchSelect(node, label) {
        const select = el('select', {
            className: 'findQuiet findMatch',
            ariaLabel: 'how many conditions of ' + label + ' must match',
            on: {
                change: () => {
                    node.match = select.value;
                    renderFind();
                }
            }
        }, ['all', 'any', 'none'].map(match => el('option', { value: match }, `${match} of the following match`)));

        select.value = node.match;
        return select;
    }

    function joinLabel(match) {
        return match === 'all' ? 'and' : match === 'any' ? 'or' : 'nor';
    }

    // the lines of a group: its children, each starting with how it joins the one before it, and the add line
    function renderFindChildren(group, scope) {
        const lines = group.children.map((child, index) => renderFindNode(child, group, scope, index === 0 ? '' : joinLabel(group.match)));

        lines.push(createFindAddLine(group, scope));

        return lines;
    }

    function createFindJoin(join) {
        return el('span', { className: 'findJoin' }, join);
    }

    function createFindRemove(group, node) {
        return el('a', {
            className: 'findRemove',
            href: '#',
            title: 'Remove this from the filter',
            on: {
                click: (e) => {
                    e.preventDefault();
                    group.children = group.children.filter(child => child !== node);
                    renderFind();
                }
            }
        }, 'remove');
    }

    // a line of a group, a lookup or related rows, with its children below it
    function renderFindBlock(join, heading, remove, children) {
        return [
            el('div', { className: 'findLine' }, createFindJoin(join), el('span', { className: 'findWide' }, heading), remove),
            el('div', { className: 'findNested' }, children)
        ];
    }

    function renderFindNode(node, group, scope, join) {
        const remove = createFindRemove(group, node);
        const childScope = { ...scope, table: findNodeTables.get(node) ?? null };

        switch (node.kind) {
            case 'condition':
                return renderConditionLine(node, scope, join, remove);

            case 'group':
                return renderFindBlock(join, [createMatchSelect(node, 'this group')], remove, renderFindChildren(node, { ...scope, table: childScope.table ?? scope.table }));

            case 'lookup': {
                // e.g. 'primarycontactid → contact'
                const lookup = scope.table?.lookupByNavigation.get(node.navigation);
                const heading = [
                    el('b', { title: node.navigation }, lookup?.column ?? node.navigation),
                    createMuted(lookup ? '→ ' + lookup.table : scope.table ? `is not a lookup of ${scope.table.logicalName}` : ''),
                    node.children.length > 1 ? createMatchSelect(node, node.navigation) : null
                ];
                return renderFindBlock(join, heading, remove, renderFindChildren(node, childScope));
            }

            case 'related': {
                // e.g. 'contact via parentcustomerid', the rows of contact whose parentcustomerid is this row
                const relationship = scope.table?.collectionByNavigation.get(node.navigation);
                const quantifier = el('select', {
                    className: 'findQuiet',
                    ariaLabel: 'how many rows of ' + node.navigation + ' must match',
                    on: {
                        change: () => {
                            node.quantifier = quantifier.value;
                            renderFind();
                        }
                    }
                },
                    el('option', { value: 'any' }, 'any related row matches'),
                    el('option', { value: 'all', title: 'There is at least one related row, and all of them match' }, 'all related rows match'),
                    el('option', { value: 'none' }, 'no related row matches'));
                quantifier.value = node.quantifier;

                const heading = [
                    el('b', { title: node.navigation }, relationship?.table ?? node.navigation),
                    createMuted(relationship ? 'via ' + (relationship.column ?? relationship.intersect) : scope.table ? `is not a relationship of ${scope.table.logicalName}` : ''),
                    quantifier,
                    node.children.length > 1 ? createMatchSelect(node, node.navigation) : null
                ];
                const note = node.quantifier === 'all' ? 'rows with at least one related row, all of which match'
                    : node.children.length > 0 ? null
                        : node.quantifier === 'none' ? 'no conditions: rows without any related row' : 'no conditions: rows with at least one related row';

                return renderFindBlock(join, heading, remove, [note ? el('div', { className: 'findNote muted' }, note) : null, renderFindChildren(node, childScope)]);
            }
        }

        return null;
    }

    function describeColumn(column) {
        if (!column) {
            return null;
        }
        return [column.label, findTypeLabels[column.type], column.type === 'lookup' && column.targets.length ? 'to ' + column.targets.join(', ') : null].filter(Boolean).join(', ');
    }

    function renderConditionLine(node, scope, join, remove) {
        const column = scope.table?.columns.get(node.column);
        const type = column?.type ?? node.literalType ?? 'text';
        const operators = findOperatorsFor(type, column);

        if (!operators.includes(node.operator)) {
            operators.unshift(node.operator);
        }

        const operatorSelect = el('select', {
            className: 'findQuiet findOperator',
            ariaLabel: 'operator for ' + node.column,
            on: {
                change: () => {
                    const previousKind = findValueKind(node.operator, node);
                    node.operator = operatorSelect.value;

                    if (findValueKind(node.operator, node) !== previousKind) {
                        node.value = '';
                        node.values = [];
                    }
                    if (!comparisonOperators.includes(node.operator)) {
                        node.valueColumn = null;
                    }

                    node.focus = true;
                    renderFind();
                }
            }
        }, operators.map(operator => el('option', { value: operator }, operatorLabel(operator, type))));

        operatorSelect.value = node.operator;

        const isUnknown = scope.table != null && column == null;
        const columnName = el('span', {
            className: 'findColumn' + (isUnknown ? ' findUnknown' : ''),
            title: isUnknown ? `${node.column} is not a column of ${scope.table.logicalName}` : describeColumn(column) ?? ''
        }, node.column);

        const value = createFindValue(node, column, type, scope);

        if (node.focus) {
            delete node.focus;
            scope.focusTargets.push(value.querySelector('input, select') ?? operatorSelect);
        }

        return el('div', { className: 'findLine' }, createFindJoin(join), columnName, operatorSelect, el('span', { className: 'findValueCell' }, value), remove);
    }

    function findInput(node, property, { placeholder, type = 'text', className = '' } = {}) {
        return el('input', {
            className: ('findValue ' + className).trim(),
            type,
            value: node[property] ?? '',
            placeholder: placeholder ?? '',
            ariaLabel: 'value for ' + node.column,
            spellcheck: false,
            on: {
                input: (e) => {
                    node[property] = e.target.value;
                    updateFindRequest();
                }
            }
        });
    }

    function optionLabel(option) {
        return option.Value + ' : ' + (option.Label?.UserLocalizedLabel?.Label ?? '');
    }

    // the value of a condition, as fits its operator and the type of its column
    function createFindValue(node, column, type, scope) {
        const kind = findValueKind(node.operator, node);
        const options = column?.optionSet?.Options ?? [];

        if (kind === 'none') {
            return el('span');
        }

        if (kind === 'x') {
            return findInput(node, 'value', { placeholder: 'x', className: 'findNarrow' });
        }

        if (kind === 'two') {
            const pair = [0, 1].map(index => el('input', {
                className: 'findValue',
                value: node.values[index] ?? '',
                placeholder: type === 'date' ? 'yyyy-mm-dd' : '',
                ariaLabel: (index === 0 ? 'from' : 'to') + ' value for ' + node.column,
                on: {
                    input: (e) => {
                        node.values[index] = e.target.value;
                        updateFindRequest();
                    }
                }
            }));
            return el('span', { className: 'findPair' }, pair[0], createMuted('and'), pair[1]);
        }

        if (kind === 'list') {
            if (options.length) {
                return el('span', { className: 'findChecks' }, options.map(option => {
                    const value = String(option.Value);
                    const checkbox = el('input', {
                        type: 'checkbox',
                        checked: node.values.includes(value),
                        on: {
                            change: (e) => {
                                node.values = e.target.checked ? [...node.values, value] : node.values.filter(v => v !== value);
                                updateFindRequest();
                            }
                        }
                    });
                    return el('label', { className: 'findCheck' }, checkbox, optionLabel(option));
                }));
            }

            // ids and numbers can be pasted one per line, from a column of a spreadsheet
            return el('input', {
                className: 'findValue',
                value: node.values.join(', '),
                placeholder: 'values, separated by commas',
                ariaLabel: 'values for ' + node.column,
                spellcheck: false,
                on: {
                    input: (e) => {
                        const text = e.target.value;
                        node.values = type === 'text' ? splitList(text) : text.split(/[\s,;]+/).filter(Boolean);
                        updateFindRequest();
                    }
                }
            });
        }

        // one value: a value, or another column of the same row
        const canCompareColumns = comparisonOperators.includes(node.operator) && scope.table != null && type !== 'choices';
        let control;

        if (node.valueColumn != null) {
            const sameType = [...scope.table.columns.values()].filter(c => c.type === type && c.name !== node.column);
            control = el('select', {
                className: 'findValue',
                ariaLabel: 'column to compare ' + node.column + ' with',
                on: {
                    change: (e) => {
                        node.valueColumn = e.target.value;
                        updateFindRequest();
                    }
                }
            }, el('option', { value: '' }, ''), sameType.map(c => el('option', { value: c.name }, c.name)));
            control.value = node.valueColumn;
        } else if ((type === 'choice' && options.length) || type === 'boolean') {
            const choices = type === 'boolean'
                ? [{ value: '0', label: '0 : ' + (column?.optionSet?.FalseOption?.Label?.UserLocalizedLabel?.Label ?? 'false') },
                   { value: '1', label: '1 : ' + (column?.optionSet?.TrueOption?.Label?.UserLocalizedLabel?.Label ?? 'true') }]
                : options.map(option => ({ value: String(option.Value), label: optionLabel(option) }));

            control = el('select', {
                className: 'findValue',
                ariaLabel: 'value for ' + node.column,
                on: {
                    change: (e) => {
                        node.value = e.target.value;
                        updateFindRequest();
                    }
                }
            }, el('option', { value: '' }, ''), choices.map(choice => el('option', { value: choice.value }, choice.label)));
            control.value = node.value;
        } else if (type === 'lookup' && column?.targets.length) {
            control = createFindLookupValue(node, column);
        } else if (type === 'date' && ['on', 'on-or-after', 'on-or-before'].includes(node.operator) && (!node.value || /^\d{4}-\d{2}-\d{2}$/.test(node.value))) {
            control = findInput(node, 'value', { type: 'date' });
        } else {
            control = findInput(node, 'value', { placeholder: type === 'date' ? 'yyyy-mm-dd' : '' });
        }

        if (!canCompareColumns) {
            return control;
        }

        // 'value' or 'column', only shown on the line you are on, unless it compares with a column
        const kindSelect = el('select', {
            className: 'findQuiet findKind' + (node.valueColumn != null ? ' findKindColumn' : ''),
            ariaLabel: 'compare ' + node.column + ' with a value or a column',
            title: 'Compare with a value, or with another column of the same row',
            on: {
                change: () => {
                    node.valueColumn = kindSelect.value === 'column' ? '' : null;
                    node.value = '';
                    node.focus = true;
                    renderFind();
                }
            }
        }, el('option', { value: 'value' }, 'value'), el('option', { value: 'column' }, 'column'));
        kindSelect.value = node.valueColumn != null ? 'column' : 'value';

        return el('span', { className: 'findValueRow' }, kindSelect, control);
    }

    // a lookup value: search a row of the table it points to, or paste an id
    function createFindLookupValue(node, column) {
        const targets = column.targets;
        const tableSelect = targets.length > 1
            ? el('select', { className: 'findQuiet', ariaLabel: 'table of ' + node.column, on: { change: () => search.tableChanged() } }, targets.map(t => el('option', { value: t }, t)))
            : null;

        if (tableSelect && node.valueTable) {
            tableSelect.value = node.valueTable;
        }

        const search = createRecordSearch({
            getLogicalName: () => tableSelect?.value ?? targets[0],
            getIdColumn: entity => entity.PrimaryIdAttribute,
            placeholder: 'search a row, or paste an id'
        });

        search.input.value = node.value ?? '';
        search.input.classList.add('findValue');
        search.input.ariaLabel = 'value for ' + node.column;
        search.preview.textContent = node.valueName ?? '';
        search.preview.classList.add('muted', 'findLookupName');

        search.input.addEventListener('input', () => {
            node.value = search.input.value;
            node.valueName = null;
            updateFindRequest();
        });

        // a row was picked, or the id was found
        search.input.addEventListener('change', () => {
            node.value = search.value();
            node.valueName = search.preview.textContent;
            node.valueTable = tableSelect?.value;
            updateFindRequest();
        });

        // the name of a row which was not picked here, e.g. from the url
        if (node.value && node.valueName == null) {
            search.search();
        }

        return el('span', { className: 'findLookupValue' }, tableSelect, search.element, search.preview);
    }

    // The last line of a group: type to add a column, a lookup to filter through, related rows or a group
    function createFindAddLine(group, scope) {
        const input = el('input', {
            className: 'findAdd',
            placeholder: 'add a column, group or related table',
            ariaLabel: 'add a column, group or related table',
            autocomplete: 'off',
            spellcheck: false,
            on: {
                input: () => showItems(),
                focus: () => showItems(),
                blur: () => setVisible(results, false),
                keydown: (e) => onKeyDown(e)
            }
        });

        const results = el('div', { className: 'recordSearchResults findAddResults pfwa-hidden', on: { mousedown: (e) => e.preventDefault() } });
        let items = [];
        let activeIndex = 0;

        if (group.focusAdd) {
            delete group.focusAdd;
            scope.focusTargets.push(input);
        }

        function allItems() {
            const table = scope.table;
            const columns = [...(table?.columns.values() ?? [])].map(column => ({
                name: column.name,
                search: [column.name, column.label].join(' ').toLowerCase(),
                detail: [describeColumn(column), column.hiddenInAdvancedFind ? 'not in advanced find' : null].filter(Boolean).join(' · '),
                add: () => {
                    const operators = findOperatorsFor(column.type, column);
                    group.children.push({ kind: 'condition', column: column.name, operator: operators[0], value: '', values: [], valueColumn: null, focus: true });
                }
            }));

            const lookups = (table?.lookups ?? []).map(lookup => ({
                name: `${lookup.column} → ${lookup.table}`,
                search: [lookup.column, lookup.table, lookup.navigation].join(' ').toLowerCase(),
                detail: `lookup: conditions on the ${lookup.table} it points to`,
                add: () => addBlock({ kind: 'lookup', navigation: lookup.navigation, match: 'all', children: [] }, lookup.table)
            }));

            const collections = (table?.collections ?? []).map(collection => ({
                name: describeRelationship(collection),
                search: [collection.table, collection.column ?? collection.intersect, collection.navigation].join(' ').toLowerCase(),
                detail: `related rows: any, all or none of them match${collection.manyToMany ? ', many to many' : ''}`,
                add: () => addBlock({ kind: 'related', navigation: collection.navigation, quantifier: 'any', match: 'all', children: [] }, collection.table)
            }));

            const groupItem = {
                name: 'group',
                search: 'group ( )',
                detail: 'conditions of which all, any or none match',
                add: () => {
                    const node = newGroup('any');
                    node.focusAdd = true;
                    findNodeTables.set(node, scope.table);
                    group.children.push(node);
                }
            };

            return [...columns, ...lookups, ...collections, groupItem];
        }

        async function addBlock(node, logicalName) {
            node.focusAdd = true;
            group.children.push(node);
            findNodeTables.set(node, await retrieveFindTable(logicalName).catch(() => null));
        }

        function showItems() {
            const text = input.value.trim().toLowerCase();
            const matches = allItems().filter(item => !text || item.search.includes(text) || item.name.toLowerCase().includes(text));

            // the names which start with the text first
            matches.sort((a, b) => Number(!a.name.toLowerCase().startsWith(text)) - Number(!b.name.toLowerCase().startsWith(text)));
            items = matches.slice(0, 80);

            results.replaceChildren(...items.map((item, index) => el('div', {
                className: 'recordSearchItem',
                on: { click: () => pick(index), mousemove: () => setActive(index) }
            },
                el('div', { className: 'recordSearchName' }, item.name),
                item.detail ? el('div', { className: 'recordSearchDetail' }, item.detail) : null)));

            setVisible(results, items.length > 0 && document.activeElement === input);
            setActive(0);
        }

        function setActive(index) {
            activeIndex = index;
            [...results.children].forEach((child, i) => child.classList.toggle('active', i === index));
            results.children[index]?.scrollIntoView({ block: 'nearest' });
        }

        async function pick(index) {
            const item = items[index];
            if (!item) {
                return;
            }
            input.value = '';
            setVisible(results, false);
            await item.add();
            renderFind();
        }

        function onKeyDown(e) {
            const isOpen = !results.classList.contains('pfwa-hidden');

            if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && items.length) {
                e.preventDefault();
                if (!isOpen) {
                    showItems();
                    return;
                }
                setActive((activeIndex + (e.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length);
            } else if (e.key === 'Enter' && isOpen) {
                e.preventDefault();
                e.stopPropagation(); // not a run
                pick(activeIndex);
            } else if (e.key === 'Escape' && isOpen) {
                e.preventDefault();
                setVisible(results, false);
            }
        }

        return el('div', { className: 'findLine findAddLine' }, createFindJoin(''), el('span', { className: 'findWide' }, el('span', { className: 'recordSearch findAddSearch' }, input, results)));
    }

    // Columns, sort, rows and the request, next to the filter
    function createFindOptions(find) {
        const columnNames = el('datalist', { id: 'pfwaFindColumns' }, [...(find.table?.columns.keys() ?? [])].map(name => el('option', { value: name })));

        const columnsInput = el('input', {
            className: 'findValue',
            value: find.columns.join(', '),
            placeholder: 'all columns',
            ariaLabel: 'columns',
            spellcheck: false,
            on: {
                input: (e) => {
                    find.columns = splitList(e.target.value);
                    updateFindRequest();
                }
            }
        });

        const sortLines = find.sort.map(sort => {
            const columnInput = el('input', {
                className: 'findValue',
                value: sort.column,
                placeholder: 'column',
                ariaLabel: 'sort by column',
                spellcheck: false,
                on: {
                    input: (e) => {
                        sort.column = e.target.value.trim();
                        updateFindRequest();
                    }
                }
            });
            columnInput.setAttribute('list', 'pfwaFindColumns');

            const direction = el('select', {
                className: 'findQuiet',
                ariaLabel: 'sort direction',
                on: {
                    change: (e) => {
                        sort.direction = e.target.value;
                        updateFindRequest();
                    }
                }
            }, el('option', { value: 'asc' }, 'ascending'), el('option', { value: 'desc' }, 'descending'));
            direction.value = sort.direction;

            const remove = el('a', {
                className: 'findRemove',
                href: '#',
                on: {
                    click: (e) => {
                        e.preventDefault();
                        find.sort = find.sort.filter(s => s !== sort);
                        renderFind();
                    }
                }
            }, 'remove');

            return el('div', { className: 'findSortLine' }, columnInput, direction, remove);
        });

        const addSortLink = actionLink('add sort', () => {
            find.sort.push({ column: '', direction: 'asc' });
            renderFind();
            [...state.findSlot.querySelectorAll('.findSortLine input')].pop()?.focus();
        });

        const rowsInput = el('input', {
            className: 'findValue findNarrow',
            value: find.rows,
            placeholder: '5000',
            ariaLabel: 'rows per page',
            title: 'The number of rows on a page, up to 5000. Next page shows the rows after them.',
            on: {
                input: (e) => {
                    find.rows = e.target.value;
                    updateFindRequest();
                }
            }
        });

        // link-entities which return columns, e.g. from a view, are kept as they are
        const keptLines = find.kept.map(link => {
            const attribute = name => link.attributes.find(([key]) => key === name)?.[1];
            const columnCount = JSON.stringify(link).match(/"name":"attribute"/g)?.length ?? 0;
            const remove = el('a', {
                className: 'findRemove',
                href: '#',
                title: 'Leave these columns out',
                on: {
                    click: (e) => {
                        e.preventDefault();
                        find.kept = find.kept.filter(k => k !== link);
                        renderFind();
                    }
                }
            }, 'remove');

            return el('div', { className: 'findKeptLine' },
                el('span', { className: 'findKeptText' }, `${columnCount} ${columnCount === 1 ? 'column' : 'columns'} of ${attribute('name')}`, createMuted(` via ${attribute('to') ?? '?'}${attribute('alias') ? ', as ' + attribute('alias') : ''}`)),
                remove);
        });

        const keptAttributes = Object.entries(find.fetchAttributes);

        const countCheckbox = el('input', {
            type: 'checkbox',
            checked: find.count,
            on: {
                change: (e) => {
                    find.count = e.target.checked;
                    updateFindRequest();
                }
            }
        });

        const copyUrl = actionLink('copy url', (e) => copyFindText(e.target, buildFindQuery(find).url));
        copyUrl.title = 'Copy the url of this query';
        const copyFetch = actionLink('copy FetchXML', (e) => copyFindText(e.target, buildFindQuery(find).pretty));
        copyFetch.title = 'Copy the FetchXML, e.g. for List rows in Power Automate or a plugin';

        state.findRequest = el('div', { className: 'findRequest' });
        state.findProblems = el('div', { className: 'findProblems' });

        const requestHeading = el('div', { className: 'findHeading' }, el('b', {}, 'Request'), el('span', { className: 'findHeadingActions actions' }, copyUrl, copyFetch));

        // the FetchXML text is the whole query
        if (find.textMode) {
            return el('div', { className: 'findOptions' }, requestHeading, state.findProblems);
        }

        return el('div', { className: 'findOptions' },
            columnNames,
            el('div', { className: 'findHeading' }, el('b', {}, 'Columns')),
            columnsInput,
            keptLines,
            el('div', { className: 'findHeading' }, el('b', {}, 'Sort')),
            sortLines,
            el('div', { className: 'actions' }, addSortLink),
            el('div', { className: 'findHeading' }, el('b', {}, 'Rows')),
            el('div', { className: 'findRows' },
                el('label', {}, 'rows per page ', rowsInput),
                el('label', {}, countCheckbox, 'count all rows')),
            keptAttributes.length ? el('div', { className: 'findNote muted' }, 'also kept: ' + keptAttributes.map(([name, value]) => `${name}="${value}"`).join(' ')) : null,
            requestHeading,
            state.findRequest,
            state.findProblems);
    }

    async function copyFindText(link, text) {
        try {
            await navigator.clipboard.writeText(text);
            link.classList.add('copied');
            setTimeout(() => link.classList.remove('copied'), 400);
        } catch {
            alert('Failed to copy');
        }
    }

    // the FetchXML as it will be sent, and what keeps it from running
    function updateFindRequest() {
        const find = state.find;

        if (!state.findProblems || !find) {
            return;
        }

        const query = buildFindQuery(find);

        if (!find.textMode) {
            state.findRequest.textContent = query.pretty;
        }

        const problems = find.showProblems ? query.problems : [];
        state.findProblems.replaceChildren(...problems.map(problem => el('div', {}, problem)));
    }

    // ---------------------------------------------------------------------
    // Results as a table
    // ---------------------------------------------------------------------

    function getSavedLayout() {
        try {
            return localStorage.getItem(layoutStorageKey);
        } catch {
            return null;
        }
    }

    // 'table' or 'expanded'. Without a choice, rows are shown as a table while find is open
    function getCollectionLayout() {
        const layout = getSavedLayout();

        if (layout === 'table' || layout === 'expanded') {
            return layout;
        }

        return window.location.hash === findHash || state.find?.open ? 'table' : 'expanded';
    }

    function setCollectionLayout(layout) {
        try {
            localStorage.setItem(layoutStorageKey, layout);
        } catch {
            // ignore
        }

        renderPanel(state.lastCollection, document.body, state.lastCollectionPluralName);
    }

    // switches to the other layout: 'table' or 'expanded'
    function createLayoutLink() {
        const other = getCollectionLayout() === 'table' ? 'expanded' : 'table';
        const link = actionLink(other, () => setCollectionLayout(other));
        link.title = other === 'table' ? 'Show the rows as a table, a line per row' : 'Show the rows with all their details';

        return link;
    }

    // the FetchXML of this page, as a document, or null
    function readPageFetch() {
        const text = readQueryParameters(window.location.search).find(([key]) => key === 'fetchXml')?.[1];

        try {
            return text == null ? null : parseXml(text);
        } catch {
            return null;
        }
    }

    // Changes the FetchXML of this page, returns the url of the page with it. Null when the FetchXML cannot be read.
    function changePageFetch(change) {
        const doc = readPageFetch();
        const entity = doc?.documentElement.querySelector(':scope > entity');

        if (!entity) {
            return null;
        }

        change(doc.documentElement, entity, doc);

        const parameters = readQueryParameters(window.location.search).map(([key, value]) => [key, key === 'fetchXml' ? new XMLSerializer().serializeToString(doc) : value]);

        return buildQueryUrl(resourcePath, parameters) + window.location.hash;
    }

    // the name of a column in the rows, e.g. a lookup is returned as _primarycontactid_value
    function columnKey(name, keys) {
        return keys.has(`_${name}_value`) ? `_${name}_value` : name;
    }

    // the columns of the table: in the order of the query when it names them, otherwise the primary name first and
    // the others as in the expanded layout. The primary key only when it is asked for, the actions link to the row.
    function collectTableColumns(records, primaryIdAttribute, primaryNameAttribute) {
        const present = new Set();

        for (const record of records) {
            for (const key of Object.keys(record)) {
                if (!isAnnotation(key) && !hiddenKeys.includes(key)) {
                    present.add(key);
                }
            }
        }

        const fetch = readPageFetch();
        const selected = fetch
            ? [...fetch.querySelectorAll('fetch > entity > attribute')].map(a => columnKey(a.getAttribute('name'), present))
            : splitList(readQueryParameters(window.location.search).find(([key]) => key === '$select')?.[1] ?? '');
        const rest = sortKeys([...present].filter(key => !selected.includes(key) && key !== primaryIdAttribute));
        const columns = [...selected.filter(key => present.has(key)), ...rest];

        return columns.includes(primaryNameAttribute) ? [primaryNameAttribute, ...columns.filter(key => key !== primaryNameAttribute)] : columns;
    }

    // the first sort of this page, as the key of the column in the rows
    function readPageSort(keys) {
        const fetch = readPageFetch();

        if (fetch) {
            const order = fetch.querySelector('fetch > entity > order');
            return order?.getAttribute('attribute') ? { column: columnKey(order.getAttribute('attribute'), keys), direction: order.getAttribute('descending') === 'true' ? 'desc' : 'asc' } : null;
        }

        const [column, direction] = (readQueryParameters(window.location.search).find(([key]) => key === '$orderby')?.[1] ?? '').split(',')[0].trim().split(/\s+/);
        return column ? { column, direction: direction?.toLowerCase() === 'desc' ? 'desc' : 'asc' } : null;
    }

    // the url of this page sorted by a column, clicking it again reverses the order. Null when it cannot be sorted on.
    function createSortHeaderLink(key, label, currentSort) {
        const isCurrent = currentSort?.column === key;
        const direction = isCurrent && currentSort.direction === 'asc' ? 'desc' : 'asc';
        let href;

        if (readQueryParameters(window.location.search).some(([k]) => k === 'fetchXml')) {
            // a column of a link-entity, e.g. contact1.fullname, is sorted in the link-entity: not from here
            href = key.includes('.') ? null : changePageFetch((fetch, entity, doc) => {
                entity.querySelectorAll(':scope > order').forEach(order => order.remove());
                fetch.removeAttribute('page');
                fetch.removeAttribute('paging-cookie');

                const order = doc.createElement('order');
                order.setAttribute('attribute', stripLookupProperty(key));
                if (direction === 'desc') {
                    order.setAttribute('descending', 'true');
                }

                // after the columns, where Advanced Find puts it
                const lastAttribute = [...entity.children].filter(child => child.tagName === 'attribute' || child.tagName === 'all-attributes').pop();
                entity.insertBefore(order, lastAttribute ? lastAttribute.nextSibling : entity.firstChild);
            });
        } else {
            const parameters = readQueryParameters(window.location.search).filter(([k]) => k !== '$orderby' && k !== '$skiptoken');
            parameters.push(['$orderby', `${key} ${direction}`]);
            href = buildQueryUrl(resourcePath, parameters) + window.location.hash;
        }

        if (!href) {
            return label;
        }

        return el('a', {
            className: 'sortHeader',
            href,
            title: `Sort by ${label}, ${direction === 'asc' ? 'ascending' : 'descending'}`
        }, label, isCurrent ? (currentSort.direction === 'asc' ? ' ↑' : ' ↓') : '');
    }

    // The next page of a FetchXML query: the next page number, with the paging cookie of this page.
    // The cookie is url encoded twice, see the documentation on paging FetchXML with the Web API.
    function createFetchNextPageLink(pagingCookie) {
        let cookie = null;

        try {
            const encoded = typeof pagingCookie === 'string' ? parseXml(pagingCookie).documentElement.getAttribute('pagingcookie') : null;
            cookie = encoded ? decodeURIComponent(decodeURIComponent(encoded)) : null;
        } catch {
            cookie = null; // the next page without a cookie is slower, but the same rows
        }

        const href = changePageFetch(fetch => {
            fetch.setAttribute('page', String((parseInt(fetch.getAttribute('page'), 10) || 1) + 1));

            if (cookie) {
                fetch.setAttribute('paging-cookie', cookie);
            } else {
                fetch.removeAttribute('paging-cookie');
            }
        });

        return href ? el('a', { href, title: 'Open the next page of rows' }, 'next page') : null;
    }

    // a lookup shows the name of the row it points to, and copies its id
    function createLookupNameField(name, id) {
        const field = el('span', { className: 'string field inlineField' },
            el('span', { className: 'fieldText' }, el('span', { className: 'copyValue' }, formatDisplayText(name ?? id))));

        field.copyText = id;
        field.addEventListener('click', () => copyFieldToClipboard(field, id));

        return field;
    }

    // A value in the table. Choices and yes or no show their label after the value, as in the expanded layout.
    // Money, numbers and dates show the value itself, their formatted value says the same, only longer.
    function createTableCell(record, key) {
        const value = record[key];

        if (isObject(value)) {
            return { content: createMuted(Array.isArray(value) ? `[${value.length} rows]` : '{…}') };
        }

        if (key.startsWith('_') && key.endsWith('_value')) {
            return { content: value == null ? createField('null', value, { extraClasses: ['inlineField'] }) : createLookupNameField(record[key + formattedValueType], value) };
        }

        const formatted = record[key + formattedValueType];
        const showsLabel = formatted != null && (typeof value === 'boolean' || (isNumber(value) && !/\d/.test(formatted)));
        const content = createField(determineType(value), value, { formattedValue: showsLabel ? formatted : undefined, extraClasses: ['inlineField'] });

        return { content, isNumber: isNumber(value) && !showsLabel };
    }

    // Collections as a table: a line per row and a column per column, so the values of a column line up
    function renderCollectionTable(json, { logicalName, pluralName, primaryIdAttribute, primaryNameAttribute, relationship }, canSort) {
        const records = json.value;

        if (records.length === 0) {
            return el('div', { className: 'resultsEmpty muted' }, 'no rows');
        }

        const keys = collectTableColumns(records, primaryIdAttribute, primaryNameAttribute);
        const currentSort = readPageSort(new Set(keys));

        const cells = records.map(record => keys.map(key => createTableCell(record, key)));

        // a column of numbers is aligned right, so its digits line up
        const numeric = keys.map((key, index) => cells.some(row => row[index].isNumber) && cells.every(row => row[index].isNumber || records[cells.indexOf(row)][key] == null));

        const headerCells = keys.map((key, index) => {
            const label = /^_.+_value$/.test(key) ? lookupFieldName(key) : key;
            return el('th', { scope: 'col', className: numeric[index] ? 'numeric' : '' },
                canSort ? createSortHeaderLink(key, label, currentSort) : label);
        });

        const rows = records.map((record, rowIndex) => {
            const id = record[primaryIdAttribute];
            const previewLink = id != null && logicalName ? actionLink('preview', () => previewRecord(pluralName, stripBraces(id))) : null;
            if (previewLink) {
                previewLink.title = 'Show this row next to the others';
            }

            const actions = el('span', { className: 'actions' }, createRowActions(logicalName, pluralName, id, relationship), previewLink);

            return el('tr', {},
                keys.map((key, index) => {
                    const { content } = cells[rowIndex][index];
                    const cell = el('div', { className: 'resultsCell' }, key === primaryNameAttribute ? el('b', {}, content) : content);
                    return el(key === primaryNameAttribute ? 'th' : 'td', { className: numeric[index] ? 'numeric' : '', scope: key === primaryNameAttribute ? 'row' : undefined }, cell);
                }),
                el('td', { className: 'rowActions' }, actions));
        });

        return el('div', { className: 'resultsWrap' },
            el('table', { className: 'resultsTable' },
                el('thead', {}, el('tr', {}, headerCells, el('th', { scope: 'col', className: 'rowActions' }, ''))),
                el('tbody', {}, rows)));
    }

    // ---------------------------------------------------------------------
    // Page
    // ---------------------------------------------------------------------

    async function makeItPretty() {
        addMainCss();

        if (window.location.hash === '#pf') {
            document.body.replaceChildren('Loading your flow...');
        }

        const jsonObject = await odataFetch(window.location.href, false);

        state.currentPluralName = window.location.pathname.split('(').shift().split('/').pop();

        await renderPanel(jsonObject, document.body, state.currentPluralName);

        // do this for Edge, who overrides our styles
        for (const panel of document.getElementsByClassName('panel')) {
            panel.style.display = 'block';
        }
    }

    function addMainCss() {
        if (document.getElementById('pfwaStyles')) {
            return;
        }

        // remove the styles of the browser's json viewer
        for (const style of [...document.head.getElementsByTagName('style')]) {
            style.remove();
        }

        // a row with a very long text which is cut off: the field directly, the primary name (in bold), or the name of a lookup while editing
        const longRow = [
            '.pfwa-row:has(> .longValue:not(.showingAll))',
            '.pfwa-row:has(> b > .longValue:not(.showingAll))',
            '.editing .pfwa-row:has(> .lookupEdit > .longValue:not(.showingAll))',
        ].join(', ');

        document.head.appendChild(el('style', { id: 'pfwaStyles', type: 'text/css' }, `
            body {
                font-size: 13px !important;
            }

            button, select, textarea, input {
                font-family: Arial !important;
                font-size: 13px !important;
            }

            .pfwa-hidden {
                display: none !important;
            }

            .pfwa-root {
                margin: 0;
            }

            .pfwa-block {
                padding-left: 3ch;
            }

            /* the header: a line which sticks to the top of the panel, what is shown on the left, the actions on the page on the right */
            .pfwa-toolbar {
                position: sticky;
                top: 0;
                z-index: 10;
                display: flex;
                flex-wrap: wrap; /* in a narrow panel the actions move below what is shown, instead of out of view */
                align-items: baseline;
                gap: 2px 3ch;
                margin: -10px -10px 6px;
                padding: 8px 10px 6px;
                background: white;
                border-bottom: 1px solid rgba(128, 128, 128, 0.4);
            }

            .headerActions {
                margin-left: auto;
            }

            /* what is shown on the left takes the space next to the actions, and a long text is cut off with '…'.
               Only when even 20 characters do not fit, the actions move below it */
            .headerContext {
                flex: 1 1 20ch;
                min-width: 0;
                overflow: hidden;
                white-space: nowrap;
                text-overflow: ellipsis;
            }

            /* plain inline text, so that the '…' cuts off the name itself instead of hiding it as a whole */
            .headerContext .field, .headerContext .field > * {
                display: inline;
            }

            /* while editing, below the line: the options, the impersonation inputs and the changes to commit */
            .headerBody {
                flex-basis: 100%;
            }

            .headerBody > * {
                margin-top: 4px;
            }

            /* a long list of changes scrolls, so the header does not cover the whole panel */
            .previewChangesDiv {
                max-height: 40vh;
                overflow: auto;
            }

            .previewChangesDiv:empty {
                display: none;
            }

            @media (prefers-color-scheme: dark) {
                .pfwa-toolbar {
                    background: #28282B;
                }
            }

            /* the read parts are shown normally, the edit parts while editing */
            .editing .readOnly, .pfwa-root:not(.editing) .editOnly {
                display: none !important;
            }

            /* actions are separated with ' · ', drawn here so that a hidden action takes its separator with it */
            .actions > :not(.pfwa-hidden) ~ :not(.pfwa-hidden) {
                position: relative;
                margin-left: 3ch;
            }

            /* drawn in the gap in front of the action, outside of it, so it is not underlined and clicking it does not click the action */
            .actions > :not(.pfwa-hidden) ~ :not(.pfwa-hidden)::before {
                content: '·';
                position: absolute;
                left: -3ch;
                width: 3ch;
                text-align: center;
                color: gray;
                pointer-events: none;
            }

            /* the same dot between other parts, e.g. the table name and the primary name in the header */
            .separator {
                display: inline-block;
                width: 3ch;
                text-align: center;
                color: gray;
            }

            @media (prefers-color-scheme: dark) {
                .actions > :not(.pfwa-hidden) ~ :not(.pfwa-hidden)::before, .separator {
                    color: #8c8c8c;
                }
            }

            /* actions after a value on the same line */
            .inlineActions, .lookupEditLinks {
                margin-left: 2ch;
            }

            /* secondary text, e.g. the row count in the header */
            .muted {
                color: gray;
            }

            a.dangerLink {
                color: firebrick;
            }

            /* the actions which save, bold so they draw the eye (and in dark mode in the yellow of the logo) */
            a.primaryLink {
                font-weight: bold;
            }

            /* every active link or action changes colour on hover. In light mode to a deep, saturated blue,
               and delete to pure red. In dark mode it gets lighter, see below */
            a[href]:not(.busy, .disabled):hover {
                color: #0000aa;
            }

            a.dangerLink[href]:not(.busy, .disabled):hover {
                color: #ff0000;
            }

            button:not(:disabled):hover {
                filter: brightness(0.92);
            }

            /* links which open a new tab get the familiar icon, drawn in the colour of the link */
            a[target="_blank"][href]::after {
                content: '';
                display: inline-block; /* not underlined with the link */
                width: 0.8em;
                height: 0.8em;
                margin-left: 0.25em;
                vertical-align: -0.05em;
                background-color: currentColor;
                -webkit-mask: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24'%3E%3Cpath d='M19 19H5V5h7V3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7h-2v7zM14 3v2h3.59l-9.83 9.83 1.41 1.41L19 6.41V10h2V3h-7z'/%3E%3C/svg%3E") no-repeat center / contain;
                mask: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24'%3E%3Cpath d='M19 19H5V5h7V3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7h-2v7zM14 3v2h3.59l-9.83 9.83 1.41 1.41L19 6.41V10h2V3h-7z'/%3E%3C/svg%3E") no-repeat center / contain;
            }

            /* an action which is running or disabled, see actionLink */
            a.busy, a.disabled, a.dangerLink.busy, a.dangerLink.disabled, a.primaryLink.busy, a.primaryLink.disabled {
                color: gray;
                cursor: progress;
            }

            @media (prefers-color-scheme: dark) {
                .muted {
                    color: #8c8c8c;
                }

                a.dangerLink {
                    color: #ff5c5c;
                }

                /* the yellow of the logo, softened */
                a.primaryLink {
                    color: #e3dc6a;
                }

                a.busy, a.disabled, a.dangerLink.busy, a.dangerLink.disabled, a.primaryLink.busy, a.primaryLink.disabled {
                    color: #8c8c8c;
                }

                a[href]:not(.busy, .disabled):hover {
                    color: #8ab4f8;
                }

                a.dangerLink[href]:not(.busy, .disabled):hover {
                    color: #ff7575;
                }

                /* the same yellow, paler */
                a.primaryLink[href]:not(.busy, .disabled):hover {
                    color: #efeaa0;
                }

                button:not(:disabled):hover {
                    filter: brightness(1.6);
                }
            }

            .multiSelectInput {
                width: auto !important;
                margin: 4px 8px 4px 4px !important;
            }

            .multiSelectSubDiv {
                background: white;
                margin-left: 8px;
                padding: 4px 12px 4px 4px;
                display: flex;
                align-items: center;
                border: 1px;
                border-style: solid;
                color: black;
            }

            .multiSelectDiv {
                z-index: 40;
                position: relative !important;
                margin: 4px;
            }

            #transParentOverlay {
                background-color:transparent;
                position:fixed;
                top:0;
                left:0;
                right:0;
                bottom:0;
                margin:0px;
                display:block;
                z-index: 20;
            }

            #relationshipBrowser {
                background-color:white;
                position:absolute;
                top:0;
                left:0;
                right:0;
                bottom:0;
                padding: 20px;
                margin:0px;
                display:grid;
                z-index: 100;
                height: fit-content;
            }

            #relationshipBrowser input {
                max-width: 500px;
            }

            .closeRelationshipsButton {
                position: fixed;
                height: 30px;
                top: 20px;
                right: 20px;
            }

            .relationshipList {
                display: grid;
            }

            .relationshipLink {
                margin: 4px 0px;
                width: fit-content;
            }

            .disabledLink {
                color: LinkText;
                text-decoration: none;
            }

            @media (prefers-color-scheme: dark) {
                #relationshipBrowser {
                    background-color: #28282B;
                }

                .disabledLink {
                    color: #E9E9E9;
                }
            }

            pre
            .string { color: firebrick; }
            .number { color: darkgreen; }
            .boolean { color: blue; }
            .null { color: magenta; }
            .guid { color: firebrick; }
            .primarykey { color: #0000EE; }

            @media (prefers-color-scheme: dark) {
            *:not(svg, path, a) {
                color: #d3d3d3f2;
            }

            .multiSelectSubDiv {
                background: #131313;
                color: #d3d3d3f2;
            }

            pre
            .string { color: #5cc3ed; }
            .number { color: #5bd75b; }
            .boolean { color: #5bd75b; }
            .null { color: #ae82eb; }
            .guid { color: #5cc3ed; }
            .primarykey { color: tomato; }

            body {
                background: #28282B;
            }

            a {
                color: #E9E9E9;
            }

            button {
                background: #131313;
            }
            }

            .panel input {
                width: 300px;
                margin: 0 0 0 8px;
            }

            @media (prefers-color-scheme: dark) {
                .panel input {
                    background: #131313;
                    border-color: #18181a;
                }
            }

            .panel textarea {
                width: 400px;
                margin: 0 0 0 20px;
            }

            @media (prefers-color-scheme: dark) {
                .panel textarea {
                    background: #131313;
                }
            }

            .panel select {
                margin: 0 0 0 8px;
            }

            @media (prefers-color-scheme: dark) {
                .panel select {
                    background: #131313;
                }
            }

            .panel option:empty {
                display:none;
            }

            /* fields */

            .field {
                display: inline-flex;
                cursor: pointer;
            }

            .panel .field:not(.lookupField, .inlineField), .panel .lookupDisplay {
                margin-right: 24px;
                padding-right: 16px;
            }

            /* the formatted value is secondary to the raw value, so it is dimmed */
            .field .formattedValue {
                color: gray;
            }

            /* the text of a field and the part which is copied keep the color of the field
               (also in dark mode, where *:not(svg, path, a) would make them gray) */
            .field .fieldText, .field .copyValue {
                color: inherit;
            }

            /* the whole field is clickable, but only the part which is copied is underlined on hover and flashes when copied */
            .panel:not(.editing) .field:hover .copyValue, .panel:not(.editing) .copyableKey:hover {
                text-decoration: underline dotted;
            }

            .panel:not(.editing) .copyableKey {
                cursor: pointer;
            }

            .field.copied .copyValue, .copyableKey.copied {
                background: rgba(128, 128, 128, 0.35);
            }

            /* A very long text is cut off at the edge of the page with '…', followed by 'show all', see createField.
               Its row becomes a flex row, so the field can shrink to the space left after the column name */
            ${longRow} {
                display: flex;
            }

            :is(${longRow}) > .longValue, :is(${longRow}) > b, :is(${longRow}) > b > .longValue, :is(${longRow}) > .lookupEdit > .longValue {
                flex: 0 1 auto;
                min-width: 0;
            }

            :is(${longRow}) > b {
                display: flex;
            }

            .longValue:not(.showingAll) > .fieldText {
                display: block;
                min-width: 0;
                overflow: hidden;
                white-space: nowrap;
                text-overflow: ellipsis;
            }
            .showAllLink {
                flex: none;
                margin-left: 1ch;
            }

            /* while editing, the editor shows all of the value */
            .editing .showAllLink {
                display: none;
            }

            /* While editing, the editors in such a row become parts of the flex row, so they are laid out as in any other row:
               an input stays on the line, a block (a textarea, the lookup edit panel) takes a line of its own */
            .editing :is(${longRow}) {
                flex-wrap: wrap;
            }

            .editing :is(${longRow}) > :is(.fieldEditor, .lookupEdit) {
                display: contents;
            }

            .editing :is(${longRow}) > :is(.fieldEditor, .lookupEdit) > div {
                flex-basis: 100%;
            }

            .editing :is(${longRow}) > .longValue, .editing :is(${longRow}) > b, .editing :is(${longRow}) > .lookupEdit > .longValue {
                flex: 1 1 0;
            }

            /* all of a long text, wrapped to the width of the page instead of one very long line */
            .field.showingAll {
                display: inline;
            }

            .field.showingAll > .fieldText {
                white-space: pre-wrap;
                overflow-wrap: anywhere;
            }

            @media (prefers-color-scheme: dark) {
                .field .formattedValue {
                    color: #8c8c8c;
                }
            }

            /* edit mode */

            .lookupEdit {
                display: none;
            }

            .editing .lookupEdit {
                display: unset;
            }

            .editing .lookupDisplay, .locked .lookupEditLinks {
                display: none;
            }

            .editing .field {
                cursor: auto;
                height: 20px;
            }

            /* a textarea goes on a line of its own below the row (a block breaks out of the line), with an empty line below it */
            .memoEditor {
                padding-bottom: 1lh;
            }

            .memoEditor textarea {
                display: block;
            }

            /* the editor goes right after the value, as high as the field (the spacing of the field goes after the editor) */
            .editing .field:has(+ .fieldEditor), .editing b:has(+ .fieldEditor) > .field {
                margin-right: 0;
                padding-right: 0;
            }

            .editing .fieldEditor:not(:has(> .memoEditor)) {
                display: inline-flex;
                height: 20px;
                vertical-align: top;
                margin-right: 24px;
                padding-right: 16px;
            }

            /* the line of a memo value is not raised, so the textarea follows right below it */
            .editing .field:has(+ .fieldEditor > .memoEditor), .editing b:has(+ .fieldEditor > .memoEditor) > .field {
                height: auto;
            }

            .editing .lookupField {
                margin: 1px 0 -2px 0;
            }

            /* the edit options, the first line of the main row while editing, e.g. '[x] preview changes  [ ] bypass plugins' */
            .editOption {
                margin-right: 2ch;
                cursor: pointer;
            }

            .panel .editOption input {
                cursor: pointer; /* checkboxes don't inherit the cursor of their label */
                width: auto;
                margin: 0 4px 0 0;
                vertical-align: -2px;
            }

            /* while the changes are previewed, the options are disabled */
            .locked .editOption, .panel .editOption input:disabled {
                cursor: default;
            }

            .lookupEditRow, .makeLookupNullDiv {
                padding-left: 3ch;
            }

            .lookupSelectTable {
                height: 22px;
            }

            .lookupPreview {
                margin-left: 10px;
            }

            /* row search dropdown of the lookup and impersonation inputs */

            .recordSearch {
                position: relative;
                display: inline-block;
            }

            .recordSearchResults {
                position: absolute;
                top: 100%;
                left: 8px;
                z-index: 40;
                min-width: 300px;
                max-width: 600px;
                background: white;
                border: 1px solid #a0a0a0;
                box-shadow: 0 2px 6px rgba(0, 0, 0, 0.25);
            }

            .recordSearchItem {
                padding: 3px 6px;
                cursor: pointer;
            }

            .recordSearchItem.active {
                background: #dde7f5;
            }

            .recordSearchName, .recordSearchDetail {
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
            }

            .recordSearchDetail {
                font-size: 11px;
                opacity: 0.7;
            }

            .recordSearchEmpty {
                padding: 3px 6px;
                font-style: italic;
                opacity: 0.7;
            }

            @media (prefers-color-scheme: dark) {
                .recordSearchResults {
                    background: #131313;
                    border-color: #444;
                }

                .recordSearchItem.active {
                    background: #2f3a4d;
                }
            }

            /* changes preview table, in the header */

            .panel table {
                color: black;
                margin: 0;
                border-collapse: collapse;
                border: 1px solid black;
                table-layout: fixed;
                width: 100%;
            }

            .panel thead td {
                font-weight: bold;
            }

            .panel td {
                padding: 4px;
                border: 1px solid;
                overflow:auto;
            }

            /* panels */

            .panel {
                padding:10px;
                margin:0px;
                text-wrap:nowrap;
                display:block;
            }

            .bodyPreviewed {
                display: inline-flex;
                margin-top: 0px;
                margin-bottom: 0px;
            }

            /* side by side panels which scroll independently, so their toolbars stay in view */
            .prePreviewed {
                width: 48vw;
                overflow-x: scroll !important;
                overflow-y: scroll !important;
                height: 100vh;
                box-sizing: border-box;
                margin: 0px;
            }

            /* the panel scrolls by itself, and sticky is measured inside its padding: stick at the very top */
            .prePreviewed .pfwa-toolbar {
                top: -10px;
            }

            /* find: the filter on the left, the columns, sort, rows and request on the right */

            .findSection {
                display: flex;
                flex-wrap: wrap;
                gap: 16px 36px;
                margin: -6px -10px 8px;
                padding: 12px 14px 16px;
                background: rgba(0, 0, 0, 0.03);
                border-bottom: 1px solid rgba(128, 128, 128, 0.4);
                white-space: normal;
                text-wrap: wrap;
                line-height: 1.25;
            }

            .findFilter {
                flex: 1.7 1 520px;
                min-width: 0;
            }

            .findOptions {
                flex: 1 1 340px;
                min-width: 0;
            }

            .findSection input, .findSection select, .findSection textarea {
                font-family: inherit !important;
                color: inherit;
                box-sizing: border-box;
                min-width: 0;
                margin: 0;
            }

            .panel .findSection input:not([type="checkbox"]), .panel .findSection select {
                width: 100%;
                height: 24px;
                margin: 0;
                padding: 0 6px;
                background: transparent;
                border: 1px solid transparent;
            }

            .panel .findSection input[type="checkbox"] {
                width: auto;
                margin: 0 6px 0 0;
                vertical-align: -2px;
            }

            /* only the values are boxed, the column and the operator stay quiet */
            .panel .findSection input.findValue, .panel .findSection select.findValue {
                background: white;
                border-color: #b8b8b8;
            }

            .findSection select.findQuiet {
                color: #555;
                cursor: pointer;
            }

            .findSection .findQuiet:hover, .findSection .findQuiet:focus {
                border-color: rgba(128, 128, 128, 0.5) !important;
            }

            .findHeading {
                display: flex;
                align-items: center;
                gap: 8px;
                min-height: 24px;
                margin-top: 14px;
            }

            .findFilter > .findHeading:first-child, .findOptions > .findHeading:nth-child(2) {
                margin-top: 0;
            }

            .findHeading > select {
                flex: 0 1 250px;
            }

            .findHeadingActions {
                margin-left: auto;
                white-space: nowrap;
            }

            .findNote {
                margin: 4px 0 4px 34px;
            }

            /* a line of the filter: how it joins the line before it, the column, the operator, the value and remove */
            .findLine {
                display: grid;
                grid-template-columns: 30px minmax(0, 1fr) minmax(0, 0.9fr) minmax(0, 1.3fr) 56px;
                gap: 4px;
                align-items: center;
                min-height: 28px;
            }

            .findLine:hover, .findLine:focus-within {
                background: rgba(128, 128, 128, 0.08);
            }

            .findJoin {
                color: gray;
                text-align: right;
            }

            .findColumn {
                padding-left: 7px;
                overflow: hidden;
                text-overflow: ellipsis;
                white-space: nowrap;
            }

            .findUnknown {
                text-decoration: underline wavy firebrick;
            }

            /* a group, lookup or related rows: what it is spans the line, its lines are indented below it */
            .findWide {
                grid-column: 2 / 5;
                display: flex;
                align-items: center;
                gap: 8px;
                min-width: 0;
            }

            .findWide > b {
                padding-left: 7px;
            }

            .findWide > select {
                flex: 0 1 250px;
            }

            .findNested {
                margin-left: 34px;
                padding-left: 8px;
                border-left: 1px solid rgba(128, 128, 128, 0.4);
            }

            .findRemove {
                visibility: hidden;
                color: gray;
                justify-self: end;
                padding-right: 4px;
            }

            .findLine:hover > .findRemove, .findLine:focus-within > .findRemove, .findSortLine:hover > .findRemove, .findRemove:focus {
                visibility: visible;
            }

            .findValueCell, .findValueRow, .findPair, .findLookupValue {
                display: flex;
                align-items: center;
                gap: 6px;
                min-width: 0;
            }

            .findValueRow > .findKind {
                flex: 0 0 auto;
                width: auto !important;
            }

            /* 'value or column' only on the line you are on, unless it compares with a column */
            .findLine:not(:hover, :focus-within) .findKind:not(.findKindColumn) {
                display: none;
            }

            .findLookupValue > .recordSearch {
                flex: 1 1 auto;
                min-width: 0;
            }

            .findLookupValue > select {
                flex: 0 0 auto;
                width: auto !important;
            }

            .findLookupName {
                margin: 0;
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
                max-width: 20ch;
            }

            .findSection .recordSearchResults {
                left: 0;
            }

            .panel .findSection input.findNarrow {
                width: 64px;
            }

            .findChecks {
                display: flex;
                flex-wrap: wrap;
                gap: 2px 2ch;
                padding: 3px 0;
            }

            .findCheck {
                white-space: nowrap;
                cursor: pointer;
            }

            .findAddSearch {
                display: block;
                flex: 0 1 330px;
            }

            .panel .findSection input.findAdd {
                border: 1px dashed #a8a8a8;
            }

            .panel .findSection textarea.findText {
                display: block;
                width: 100%;
                min-height: 24lh;
                margin-top: 6px;
                padding: 6px;
                font-size: 12px !important;
                white-space: pre;
                tab-size: 2;
            }

            /* the columns of a related table which are kept as they are, e.g. from a view */
            .findKeptLine {
                display: grid;
                grid-template-columns: minmax(0, 1fr) 56px;
                gap: 4px;
                align-items: center;
                min-height: 24px;
                padding-left: 7px;
            }

            .findKeptText {
                overflow: hidden;
                text-overflow: ellipsis;
                white-space: nowrap;
            }

            .findKeptLine:hover > .findRemove, .findKeptLine:focus-within > .findRemove {
                visibility: visible;
            }

            .findSortLine {
                display: grid;
                grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) 56px;
                gap: 4px;
                align-items: center;
                margin-top: 4px;
            }

            .findOptions > .actions {
                margin-top: 4px;
            }

            .findRows {
                display: flex;
                flex-wrap: wrap;
                align-items: center;
                gap: 6px 3ch;
                margin-top: 6px;
            }

            .findRows label {
                display: flex;
                align-items: center;
                gap: 8px;
                cursor: pointer;
            }

            .findRequest {
                margin-top: 6px;
                padding: 8px 10px;
                font-size: 12px;
                line-height: 1.5;
                max-height: 50vh;
                overflow: auto;
                white-space: pre-wrap;
                overflow-wrap: anywhere;
                background: white;
                border: 1px solid #c8c8c8;
            }

            .findProblems > div {
                margin-top: 4px;
                color: firebrick;
            }

            @media (prefers-color-scheme: dark) {
                .findSection {
                    background: rgba(0, 0, 0, 0.16);
                }

                .panel .findSection input:not([type="checkbox"]), .panel .findSection select {
                    color: #e4e4e4;
                }

                .panel .findSection input.findValue, .panel .findSection select.findValue {
                    background: #131313;
                    border-color: #484848;
                }

                .panel .findSection select.findQuiet, .findJoin, .findRemove {
                    color: #a8a8a8;
                }

                .findSection select option {
                    background: #131313;
                }

                .findSection input::placeholder, .findSection textarea::placeholder {
                    color: #9a9a9a;
                }

                .panel .findSection input.findAdd {
                    border-color: #5a5a5a;
                }

                .findRequest {
                    background: #131313;
                    border-color: #444;
                    color: #b4b4b4;
                }

                .findProblems > div {
                    color: #ff7575;
                }

                .findUnknown {
                    text-decoration-color: #ff5c5c;
                }
            }

            /* rows as a table: a line per row, so the values of a column line up */

            .resultsWrap {
                overflow-x: auto;
            }

            .panel table.resultsTable {
                width: auto;
                min-width: 100%;
                table-layout: auto;
                border: 0;
                border-collapse: separate;
                border-spacing: 0;
                color: inherit;
            }

            .panel .resultsTable th, .panel .resultsTable td {
                height: 27px;
                padding: 0 8px;
                border: 0;
                border-bottom: 1px solid rgba(128, 128, 128, 0.18);
                text-align: left;
                font-weight: normal;
                white-space: nowrap;
                overflow: visible;
                vertical-align: middle;
            }

            .panel .resultsTable thead th {
                color: gray;
                border-bottom-color: rgba(128, 128, 128, 0.45);
            }

            .panel .resultsTable tbody tr:last-child > * {
                border-bottom: 0;
            }

            .panel .resultsTable tbody tr:hover > * {
                background: rgba(128, 128, 128, 0.08);
            }

            .panel .resultsTable .numeric {
                text-align: right;
            }

            .resultsCell {
                max-width: 40ch;
                overflow: hidden;
                text-overflow: ellipsis;
            }

            .resultsCell .field, .resultsCell .field > .fieldText {
                display: inline;
            }

            .sortHeader {
                color: inherit;
                text-decoration: none;
            }

            .sortHeader:hover {
                text-decoration: underline;
            }

            .panel .resultsTable td.rowActions {
                text-align: right;
            }

            /* the actions on a row stay in the background of the values */
            .resultsTable .rowActions a:not(:hover) {
                color: gray;
            }

            @media (prefers-color-scheme: dark) {
                .resultsTable .rowActions a:not(:hover) {
                    color: #8c8c8c;
                }
            }

            .resultsEmpty {
                padding: 8px 0;
            }

            @media (prefers-color-scheme: dark) {
                .panel .resultsTable thead th, .sortHeader {
                    color: #9a9a9a;
                }
            }

            /* flow editor */

            .monacoContainer {
                height: 94vh;
                width: 98vw;
                box-sizing: border-box;
            }

            .monacoActions {
                height: 2em;
                display: flex;
                align-items: center;
                gap: 8px;
                border-top: 1px solid #aaa;
                padding: 0.2em;
                box-sizing: border-box;
            }

            .monacoActions button, .monacoActions input, .monacoLabel {
                cursor: pointer;
            }

            .monacoActions input {
                width: unset;
            }
            `));
    }

    document.addEventListener('mouseover', showCopyTooltip);

    await makeItPretty();
})()
