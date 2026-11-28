ej.base.enableRipple(window.ripple)
/**
 * Spreadsheet Editor Adapter.
 */
function SpreadsheetEditorAdapter(spreadsheet, serviceUrl, currentUser, roomName) {
    this.spreadsheet = spreadsheet;
    this.serviceUrl = serviceUrl;
    if (!this.serviceUrl.endsWith('/')) {
        this.serviceUrl += '/';
    }
    this.currentUser = currentUser;
    this.roomName = roomName;
    this.currentRoomName = roomName;
}

SpreadsheetEditorAdapter.prototype.loadFromServer = function (fileName) {
    var adapter = this;

    if (!adapter.spreadsheet.collaborativeEditingModule) {
        return Promise.reject(
            new Error(
                'CollaborativeEditing module is unavailable. Ensure that ' +
                'CollaborativeEditing is injected and ' +
                'enableCollaborativeEditing is set to true.'
            )
        );
    }

    return fetch(
        adapter.serviceUrl + 'api/CollaborativeEditing/ImportFile',
        {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({
                fileName: fileName,
                roomName: adapter.roomName
            })
        }
    ).then(function (response) {
        if (!response.ok) {
            throw new Error(
                'Failed to load document from collaborative editing service.'
            );
        }

        return response.text();
    }).then(function (responseText) {
        var data = JSON.parse(responseText);

        adapter.spreadsheet.collaborativeEditingModule.updateRoomInfo(
            adapter.roomName,
            data.version,
            adapter.serviceUrl + 'api/CollaborativeEditing/'
        );

        adapter.spreadsheet.collaborativeEditingModule.setLocalUser(
            adapter.currentUser
        );

        if (data.sfdt) {
            adapter.spreadsheet.openFromJson({
                file: data.sfdt
            });
        }

        return adapter.roomName;
    });
};

SpreadsheetEditorAdapter.prototype.sendActionToServer = function (action) {
    if (!action) {
        return;
    }

    this.spreadsheet.collaborativeEditingModule.sendActionToServer(action);
};

SpreadsheetEditorAdapter.prototype.applyRemoteAction = function (action, data) {
    if (!data) {
        return;
    }

    this.spreadsheet.collaborativeEditingModule.applyRemoteAction(
        action,
        data.payload
    );
};

/**
 * Resolves the collaborative editing room from the URL query string.
 */
function resolveRoomName() {
    var currentUrl = new URL(window.location.href);
    var roomName = (
        currentUrl.searchParams.get('id') || ''
    ).trim();

    if (!roomName) {
        var hash = currentUrl.hash;
        var queryIndex = hash.indexOf('?');

        if (queryIndex > -1) {
            var hashParameters = new URLSearchParams(
                hash.substring(queryIndex + 1)
            );

            roomName = (
                hashParameters.get('id') || ''
            ).trim();

            currentUrl.hash = hash.substring(0, queryIndex);
        }
    }

    if (!roomName) {
        roomName = Math.random()
            .toString(32)
            .slice(2);
    }

    currentUrl.searchParams.set('id', roomName);

    window.history.replaceState(
        {},
        '',
        currentUrl.toString()
    );

    return roomName;
}

/**
 * Collaborative Editing sample.
 */

    var serviceUrl =
        'https://appservice-267100-e9c8cxaab6a2dfeu.centralindia-01.azurewebsites.net/';
    var collaboratorNames = [
        'Alex Morgan', 'Avery Brooks', 'Blake Turner', 'Cameron Reed',
        'Casey Parker', 'Charlie Evans', 'Dakota Hayes', 'Drew Bennett',
        'Elliot Cooper', 'Emerson Clark', 'Finley Adams', 'Frankie Collins',
        'Harper Lewis', 'Hayden Scott', 'Jamie Carter', 'Jordan Mitchell',
        'Jules Anderson', 'Kai Roberts', 'Kelly Morgan', 'Kendall Bailey',
        'Lane Foster', 'Logan Murphy', 'Marley Hughes', 'Morgan Bell',
        'Noel Richardson', 'Oakley Ward', 'Parker James', 'Payton Brooks',
        'Quinn Stewart', 'Reese Phillips', 'Remy Watson', 'Riley Turner',
        'Robin Coleman', 'Rowan Jenkins', 'Sage Perry', 'Sam Taylor',
        'Shawn Baker', 'Skyler Price', 'Spencer Russell', 'Sydney Griffin',
        'Taylor Foster', 'Terry Howard', 'Toby Simmons', 'Tracy Patterson',
        'Val Carter', 'Wesley Morris', 'Winter Bennett', 'Zion Parker',
        'Arden Wells', 'Bailey Ross'
    ];
    var roomName = resolveRoomName();
    var collaborationAdapter = null;
    var collaborationClient = null;
    var collaborationInitialized = false;
    var copiedStateTimer = null;
    var shareTooltip = null;
    var shareButton = null;
    var copyButton = null;

    var collaborativeEditingModule =
        ej.spreadsheet.CollaborativeEditing ||
        ej.spreadsheet.CollaborativeEditingHandler;

    if (!collaborativeEditingModule) {
        throw new Error(
            'Collaborative editing is unavailable in the loaded Spreadsheet bundle.'
        );
    }

    ej.spreadsheet.Spreadsheet.Inject(
        collaborativeEditingModule
    );

    var spreadsheet = new ej.spreadsheet.Spreadsheet({
        sheets: [
            {
                name: 'Order Details',
                ranges: [
                    {
                        dataSource: orderDetails,
                        startCell: 'A1'
                    }
                ]
            }
        ],
        enableCollaborativeEditing: true,
        created: onCreated,
        actionComplete: onActionComplete
    });

    spreadsheet.appendTo('#spreadsheet');

    shareButton = new ej.buttons.Button({
        content: 'Share',
        cssClass: 'e-primary'
    });
    shareButton.appendTo('#collaboration-share-button');

    copyButton = new ej.buttons.Button({
        content: 'Copy URL',
        cssClass: 'e-primary'
    });
    copyButton.appendTo('#collaboration-copy-url');

    var shareButtonElement = document.getElementById(
        'collaboration-share-button'
    );
    var copyButtonElement = document.getElementById(
        'collaboration-copy-url'
    );
    var shareUrlInput = document.getElementById(
        'collaboration-share-url'
    );
    var tooltipContent = document.getElementById(
        'collaboration-share-tooltip'
    );

    shareTooltip = new ej.popups.Tooltip({
        content: tooltipContent,
        opensOn: 'Custom',
        position: 'BottomCenter',
        cssClass: 'collaboration-share-tooltip',
        showTipPointer: true,
        isSticky: false
    });
    shareTooltip.appendTo(shareButtonElement);

    shareButtonElement.addEventListener(
        'click',
        toggleShareTooltip
    );
    copyButtonElement.addEventListener(
        'click',
        copyShareUrl
    );
    shareUrlInput.addEventListener(
        'focus',
        function () {
            shareUrlInput.select();
        }
    );
    document.addEventListener(
        'mousedown',
        handleDocumentMouseDown
    );
    document.addEventListener(
        'scroll',
        closeShareTooltip,
        true
    );
    window.addEventListener(
        'resize',
        closeShareTooltip
    );

    function onCreated() {
        initializeCollaboration();
    }

    function onActionComplete(args) {
        if (!collaborationClient ||
            !collaborationAdapter ||
            !collaborationInitialized) {
            return;
        }

        collaborationAdapter.sendActionToServer(args);
    }

    function initializeCollaboration() {
        if (collaborationInitialized) {
            return;
        }

        collaborationInitialized = true;

        var currentUser = getCurrentUserName();

        collaborationAdapter = new SpreadsheetEditorAdapter(
            spreadsheet,
            serviceUrl,
            currentUser,
            roomName
        );

        collaborationAdapter.loadFromServer('Sample')
            .then(function () {
                collaborationClient =
                    new ej.collaborator.CollaborationClient(
                        collaborationAdapter,
                        {
                            serviceUrl: serviceUrl,
                            currentUser: currentUser
                        }
                    );

                return collaborationClient.joinRoomAsync(roomName);
            })
            .then(function () {
                shareUrlInput.value = getShareUrl();
            })
            .catch(function (error) {
                collaborationInitialized = false;
                collaborationAdapter = null;
                collaborationClient = null;

                console.error(
                    '[Collaborative Editing] Failed to join the room.',
                    error
                );
            });
    }

    function toggleShareTooltip() {
        var tooltipElement = document.querySelector(
            '.collaboration-share-tooltip.e-tooltip-wrap'
        );

        if (tooltipElement &&
            tooltipElement.classList.contains('e-popup-open')) {
            closeShareTooltip();
        } else {
            shareUrlInput.value = getShareUrl();
            shareTooltip.open(shareButtonElement);
        }
    }

    function closeShareTooltip() {
        if (shareTooltip) {
            shareTooltip.close();
        }
    }

    function handleDocumentMouseDown(event) {
        var target = event.target;
        var tooltipElement = document.querySelector(
            '.collaboration-share-tooltip.e-tooltip-wrap'
        );

        if ((shareButtonElement &&
            shareButtonElement.contains(target)) ||
            (tooltipElement && tooltipElement.contains(target))) {
            return;
        }

        closeShareTooltip();
    }

    function copyShareUrl() {
        var collaborationUrl = getShareUrl();
        shareUrlInput.value = collaborationUrl;

        if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(collaborationUrl)
                .then(function () {
                    showCopiedState();
                })
                .catch(function () {
                    copyShareUrlUsingSelection();
                });
        } else {
            copyShareUrlUsingSelection();
        }
    }

    function copyShareUrlUsingSelection() {
        shareUrlInput.select();
        document.execCommand('copy');
        showCopiedState();
    }

    function showCopiedState() {
        copyButton.content = 'Copied!';
        copyButton.dataBind();

        if (copiedStateTimer) {
            window.clearTimeout(copiedStateTimer);
        }

        copiedStateTimer = window.setTimeout(
            function () {
                copyButton.content = 'Copy URL';
                copyButton.dataBind();
            },
            3000
        );
    }

    function getCurrentUserName() {
        var currentUrl = new URL(window.location.href);
        var userName = (
            currentUrl.searchParams.get('name') || ''
        ).trim();

        if (!userName) {
            var hash = currentUrl.hash;
            var queryIndex = hash.indexOf('?');

            if (queryIndex > -1) {
                var hashParameters = new URLSearchParams(
                    hash.substring(queryIndex + 1)
                );

                userName = (
                    hashParameters.get('name') || ''
                ).trim();
            }
        }

        if (userName) {
            return userName;
        }

        return generateCollaboratorName();
    }

    function generateCollaboratorName() {
        return collaboratorNames[
            Math.floor(
                Math.random() * collaboratorNames.length
            )
        ];
    }

    function getShareUrl() {
        var currentUrl = new URL(window.location.href);
        var hash = currentUrl.hash;
        var queryIndex = hash.indexOf('?');

        if (queryIndex > -1) {
            currentUrl.hash = hash.substring(0, queryIndex);
        }

        currentUrl.searchParams.set('id', roomName);
        currentUrl.searchParams.delete('name');

        return currentUrl.toString();
    }

