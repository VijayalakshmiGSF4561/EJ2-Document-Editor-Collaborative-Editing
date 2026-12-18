function DocxEditorCollaborativeEditingAdapter(container, serviceUrl, currentUser) {
    this.container = container;
    this.serviceUrl = serviceUrl.endsWith('/')
        ? serviceUrl
        : serviceUrl + '/';
    this.currentUser = currentUser;
    this.currentFileName = '';
    this.currentRoomName = '';
}

DocxEditorCollaborativeEditingAdapter.prototype.loadFromServer =
    function (wopiSrc, accessToken, roomName) {
        var adapter = this;

        return fetch(
            adapter.serviceUrl +
            'api/CollaborativeEditing/ImportFile',
            {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    fileName: adapter.currentFileName || 'Giant Panda.docx',
                    roomName: roomName,
                    wopiSrc: wopiSrc,
                    accessToken: accessToken
                })
            }
        ).then(function (response) {
            if (!response.ok) {
                throw new Error(
                    'Collaborative import failed. HTTP status: ' +
                    response.status
                );
            }

            return response.text();
        }).then(function (responseText) {
            var data = JSON.parse(responseText);

            if (typeof data === 'string') {
                data = JSON.parse(data);
            }

            adapter.currentFileName =
                data.fileName || adapter.currentFileName || 'Giant Panda.docx';

            var fileNameElement =
                document.getElementById(
                    'documentFileName'
                );

            if (fileNameElement) {
                fileNameElement.textContent =
                    adapter.currentFileName;
            }

            adapter.currentRoomName = roomName || '';

            if (data.userName) {
                adapter.currentUser =
                    data.userName;
            }

            adapter.container.currentUser =
                adapter.currentUser;

            adapter.container.documentEditor.documentName =
                getFileNameWithoutExtension(
                    adapter.currentFileName
                );

            var sfdt = data.sfdt;

            if (!sfdt) {
                throw new Error(
                    'Collaborative import returned no SFDT payload.'
                );
            }

            if (typeof sfdt === 'object') {
                sfdt = JSON.stringify(sfdt);
            }

            var opened;
            var openedPromise = new Promise(function (resolve) {
                opened = resolve;
            });

            function continueLoad() {

                var module =
                    adapter.container
                        .documentEditor
                        .collaborativeEditingHandlerModule ||
                    adapter.container
                        .documentEditor
                        .collaborativeEditingModule;

                if (!module) {

                    requestAnimationFrame(
                        continueLoad
                    );

                    return;
                }

                module.updateRoomInfo(
                    roomName,
                    data.version,
                    adapter.serviceUrl +
                    'api/CollaborativeEditing/'
                );

                adapter.container.documentEditor.open(
                    sfdt
                );
                opened();
            }

            continueLoad();
            // Wait until the module exists and the document is open,
            // so the caller's join and catch-up never run early.
            return openedPromise.then(function () {
            return {
                fileName: adapter.currentFileName,
                sfdt: sfdt,
                version: data.version,
                userName: adapter.currentUser,
                // Write permission from WOPI CheckFileInfo,
                // consumed by the page to set read-only mode.
                canWrite: data.canWrite !== false
            };
            });
        });
    };

DocxEditorCollaborativeEditingAdapter.prototype.sendActionToServer =
    function (action) {

        if (!action) {
            return;
        }

        var module =
            this.container.documentEditor.collaborativeEditingHandlerModule ||
            this.container.documentEditor.collaborativeEditingModule;

        if (!module) {
            console.error(
                "Collaborative editing module is not available."
            );
            return;
        }

        module.sendActionToServer(action);
    };

    // Fetch actions newer than the imported version.
    // This catches changes made between ImportFile and joining the room.
    DocxEditorCollaborativeEditingAdapter.prototype.catchUpOnJoin =
        function () {

            var module = this.container.documentEditor.collaborativeEditingHandlerModule;

            if (module) {
                module.checkAndRetriveChangesFromServer();
            }
        };

DocxEditorCollaborativeEditingAdapter.prototype.applyRemoteAction =
    function (action, data) {

        if (!data) {
            return;
        }

        var module =
            this.container.documentEditor.collaborativeEditingHandlerModule ||
            this.container.documentEditor.collaborativeEditingModule;

        if (!module) {
            console.error(
                "Collaborative editing module is not available."
            );
            return;
        }

        module.applyRemoteAction(
            action,
            data.payload
        );
    };

export { DocxEditorCollaborativeEditingAdapter };

function getFileNameWithoutExtension(fileName) {
    if (!fileName) {
        return 'Document';
    }

    return fileName.replace(
        /\.[^/.]+$/,
        ''
    );
}
