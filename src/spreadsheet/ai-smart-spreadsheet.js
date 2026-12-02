this.default = function () {
    /**
     * Smart Spreadsheet Sample
     */

    // Inject the AI Assist module into the Spreadsheet component for enabling AI features.
    ej.spreadsheet.Spreadsheet.Inject(ej.spreadsheet.AIAssist);

    /* custom code start */
    var visitorId = null;
    fingerPrint().then(function (id) {
        visitorId = id;
    });
    /* custom code end */

    var column = [
        { width: 88 }, { width: 120 }, { width: 106 }, { width: 98 }, { width: 110 }, { width: 110 }, { width: 110 }, { width: 98 }, { width: 130 }
    ];
    var columnSytle = {
        border: '1px solid #A6A6A6', textAlign: 'center', verticalAlign: 'middle', fontWeight: 'bold'
    };
    var sheet = [
        {
            ranges: [{
                dataSource: grossPay1,
                startCell: 'A3'
            },
            ],
            name: 'Gross Pay',
            rows: [{
                cells: [{
                    value: 'Gross Pay Calculation',
                    style: {
                        fontSize: '20pt', fontWeight: 'bold', textAlign: 'center', backgroundColor: '#B3FFB3', verticalAlign: 'middle'
                    }
                }]
            },
            {
                index: 13,
                cells: [{
                    index: 7, value: 'Total Gross',
                    style: columnSytle
                }, {
                    index: 8,
                    formula: '=Sum(I4:I13)', format: '$#,##0.00',
                    style: columnSytle
                }]
            }
            ],
            columns: column
        }];

    var requestUrl = 'Enter your AI SERVICE URL' + '/api/AIAssist/Chat';
    /* custom code start */
    requestUrl = 'https://document.syncfusion.com/web-services/ej2-documents-ai-service/api/AIAssist/Chat';
    /* custom code end */

    var aiAssistSettings = {
        requestUrl: requestUrl,
        placeholder: 'Ask the AI about this sheet.',
        promptSuggestions: [
            'Analyze this dataset and summarize',
            'Highlight important values in this sheet',
            'Format this sheet for better readability'
        ]
    };

    function OnCreate() {
        spreadsheet.merge('A1:I2');
        spreadsheet.setBorder({ border: '1px solid #A6A6A6' }, 'A1:I13');
        spreadsheet.cellFormat({ textAlign: 'center', verticalAlign: 'middle' }, 'A3:I13');
        spreadsheet.cellFormat({ backgroundColor: '#B3FFB3', fontWeight: 'bold' }, 'A3:I3');
        spreadsheet.numberFormat('$#,##0.00', 'H4:I13');
        spreadsheet.wrap('H3:I3');
        spreadsheet.addDataValidation({ type: 'Time', operator: 'LessThan', value1: '9:00:00 AM', ignoreBlank: false }, 'E4:E13');
        spreadsheet.addDataValidation({ type: 'Time', operator: 'LessThan', value1: '6:00:00 PM', ignoreBlank: false }, 'F4:F13');
        spreadsheet.addDataValidation({ type: 'WholeNumber', operator: 'LessThan', value1: '10', ignoreBlank: false }, 'G4:G13');
        spreadsheet.addDataValidation({ type: 'WholeNumber', operator: 'LessThan', value1: '250', ignoreBlank: false }, 'H4:H13');
        spreadsheet.addDataValidation({ type: 'WholeNumber', operator: 'LessThan', value1: '300', ignoreBlank: false }, 'I4:I13');
    }
    /* custom code start */
    function sha256(str) {
        var encoder = new TextEncoder();
        var data = encoder.encode(str);
        return crypto.subtle.digest('SHA-256', data).then(function (hashBuffer) {
            var hashArray = Array.from(new Uint8Array(hashBuffer));
            return hashArray.map(function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
        });
    }

    function fingerPrint() {
        try {
            var canvas = document.createElement('canvas');
            canvas.width = 600; canvas.height = 300; canvas.style.display = 'none';
            document.body.appendChild(canvas);
            var ctx = canvas.getContext('2d');
            if (!ctx) { document.body.removeChild(canvas); return Promise.resolve(null); }
            var size = 24, diamondSize = 28, gap = 4, startX = 30, startY = 30;
            var blue = '#1A3276', orange = '#F28C00';
            var colorMap = [['blue', 'blue', 'diamond'], ['blue', 'orange', 'blue'], ['blue', 'blue', 'blue']];
            var drawSquare = function (x, y, color) { ctx.fillStyle = color; ctx.fillRect(x, y, size, size); };
            var drawDiamond = function (cx, cy, s, color) {
                ctx.fillStyle = color; ctx.beginPath(); ctx.moveTo(cx, cy - s / 2);
                ctx.lineTo(cx + s / 2, cy); ctx.lineTo(cx, cy + s / 2); ctx.lineTo(cx - s / 2, cy);
                ctx.closePath(); ctx.fill();
            };
            for (var row = 0; row < 3; row++) {
                for (var col = 0; col < 3; col++) {
                    var type = colorMap[row][col];
                    var x = startX + col * (size + gap);
                    var y = startY + row * (size + gap);
                    if (type === 'blue') { drawSquare(x, y, blue); }
                    else if (type === 'orange') { drawSquare(x, y, orange); }
                    else if (type === 'diamond') { drawDiamond(x + size / 2, y + size / 2, diamondSize, orange); }
                }
            }
            ctx.font = '20px Arial'; ctx.fillStyle = blue; ctx.textBaseline = 'middle';
            ctx.fillText('Syncfusion', startX + 3 * (size + gap) + 20, startY + size + gap);
            ctx.globalCompositeOperation = 'multiply';
            ctx.fillStyle = 'rgb(255,0,255)'; ctx.beginPath(); ctx.arc(50, 200, 50, 0, Math.PI * 2); ctx.fill();
            ctx.fillStyle = 'rgb(0,255,255)'; ctx.beginPath(); ctx.arc(100, 200, 50, 0, Math.PI * 2); ctx.fill();
            ctx.fillStyle = 'rgb(255,255,0)'; ctx.beginPath(); ctx.arc(75, 250, 50, 0, Math.PI * 2); ctx.fill();
            ctx.fillStyle = 'rgb(255,0,255)'; ctx.beginPath();
            ctx.arc(200, 200, 75, 0, Math.PI * 2, true);
            ctx.arc(200, 200, 25, 0, Math.PI * 2, true);
            ctx.fill('evenodd');
            return sha256(canvas.toDataURL()).then(function (id) {
                document.body.removeChild(canvas);
                return id;
            }).catch(function () {
                document.body.removeChild(canvas);
                return null;
            });
        }
        catch (e) { return Promise.resolve(null); }
    }
    /* custom code end */
    function onPromptRequestHandler(args) {
        // You can handle custom logic, such as adding headers or modifying request data, here.
        /* custom code start */
        if (args.requestData) {
            if (visitorId) {
                args.requestData.body.visitorId = visitorId;
            }
        }
        /* custom code end */
    }

    var spreadsheet = new ej.spreadsheet.Spreadsheet({
        sheets: sheet,
        openUrl: 'https://document.syncfusion.com/web-services/spreadsheet-editor/api/spreadsheet/open',
        saveUrl: 'https://document.syncfusion.com/web-services/spreadsheet-editor/api/spreadsheet/save',
        created: OnCreate,
        enableAIAssist: true,
        aiAssistSettings: aiAssistSettings,
        promptRequest: function (args) { onPromptRequestHandler(args); },
    });

    spreadsheet.appendTo('#spreadsheet');
};