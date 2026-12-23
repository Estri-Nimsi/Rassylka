const http = require('http');
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const EXCEL_PATH = path.join(__dirname, 'MasRas.xlsm');
const PS_HELPER  = path.join(__dirname, 'excel_helper.ps1');
const TEMP_JSON  = path.join(__dirname, 'temp_data.json');
const DEBUG_PORT = 9222;

function readExcelData() {
    if (!fs.existsSync(EXCEL_PATH)) throw new Error('Файл MasRas.xlsm не найден!');
    execFileSync('powershell.exe', [
        '-NoProfile', '-ExecutionPolicy', 'Bypass',
        '-File', PS_HELPER,
        '-Mode', 'read',
        '-ExcelPath', EXCEL_PATH,
        '-JsonPath', TEMP_JSON
    ]);
    const raw = fs.readFileSync(TEMP_JSON, 'utf8').replace(/^\uFEFF/, '');
    fs.unlinkSync(TEMP_JSON);
    return JSON.parse(raw);
}

function writeStatusesToExcel(results) {
    if (!results.length) return;
    fs.writeFileSync(TEMP_JSON, JSON.stringify(results), 'utf8');
    execFileSync('powershell.exe', [
        '-NoProfile', '-ExecutionPolicy', 'Bypass',
        '-File', PS_HELPER,
        '-Mode', 'write',
        '-ExcelPath', EXCEL_PATH,
        '-JsonPath', TEMP_JSON
    ]);
    if (fs.existsSync(TEMP_JSON)) fs.unlinkSync(TEMP_JSON);
}

function loadFileBase64(filePath) {
    if (!filePath || !fs.existsSync(filePath)) return null;
    const ext = path.extname(filePath).toLowerCase().replace('.', '') || 'png';
    const mime = ext === 'jpg' ? 'image/jpeg' : (ext === 'png' ? 'image/png' : 'application/octet-stream');
    return {
        name: path.basename(filePath),
        mime: mime,
        b64: fs.readFileSync(filePath).toString('base64')
    };
}
function getBrowserTabWsUrl() {
    return new Promise((resolve, reject) => {
        http.get(`http://127.0.0.1:${DEBUG_PORT}/json`, (res) => {
            let body = '';
            res.on('data', chunk => body += chunk);
            res.on('end', () => {
                const tabs = JSON.parse(body);
                const mailTab = tabs.find(t => t.type === 'page' && t.url.includes('mail.mpgu.su'));
                if (!mailTab) return reject(new Error('Вкладка с mail.mpgu.su не найдена!'));
                resolve(mailTab.webSocketDebuggerUrl);
            });
        }).on('error', () => reject(new Error('Браузер с портом 9222 не запущен.')));
    });
}

class BrowserController {
    constructor(wsUrl) {
        this.ws = new WebSocket(wsUrl);
        this.msgId = 0;
        this.pending = new Map();
    }

    connect() {
        return new Promise((resolve, reject) => {
            this.ws.onopen = () => resolve();
            this.ws.onerror = reject;
            this.ws.onmessage = (event) => {
                const msg = JSON.parse(event.data);
                if (msg.id && this.pending.has(msg.id)) {
                    const { resolve, reject } = this.pending.get(msg.id);
                    this.pending.delete(msg.id);
                    if (msg.error) reject(new Error(msg.error.message));
                    else resolve(msg.result);
                }
            };
        });
    }

    send(method, params = {}) {
        return new Promise((resolve, reject) => {
            const id = ++this.msgId;
            this.pending.set(id, { resolve, reject });
            this.ws.send(JSON.stringify({ id, method, params }));
        });
    }

    async evalJs(expression) {
        const res = await this.send('Runtime.evaluate', {
            expression,
            awaitPromise: true,
            returnByValue: true
        });
        if (res.exceptionDetails) {
            throw new Error(res.exceptionDetails.text || 'Ошибка в браузере');
        }
        return res.result.value;
    }

    close() {
        this.ws.close();
    }
}

const delay = (ms) => new Promise(r => setTimeout(r, ms));
async function main() {
    console.log('Читаем MasRas.xlsm...');
    const data = readExcelData();

    if (!data.subject || !data.body || !data.fromAddress) {
        console.error('Ошибка: заполните ячейки C1 (тема), C2 (текст) и C6 (отправитель)!');
        return;
    }

    const topImg = loadFileBase64(data.topBanner);
    const botImg = loadFileBase64(data.botBanner);
    const attachmentsList = [];
    if (data.attachments) {
        for (const raw of data.attachments.split(';')) {
            const fileObj = loadFileBase64(raw.trim().replace(/^"|"$/g, ''));
            if (fileObj) attachmentsList.push(fileObj);
        }
    }

    console.log('Подключаемся к сессии mail.mpgu.su...');
    const wsUrl = await getBrowserTabWsUrl();
    const browser = new BrowserController(wsUrl);
    await browser.connect();
    await browser.send('Runtime.enable');

    const canary = await browser.evalJs(`
        (() => {
            const match = document.cookie.match(/X-OWA-CANARY=([^;]+)/);
            return match ? match[1] : null;
        })()
    `);

    if (!canary) {
        throw new Error('Не найден токен X-OWA-CANARY. Убедитесь, что вы вошли в почту.');
    }

    // 1. Подпись для общих ящиков (abitur@mpgu.su и priem@mpgu.su)
    const priemSignatureHtml = `
        <br><div style="font-size:12pt;color:#0070C0;font-family:'Times New Roman',Times,serif;font-weight:bold;font-style:italic;">
            <div>С Уважением!</div>
            <div>Отдел по обеспечению деятельности</div>
            <div>Приемной комиссии МПГУ</div>
            <div>Контактные номера телефонов:</div>
<div><a style="color:#0070C0;text-decoration:none;cursor:text;">+7 (499) 702 41 41</a></div>
<div><a style="color:#0070C0;text-decoration:none;cursor:text;">+7 (495) 438 18 47</a></div>
        </div>
    `;

    // 2. Личная подпись для li.nizamutdinova@mpgu.su
    const personalSignatureHtml = `
        <br><div style="font-size:12pt;color:#0070C0;font-family:'Times New Roman',Times,serif;font-weight:bold;font-style:italic;">
            <div>С Уважением!</div>
            <div>Любовь Игоревна Низамутдинова,</div>
            <div>ведущий специалист по учебно-методической работе</div>
            <div>Управления по организации приёма поступающих МПГУ</div>
            <div>Контактные номера телефонов:</div>
<div><a style="color:#0070C0;text-decoration:none;cursor:text;">+7 (499) 702 41 41</a></div>
<div><a style="color:#0070C0;text-decoration:none;cursor:text;">+7 (495) 438 18 47</a></div>
<div><a style="color:#0070C0;text-decoration:none;cursor:text;">+7 (499) 400-02-48 (доб. 1631)</a></div>
        </div>
    `;

    // Автоматически выбираем нужную подпись в зависимости от адреса в C6
    const isPersonalBox = data.fromAddress.toLowerCase() === 'li.nizamutdinova@mpgu.su';
    const signatureHtml = isPersonalBox ? personalSignatureHtml : priemSignatureHtml;

    const callOwaApi = async (action, payload) => {
        return await browser.evalJs(`
            (async () => {
                const res = await fetch('/owa/service.svc?action=${action}&ID=-118&AC=1', {
                    method: 'POST',
                    headers: {
                        'accept': '*/*',
                        'action': '${action}',
                        'content-type': 'application/json; charset=UTF-8',
                        'x-owa-canary': '${canary}',
                        'x-requested-with': 'XMLHttpRequest'
                    },
                    body: JSON.stringify(${JSON.stringify(payload)})
                });
                const text = await res.text();
                try { return JSON.parse(text); } catch { return { rawError: text.slice(0, 200) }; }
            })()
        `);
    };

    console.log(`Запускаем быструю рассылку (${data.recipients.length} писем)...`);
    const results = [];
    const startTime = Date.now();

    for (let i = 0; i < data.recipients.length; i++) {
        const person = data.recipients[i];
        const greeting = person.name ? `Здравствуйте, ${person.name}!` : 'Добрый день!';
        const formattedBody = data.body.replace(/\r?\n/g, '<br>');

        let htmlBody = '<html><head><meta http-equiv="Content-Type" content="text/html; charset=UTF-8"></head><body dir="ltr">';
        if (topImg) htmlBody += `<div style="margin-bottom:15px;"><img src="cid:topBanner" style="max-width:600px;height:auto;"></div>`;
        htmlBody += `<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5;">${greeting}<br><br>${formattedBody}</div>`;
        if (botImg) htmlBody += `<div style="margin-top:15px;"><img src="cid:botBanner" style="max-width:600px;height:auto;"></div>`;
        htmlBody += signatureHtml + '</body></html>';

        const isSharedBox = data.fromAddress.toLowerCase() !== 'li.nizamutdinova@mpgu.su';
        const fromObj = isSharedBox
            ? { Mailbox: { Name: 'Приёмная комиссия МПГУ', EmailAddress: data.fromAddress, RoutingType: 'SMTP', MailboxType: 'Mailbox' } }
            : null;

        try {
            // 1. Создаём черновик письма (SaveOnly)
            const createPayload = {
                __type: 'CreateItemJsonRequest:#Exchange',
                Header: {
                    __type: 'JsonRequestHeaders:#Exchange',
                    RequestServerVersion: 'V2015_10_15',
                    TimeZoneContext: {
                        __type: 'TimeZoneContext:#Exchange',
                        TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: 'Russian Standard Time' }
                    }
                },
                Body: {
                    __type: 'CreateItemRequest:#Exchange',
                    Items: [{
                        __type: 'Message:#Exchange',
                        Subject: data.subject,
                        Body: { __type: 'BodyContentType:#Exchange', BodyType: 'HTML', Value: htmlBody },
                        DocLinks: [],
                        Importance: 'Normal',
                        From: fromObj,
                        ToRecipients: [{
                            Name: person.name || person.email,
                            EmailAddress: person.email,
                            RoutingType: 'SMTP',
                            MailboxType: 'Mailbox',
                            RelevanceScore: -1,
                            SipUri: ' '
                        }],
                        CcRecipients: [],
                        BccRecipients: [],
                        Sensitivity: 'Normal',
                        IsDeliveryReceiptRequested: false,
                        IsReadReceiptRequested: false
                    }],
                    ClientSupportsIrm: true,
                    OutboundCharset: 'AutoDetect',
                    PromoteEmojiContentToInlineAttachmentsCount: 0,
                    UnpromotedInlineImageCount: 0,
                    MessageDisposition: 'SaveOnly',
                    ComposeOperation: 'newMail'
                }
            };

            const createRes = await callOwaApi('CreateItem', createPayload);
            const createdItem = createRes?.Body?.ResponseMessages?.Items?.[0]?.Items?.[0];
            if (!createdItem || !createdItem.ItemId) {
                const errMsg = createRes?.Body?.ResponseMessages?.Items?.[0]?.MessageText || createRes?.rawError || 'Не удалось создать черновик';
                throw new Error(errMsg);
            }

            let currentItemId = {
                __type: 'ItemId:#Exchange',
                Id: createdItem.ItemId.Id,
                ChangeKey: createdItem.ItemId.ChangeKey
            };

            // 2. Прикрепляем баннеры и вложения через CreateAttachmentFromLocalFile
            const allFiles = [];
            if (topImg) allFiles.push({ ...topImg, cid: 'topBanner', inline: true });
            if (botImg) allFiles.push({ ...botImg, cid: 'botBanner', inline: true });
            for (const att of attachmentsList) allFiles.push({ ...att, cid: null, inline: false });

            for (const f of allFiles) {
                const rawBytesSize = Math.floor((f.b64.length * 3) / 4);
                const attItem = {
                    __type: 'FileAttachment:#Exchange',
                    Content: f.b64,
                    IsContactPhoto: false,
                    ContentType: f.mime,
                    IsInline: f.inline,
                    Name: f.name,
                    Size: rawBytesSize
                };
                if (f.cid) attItem.ContentId = f.cid;

                const attPayload = {
                    __type: 'CreateAttachmentJsonRequest:#Exchange',
                    Header: {
                        __type: 'JsonRequestHeaders:#Exchange',
                        RequestServerVersion: 'Exchange2013',
                        TimeZoneContext: {
                            __type: 'TimeZoneContext:#Exchange',
                            TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: 'Russian Standard Time' }
                        }
                    },
                    Body: {
                        __type: 'CreateAttachmentRequest:#Exchange',
                        ParentItemId: currentItemId,
                        Attachments: [attItem],
                        RequireImageType: false,
                        IncludeContentIdInResponse: Boolean(f.cid),
                        ClientSupportsIrm: true,
                        CancellationId: String(Date.now())
                    }
                };

                const attRes = await callOwaApi('CreateAttachmentFromLocalFile', attPayload);
                const attMsg = attRes?.Body?.ResponseMessages?.Items?.[0];
                if (!attMsg || attMsg.ResponseClass !== 'Success') {
                    throw new Error(attMsg?.MessageText || `Ошибка прикрепления файла ${f.name}`);
                }
                if (attMsg.Attachments?.[0]?.AttachmentId?.RootItemChangeKey) {
                    currentItemId.ChangeKey = attMsg.Attachments[0].AttachmentId.RootItemChangeKey;
                }
            }

            // 3. Отправляем готовое письмо (SendItem)
            const sendPayload = {
                __type: 'SendItemJsonRequest:#Exchange',
                Header: {
                    __type: 'JsonRequestHeaders:#Exchange',
                    RequestServerVersion: 'V2015_10_15',
                    TimeZoneContext: {
                        __type: 'TimeZoneContext:#Exchange',
                        TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: 'Russian Standard Time' }
                    }
                },
                Body: {
                    __type: 'SendItemRequest:#Exchange',
                    ItemIds: [currentItemId],
                    SaveItemToFolder: true
                }
            };

            const sendRes = await callOwaApi('SendItem', sendPayload);
            const sendMsg = sendRes?.Body?.ResponseMessages?.Items?.[0];
            if (sendMsg && sendMsg.ResponseClass === 'Success') {
                console.log(`\x1b[32m[${i + 1}/${data.recipients.length}] Отправлено: ${person.email}\x1b[0m`);
                results.push({ row: person.row, status: 'Успешно' });
            } else {
                throw new Error(sendMsg?.MessageText || 'Ошибка при отправке черновика');
            }
        } catch (err) {
            console.error(`\x1b[31m[${i + 1}/${data.recipients.length}] Ошибка для ${person.email}: ${err.message}\x1b[0m`);
            results.push({ row: person.row, status: `Ошибка: ${err.message}` });
        }

        await delay(2000);
    }

    browser.close();
    const sec = ((Date.now() - startTime) / 1000).toFixed(1);
    console.log(`Рассылка завершена за ${sec} сек. Сохраняем статусы в Excel...`);

    try {
        writeStatusesToExcel(results);
        console.log('\x1b[32mСтатусы успешно записаны в столбец D файла MasRas.xlsm!\x1b[0m');
    } catch (err) {
        console.error('\x1b[31mОшибка записи в Excel (убедитесь, что файл закрыт):\x1b[0m', err.message);
    }
}

main().catch(err => console.error('Критическая ошибка:', err.message));
