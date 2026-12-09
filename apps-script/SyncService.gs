/**
 * 取得最新一筆雲端學習紀錄
 */
function getLearningState() {
    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
        return {
            version: 0,
            updatedAt: null,
            data: null
        };
    }

    const meta = sheet
        .getRange(lastRow, 1, 1, 3)
        .getValues()[0];

    const version = Number(meta[0]);
    const updatedAt = meta[1];
    const chunkCount = Number(meta[2]);

    const chunks = sheet
        .getRange(lastRow, 4, 1, chunkCount)
        .getValues()[0];

    return {
        version: version,
        updatedAt: new Date(updatedAt).toISOString(),
        data: JSON.parse(chunks.join(''))
    };
}


/**
 * 驗證學習資料
 */
function validateState_(data) {
    if (
        !data ||
        !Array.isArray(data.done) ||
        !Array.isArray(data.saved) ||
        !data.notes ||
        typeof data.notes !== 'object' ||
        Array.isArray(data.notes)
    ) {
        throw new Error('學習資料格式不正確');
    }

    if (data.done.some(
        day => !Number.isInteger(day) ||
               day < 1 || day > 180
    )) {
        throw new Error('課程天數不正確');
    }
}


/**
 * 儲存完整學習紀錄
 */
function saveLearningState(data, expectedVersion) {
    validateState_(data);

    const lock = LockService.getScriptLock();

    lock.waitLock(10000);

    try {
        const latest = getLearningState();

        // 防止舊版本覆蓋新版本
        if (latest.version !== expectedVersion) {
            return {
                success: false,
                conflict: true,
                version: latest.version,
                message: '雲端已有更新的學習紀錄'
            };
        }

        const json = JSON.stringify(data);

        if (json.length > 2000000) {
            throw new Error('學習資料超過目前容量限制');
        }

        // 每個儲存格最多保存約 40,000 字元
        const chunks = [];

        for (let i = 0; i < json.length; i += 40000) {
            chunks.push(json.slice(i, i + 40000));
        }

        const version = latest.version + 1;
        const now = new Date();
        const sheet = getSheet_();

        const requiredColumns = 3 + chunks.length;

        if (sheet.getMaxColumns() < requiredColumns) {
            sheet.insertColumnsAfter(
                sheet.getMaxColumns(),
                requiredColumns - sheet.getMaxColumns()
            );
        }

        const row = sheet.getLastRow() + 1;

        const values = [
            version,
            now,
            chunks.length,
            ...chunks.map(chunk => "'" + chunk)
        ];

        sheet.getRange(
            row, 1, 1, values.length
        ).setValues([values]);

        SpreadsheetApp.flush();

        return {
            success: true,
            conflict: false,
            version: version,
            updatedAt: now.toISOString()
        };

    } finally {
        lock.releaseLock();
    }
}

function testSync_() {
    const latest = getLearningState();

    if (latest.version !== 0) {
        throw new Error('已有正式資料，停止初始化測試');
    }

    const result = saveLearningState(
        {
            done: [],
            saved: [],
            notes: {},
            typing: {
                history: [],
                errors: {}
            }
        },
        latest.version
    );

    console.log(result);
    console.log(getLearningState());
}
