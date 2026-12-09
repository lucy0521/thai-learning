function getDatabase_() {
    const id = PropertiesService
        .getScriptProperties()
        .getProperty('SPREADSHEET_ID');

    if (!id) {
        throw new Error('尚未設定 SPREADSHEET_ID');
    }

    return SpreadsheetApp.openById(id);
}


function getSheet_() {
    const sheet = getDatabase_()
        .getSheetByName('learning_state');

    if (!sheet) {
        throw new Error('請先執行 initializeDatabase');
    }

    return sheet;
}


function initializeDatabase() {
    const db = getDatabase_();

    let sheet = db.getSheetByName('learning_state');

    if (!sheet) {
        sheet = db.insertSheet('learning_state');

        sheet.appendRow([
            'version',
            'updated_at',
            'chunk_count',
            'data_1'
        ]);

        sheet.setFrozenRows(1);
    }

    console.log('Database initialized successfully');
}
