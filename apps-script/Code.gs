function doGet() {
    return HtmlService
        .createTemplateFromFile('index')
        .evaluate()
        .setTitle('180 天泰文學習')
        .addMetaTag(
            'viewport',
            'width=device-width, initial-scale=1'
        );
}

function include_(filename) {
    return HtmlService
        .createHtmlOutputFromFile(filename)
        .getContent();
}
