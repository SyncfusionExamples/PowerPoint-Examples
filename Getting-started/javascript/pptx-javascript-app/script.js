// To remove the trial watermark, register your license key before using the API:
// ej.base.registerLicense('YOUR_LICENSE_KEY');

document.getElementById('createPptx').addEventListener('click', async function () {
    try {
        // Creates a Presentation instance
        const pptxDoc = ej.pptx.Presentation.create();
        // Adds a slide to the presentation
        const slide = pptxDoc.slides.add({
            layout: ej.pptx.SlideLayoutType.Blank
        });
        // Adds a textbox for the title
        const titleShape = slide.shapes.addTextBox({
            bounds: { x: 55, y: 25, width: 850, height: 72 }
        });
        // Adds a paragraph to the textbox
        const paragraph = titleShape.textBody.addParagraph();
        paragraph.horizontalAlignment = ej.pptx.HorizontalAlignmentType.Center;
        // Adds text to the paragraph
        const textPart = paragraph.addTextPart('Hello World!!!');
        textPart.font.fontName = 'Calibri';
        textPart.font.bold = true;
        textPart.font.fontSize = 36;
        // Saves and downloads the presentation (client-side)
        await pptxDoc.save('Output.pptx');
    } catch (error) {
        console.error(error);
    }
});
