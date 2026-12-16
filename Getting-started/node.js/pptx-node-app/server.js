// To remove the trial watermark, register your Syncfusion license key before using the API:
// require('@syncfusion/ej2-base').registerLicense(process.env.SYNCFUSION_LICENSE_KEY);

const express = require('express');
const { Presentation, SlideLayoutType, HorizontalAlignmentType } = require('@syncfusion/ej2-pptx');

const app = express();
const PORT = 3000;
// Serve frontend files from the public directory
app.use(express.static('public'));

// PowerPoint generation API
app.get('/generate-powerpoint', async (req, res) => {
  try {
    // Creates a Presentation instance
    const pptxDoc = Presentation.create();
    // Adds a slide to the PowerPoint presentation
    const slide = pptxDoc.slides.add({
      layout: SlideLayoutType.Blank
    });
    // Adds a textbox for the title
    const titleShape = slide.shapes.addTextBox({
      bounds: { x: 55, y: 25, width: 850, height: 72 }
    });
    // Adds a paragraph to the textbox
    const paragraph = titleShape.textBody.addParagraph();
    paragraph.horizontalAlignment = HorizontalAlignmentType.Center;
    // Adds text to the paragraph
    const textPart = paragraph.addTextPart('Hello World!!!');
    textPart.font.fontName = 'Calibri';
    textPart.font.bold = true;
    textPart.font.fontSize = 36;
    // In Node.js, save() returns the presentation bytes
    const pptxBytes = await pptxDoc.save();
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    res.setHeader('Content-Disposition', 'attachment; filename=Output.pptx');
    res.send(Buffer.from(pptxBytes));
  } catch (error) {
    console.error(error);
    res.status(500).send('Failed to generate the presentation.');
  }
});

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
