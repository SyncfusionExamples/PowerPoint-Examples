import { Presentation, SlideLayoutType, HorizontalAlignmentType } from '@syncfusion/ej2-pptx';

// To remove the trial watermark, register your license key before using the API:
// import { registerLicense } from '@syncfusion/ej2-base';
// registerLicense('YOUR_LICENSE_KEY');

function App() {
  const createPresentation = async (): Promise<void> => {
    try {
      // Creates a Presentation instance
      const pptxDoc = Presentation.create();
      // Adds a slide to the presentation
      const slide = pptxDoc.slides.add({
        layout: SlideLayoutType.Blank
      });
      // Adds a textbox for the title
      const titleShape = slide.shapes.addTextBox({
        bounds: { x: 55, y: 25, width: 850, height: 72 }
      });
      if (!titleShape.textBody) {
        throw new Error('The text box has no text body.');
      }
      // Adds a paragraph to the textbox
      const paragraph = titleShape.textBody.addParagraph();
      paragraph.horizontalAlignment = HorizontalAlignmentType.Center;
      // Adds text to the paragraph
      const textPart = paragraph.addTextPart('Hello World!!!');
      textPart.font.fontName = 'Calibri';
      textPart.font.bold = true;
      textPart.font.fontSize = 36;
      // Saves the presentation and downloads it in the browser
      await pptxDoc.save('Output.pptx');
    } catch (error) {
      console.error(error);
    }
  };

  return (
    <div>
      <h1>Create PowerPoint document</h1>
      <button onClick={createPresentation}>Create PowerPoint document</button>
    </div>
  );
}

export default App;
