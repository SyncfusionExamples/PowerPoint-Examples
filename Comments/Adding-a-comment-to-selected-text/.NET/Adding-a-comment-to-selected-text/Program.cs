using Syncfusion.Presentation;

//Create a PowerPoint Presentation
IPresentation pptxDoc = Presentation.Create();
//Add a slide to the Presentation
ISlide slide = pptxDoc.Slides.Add(SlideLayoutType.Blank);
//Add a text box to the slide
IShape shape = slide.Shapes.AddTextBox(100, 100, 300, 50);
shape.TextBody.AddParagraph("Hello Syncfusion customers");
//Add a comment to the shape
IComment comment = slide.Comments.Add(100, 100, "Author1", "A1", "Check this word.", DateTime.Now, shape);
//Select the characters "Syncfusion" (start 6, length 10)
comment.TextSelectionStart = 6;
comment.TextSelectionLength = 10;
//Save the PowerPoint Presentation
pptxDoc.Save(Path.GetFullPath(@"output/TextSelectionComment.pptx"));
//Close the Presentation
pptxDoc.Close();
