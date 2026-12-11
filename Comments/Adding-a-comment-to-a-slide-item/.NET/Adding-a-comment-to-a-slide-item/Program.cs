using Syncfusion.Presentation;

//Create a PowerPoint Presentation
IPresentation pptxDoc = Presentation.Create();

//Add a slide to the Presentation
ISlide slide = pptxDoc.Slides.Add(SlideLayoutType.Blank);

//Add a text box to the slide
IShape shape = slide.Shapes.AddTextBox(100, 100, 300, 50);
shape.TextBody.AddParagraph("Review this heading");

//Add a comment to the shape
IComment comment = slide.Comments.Add(
    100,
    100,
    "Author1",
    "A1",
    "Please reword this heading.",
    DateTime.Now,
    shape);

//Get the slide item that the comment is attached to
ISlideItem item = comment.SlideItem;

//Save the PowerPoint Presentation
pptxDoc.Save(Path.GetFullPath(@"output/Comment.pptx"));

//Close the Presentation
pptxDoc.Close();
