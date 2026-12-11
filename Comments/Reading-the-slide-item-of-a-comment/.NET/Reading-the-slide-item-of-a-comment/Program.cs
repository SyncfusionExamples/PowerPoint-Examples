using Syncfusion.Presentation;

//Open a PowerPoint Presentation that has modern comments
IPresentation pptxDoc = Presentation.Open(Path.GetFullPath(@"input/Template.pptx"));
//Get the first slide from the Presentation
ISlide slide = pptxDoc.Slides[0];
//Get the slide item that the first comment is attached to
ISlideItem item = slide.Comments[0].SlideItem;
//Save the PowerPoint Presentation
pptxDoc.Save(Path.GetFullPath(@"output/ReadSlideItem.pptx"));
//Close the Presentation
pptxDoc.Close();
