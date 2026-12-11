using Syncfusion.Presentation;

//Open a PowerPoint Presentation
IPresentation pptxDoc = Presentation.Open(Path.GetFullPath(@"input/Template.pptx"));
//Get the first slide from the Presentation
ISlide slide = pptxDoc.Slides[0];
//Remove all comments and replies from the slide
slide.Comments.Clear();
//Save the PowerPoint Presentation
pptxDoc.Save(Path.GetFullPath(@"output/ClearComments.pptx"));
//Close the Presentation
pptxDoc.Close();
