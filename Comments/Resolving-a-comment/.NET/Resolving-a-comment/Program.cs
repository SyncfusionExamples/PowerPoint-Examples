using Syncfusion.Presentation;

//Open a PowerPoint Presentation that has modern comments
IPresentation pptxDoc = Presentation.Open(Path.GetFullPath(@"input/Template.pptx"));
//Get the first slide from the Presentation
ISlide slide = pptxDoc.Slides[0];
//Mark the first comment as resolved
slide.Comments[0].ModernCommentStatus = ModernCommentStatus.Resolved;
//Save the PowerPoint Presentation
pptxDoc.Save(Path.GetFullPath(@"output/ResolveComment.pptx"));
//Close the Presentation
pptxDoc.Close();
