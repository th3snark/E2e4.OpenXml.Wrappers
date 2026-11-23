using System;
using System.Collections.Generic;

using DocumentFormat.OpenXml.Wordprocessing;

namespace OpenXml.Wrappers.Word;

public partial class RangeWrapper
{
    /// <summary>
    /// The fields in the range.
    /// </summary>
    public FieldWrapperCollection Fields
    {
        get { return new FieldWrapperCollection(this); }
    }

    //Inserts the runs of a field at the end of the range. In a span of characters they have the formatting of the text before them.
    internal void InsertFieldRuns(Func<Paragraph, List<Run>> build)
    {
        if (_isSpan)
        {
            GetScoped(false, out StoryMap map, out int start, out int end);
            RunProperties formatting = FindFormatting(map, end, end);
            InsertRuns(build, true, formatting);
            return;
        }
        InsertRuns(build, true, null);
    }

    //Puts the runs of a field in place of the range, as Fields.Add does in Word (measured): the text of the range, paragraph marks too, goes,
    //and the field comes where it started, in the formatting of the first character it replaced. A collapsed range gets the field at its end.
    internal void ReplaceWithFieldRuns(Func<Paragraph, List<Run>> build)
    {
        if (Start == End)
        {
            InsertFieldRuns(build);
            return;
        }
        RangeWrapper span = this;
        if (!_isSpan)
        {
            StoryMap story = StoryMap.Build(StoryMap.FindRoot(AnchorElement));
            span = FromMap(story, Start, End);
        }
        span.GetScoped(false, out StoryMap map, out int start, out int end);
        RunProperties formatting = FindFormatting(map, start, end)?.CloneNode(true) as RunProperties;
        span.Delete();
        span.Collapse(CollapseDirection.Start);
        span.InsertRuns(build, true, formatting);
    }
}
