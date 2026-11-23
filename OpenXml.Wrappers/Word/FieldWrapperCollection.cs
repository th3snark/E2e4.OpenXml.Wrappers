using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OpenXml.Wrappers.Word;

/// <summary>
/// The fields in a range, as <c>Fields</c> in Word. Fields nested in the result of another field are included, in document order.
/// </summary>
public class FieldWrapperCollection : IEnumerable<FieldWrapper>
{
    private readonly RangeWrapper _range;

    public FieldWrapperCollection(RangeWrapper range)
    {
        Guard.ThrowIfNull(range);
        _range = range;
    }

    /// <summary>
    /// The range the collection was taken from.
    /// </summary>
    public RangeWrapper Parent
    {
        get { return _range; }
    }

    public FieldWrapper this[int index]
    {
        get
        {
            IList<FieldWrapper> fields = GetElementList();
            if (index < 0 || index >= fields.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(index), string.Format(CultureInfo.InvariantCulture, "The requested member of the collection '{0}' does not exist.", index));
            }
            return fields[index];
        }
    }

    public int Count
    {
        get { return GetElementList().Count; }
    }

    private IList<FieldWrapper> GetElementList()
    {
        if (_range.IsSpan)
        {
            return GetSpanElementList();
        }

        List<OpenXmlElement> starts = new List<OpenXmlElement>();
        starts.AddRange(_range.StartElement.GetElements<Run>(_range.EndElement)
            .SelectMany(r => r.Elements<FieldChar>())
            .Where(f => f.FieldCharType != null && f.FieldCharType.HasValue && f.FieldCharType.Value == FieldCharValues.Begin));
        starts.AddRange(_range.StartElement.GetElements<SimpleField>(_range.EndElement));

        //Complex fields and simple fields are found separately, so put them back in document order.
        starts.Sort((a, b) => ReferenceEquals(a, b) ? 0 : a.IsBefore(b) ? -1 : 1);
        return starts.Select(e => e is SimpleField ? new FieldWrapper((SimpleField)e) : new FieldWrapper((FieldChar)e)).ToList();
    }

    //The fields of a span of characters. As in Word, a field is in the span when the span covers its begin or its end: a span that is only
    //within its code or its result, or a collapsed span, has none.
    private List<FieldWrapper> GetSpanElementList()
    {
        OpenXmlElement root = StoryMap.FindRoot(_range.AnchorElement);
        StoryMap map = StoryMap.Build(root);
        _range.GetStoryPositions(out int rangeStart, out int rangeEnd);

        List<FieldWrapper> fields = new List<FieldWrapper>();
        HashSet<OpenXmlElement> added = new HashSet<OpenXmlElement>();
        Stack<FieldChar> open = new Stack<FieldChar>();
        foreach (Atom atom in map.Atoms)
        {
            OpenXmlElement field = null;
            int mark = -1;
            if (atom.Kind == AtomKind.FieldMark && atom.Element is FieldChar fieldChar)
            {
                FieldCharValues type = fieldChar.FieldCharType?.Value ?? FieldCharValues.Begin;
                if (type == FieldCharValues.Begin)
                {
                    open.Push(fieldChar);
                    field = fieldChar;
                    mark = atom.Start;
                }
                else if (type == FieldCharValues.End && open.Count > 0)
                {
                    field = open.Pop();
                    mark = atom.Start;
                }
            }
            else if (atom.Kind == AtomKind.FieldCode && atom.Element is SimpleField simpleField)
            {
                field = simpleField;
                mark = atom.Start;
                //A field with no result has its end in the same piece as its begin.
                if (simpleField.LastChild == null && rangeStart <= atom.End - 1 && atom.End - 1 < rangeEnd)
                {
                    mark = atom.End - 1;
                }
            }
            else if (atom.Kind == AtomKind.FieldMark && atom.Element.Parent is SimpleField endOfSimple)
            {
                field = endOfSimple;
                mark = atom.Start;
            }

            if (field != null && rangeStart <= mark && mark < rangeEnd && added.Add(field))
            {
                fields.Add(field is SimpleField simple ? new FieldWrapper(simple) : new FieldWrapper((FieldChar)field));
            }
        }

        //A field found by its end comes after the fields that begin within it, so put them back in the order of their begins.
        fields.Sort((a, b) => ReferenceEquals(a.Key, b.Key) ? 0 : a.Key.IsBefore(b.Key) ? -1 : 1);
        return fields;
    }

    /// <summary>
    /// Adds a field of a known type in place of the range (a collapsed range gets it where it is), as <c>Fields.Add</c> in Word, and returns it. It is marked so that Word updates
    /// it when the document is opened.
    /// </summary>
    /// <param name="range">Where to add the field: its text, paragraph marks too, is replaced by the field, which takes the formatting of its first character, as in Word; a collapsed range follows the rules of <see cref="RangeWrapper.InsertAfter"/>.</param>
    /// <param name="type">The type of field.</param>
    /// <param name="text">The rest of the field code (the arguments and switches), or null.</param>
    /// <param name="preserveFormatting">True (as in Word) to add <c>* MERGEFORMAT</c> so that formatting given to the result is kept when the field is updated.</param>
    public FieldWrapper Add(RangeWrapper range, FieldType type = FieldType.Empty, string text = null, bool preserveFormatting = true)
    {
        //As Word spaces it: a typed field has its name, a space, the text and a space, so two spaces when there is no text.
        string code = type == FieldType.Empty
            ? " " + (text ?? string.Empty).Trim() + " "
            : " " + FieldCodes.ToName(type) + " " + (text ?? string.Empty).Trim() + " ";
        if (preserveFormatting && !string.IsNullOrWhiteSpace(code) && !code.Contains("MERGEFORMAT", StringComparison.OrdinalIgnoreCase))
        {
            code += "\\* MERGEFORMAT ";
        }
        return AddField(range, code);
    }

    /// <summary>
    /// Adds a field with the given code, for example <c>PAGE \* MERGEFORMAT</c>, in place of the range, as the other <c>Add</c> does.
    /// </summary>
    public FieldWrapper Add(RangeWrapper range, string code)
    {
        Guard.ThrowIfNull(range);
        if (string.IsNullOrWhiteSpace(code))
        {
            throw new ArgumentException("A field needs a code.", nameof(code));
        }
        return AddField(range, " " + code.Trim() + " ");
    }

    //Adds the field as Word writes it: as one element when its result can be worked out here and the text around it has no formatting of its
    //own, otherwise in pieces, each with the formatting of the text around it. A result that cannot be worked out (it needs page layout, for
    //instance) is left for Word to fill in when the document is opened.
    private static FieldWrapper AddField(RangeWrapper range, string code)
    {
        Guard.ThrowIfNull(range);
        FieldChar begin = new FieldChar() { FieldCharType = FieldCharValues.Begin, Dirty = true };
        range.ReplaceWithFieldRuns(
            _ => new List<Run>
            {
                new Run(begin),
                new Run(new FieldCode(code) { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar() { FieldCharType = FieldCharValues.Separate }),
                new Run(new FieldChar() { FieldCharType = FieldCharValues.End })
            });
        FieldWrapper field = new FieldWrapper(begin);
        //As in Word a new field shows its result straight away when that can be worked out; the others are left for Word to update.
        if (field.Update())
        {
            field.MarkResultNotProofed();
            return field.ToSimpleFieldIfPlain();
        }
        return field;
    }

    /// <summary>
    /// Updates the fields, as <c>Fields.Update</c> in Word, and returns 0 if all of them were updated, otherwise the number that could not be
    /// (Word returns the position of the first). See <see cref="FieldWrapper.Update"/>.
    /// </summary>
    public int Update()
    {
        return GetElementList().Count(f => !f.Update());
    }

    /// <summary>Locks every field so that it is not updated (<c>Fields.Lock</c> in Word).</summary>
    public void Lock()
    {
        foreach (FieldWrapper field in GetElementList())
        {
            field.Locked = true;
        }
    }

    /// <summary>Unlocks every field (<c>Fields.Unlock</c> in Word).</summary>
    public void Unlock()
    {
        foreach (FieldWrapper field in GetElementList())
        {
            field.Locked = false;
        }
    }

    /// <summary>Replaces every field by its result as ordinary text, as <c>Fields.Unlink</c> in Word: see <see cref="FieldWrapper.Unlink"/>.</summary>
    public void Unlink()
    {
        foreach (FieldWrapper field in GetElementList())
        {
            field.Unlink();
        }
    }

    /// <summary>True if every field is locked, false if none is, and null if some are.</summary>
    public bool? Locked
    {
        get
        {
            List<bool> states = GetElementList().Select(f => f.Locked).Distinct().ToList();
            return states.Count == 1 ? states[0] : states.Count == 0 ? false : (bool?)null;
        }
    }

    #region IEnumerable Members

    public IEnumerator<FieldWrapper> GetEnumerator()
    {
        foreach (FieldWrapper field in GetElementList())
        {
            yield return field;
        }
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }

    #endregion
}
