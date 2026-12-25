using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Excelink.Word
{
    [DataContract]
    internal sealed class MappingDocument
    {
        [DataMember(Name = "workbook")]
        internal string workbook { get; set; }
        [DataMember(Name = "fields")]
        internal List<MappingField> fields { get; set; }
    }

    [DataContract]
    internal sealed class MappingField
    {
        internal int Line;
        [DataMember(Name = "id")]
        internal string id { get; set; }
        [DataMember(Name = "sheet")]
        internal string sheet { get; set; }
        [DataMember(Name = "cell")]
        internal string cell { get; set; }
        [DataMember(Name = "writable")]
        internal bool writable { get; set; }
        [DataMember(Name = "word_display")]
        internal string word_display { get; set; }
    }
}
