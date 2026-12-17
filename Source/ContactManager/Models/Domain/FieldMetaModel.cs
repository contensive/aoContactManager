
namespace Contensive.Addons.ContactManager {

    // 
    // ========================================================================
    /// <summary>
/// meta data for each row of the people filter
/// </summary>
    public class FieldMeta {
        /// <summary>
        /// Database name of the field
        /// </summary>
        public string fieldName { get; set; }
        /// <summary>
        /// Caption shown for the field
        /// </summary>
        public string fieldCaption { get; set; }
        /// <summary>
        /// Id of the content field record
        /// </summary>
        public int fieldId { get; set; }
        /// <summary>
        /// Field type, one of the Constants.FieldType values
        /// </summary>
        public int fieldType { get; set; }
        /// <summary>
        /// Current search value for the field
        /// </summary>
        public string currentValue { get; set; }
        /// <summary>
        /// Comparison operator selected for the field
        /// </summary>
        public int fieldOperator { get; set; }
        /// <summary>
        /// Name of the content the field looks up into
        /// </summary>
        public string fieldLookupContentName { get; set; }
        /// <summary>
        /// Comma-delimited list of choices for a lookup-list field
        /// </summary>
        public string fieldLookupList { get; set; }
        /// <summary>
        /// Name of the edit tab the field belongs to
        /// </summary>
        public string fieldEditTab { get; set; }
    }
}