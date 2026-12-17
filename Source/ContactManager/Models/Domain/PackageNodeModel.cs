using System;

namespace Contensive.Addons.ContactManager {

    // 
    // ====================================================================================================
    /// <summary>
/// data store for jsonPackage
/// </summary>
    [Serializable()]
    public class PackageNodeModel {
        /// <summary>
        /// Name of the item the data is for
        /// </summary>
        public string dataFor { get; set; } = "";
        /// <summary>
        /// The data object
        /// </summary>
        public object data { get; set; }
    }
}