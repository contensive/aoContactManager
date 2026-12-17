using System;

namespace Contensive.Addons.ContactManager {

    // 
    // ====================================================================================================
    /// <summary>
/// error list for jsonPackage
/// </summary>
    [Serializable()]
    public class PackageErrorModel {
        /// <summary>
        /// Error number
        /// </summary>
        public int number { get; set; } = 0;
        /// <summary>
        /// Error description
        /// </summary>
        public string description { get; set; } = "";
    }
}