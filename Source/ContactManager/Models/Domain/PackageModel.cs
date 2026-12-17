using System;
using System.Collections.Generic;

namespace Contensive.Addons.ContactManager {
    // 
    // ====================================================================================================
    // 
    /// <summary>
/// remote method top level data structure
/// </summary>
    [Serializable()]
    public class PackageModel {
        /// <summary>
        /// True if the request succeeded
        /// </summary>
        public bool success { get; set; } = false;
        /// <summary>
        /// Errors that occurred while processing the request
        /// </summary>
        public List<PackageErrorModel> errorList { get; set; } = new List<PackageErrorModel>();
        /// <summary>
        /// Data nodes returned by the request
        /// </summary>
        public List<PackageNodeModel> nodeList { get; set; } = new List<PackageNodeModel>();
        /// <summary>
        /// Timing profile entries recorded for the request
        /// </summary>
        public List<PackageProfileModel> profileList { get; set; }
    }
}