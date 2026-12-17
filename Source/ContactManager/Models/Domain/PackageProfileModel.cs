
namespace Contensive.Addons.ContactManager {

    // 
    // ====================================================================================================
    /// <summary>
/// list of events and their stopwatch times
/// </summary>
    public class PackageProfileModel {
        /// <summary>
        /// Name of the timed event
        /// </summary>
        public string name { get; set; }
        /// <summary>
        /// Stopwatch time of the event in milliseconds
        /// </summary>
        public long time { get; set; }
    }
}