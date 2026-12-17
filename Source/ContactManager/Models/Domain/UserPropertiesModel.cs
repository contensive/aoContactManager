using Contensive.BaseClasses;

namespace Contensive.Addons.ContactManager.Models.Domain {
    /// <summary>
    /// Expose public properties for all user properties created for this application.
    /// </summary>
    public class UserPropertiesModel {
        // 
        private readonly CPBaseClass cp;
        // 
        // 
        // ====================================================================================================
        /// <summary>
        /// constructor
        /// </summary>
        /// <param name="cp"></param>
        public UserPropertiesModel(CPBaseClass cp) {
            this.cp = cp;
        }
        // 
        // ====================================================================================================
        /// <summary>
        /// The saved search criteria of the current user. Stored per user so one admin's search never drives another admin's bulk actions.
        /// </summary>
        /// <returns></returns>
        public string contactSearchCriteria {
            get {
                return cp.TempFiles.Read(getUserFilename("contact-search-criteria"));
            }
            set {
                cp.TempFiles.Save(getUserFilename("contact-search-criteria"), value);
            }
        }
        // 
        // ====================================================================================================
        /// <summary>
        /// The saved group criteria of the current user. Stored per user, see contactSearchCriteria.
        /// </summary>
        /// <returns></returns>
        public string contactGroupCriteria {
            get {
                return cp.TempFiles.Read(getUserFilename("group-search-criteria"));
            }
            set {
                cp.TempFiles.Save(getUserFilename("group-search-criteria"), value);
            }
        }
        // 
        // ====================================================================================================
        /// <summary>
        /// temp file path for a criteria file of the current user. The old shared files (without a user id) are no longer read.
        /// </summary>
        private string getUserFilename(string name) {
            return $@"contactManager\user-{cp.User.Id}-{name}.txt";
        }
        // 
        // ====================================================================================================
        /// <summary>
        /// 
        /// </summary>
        /// <returns></returns>
        public int selectSubTab {
            get {
                return cp.User.GetInteger(nameSelectSubTab);
            }
            set {
                cp.User.SetProperty(nameSelectSubTab, value);
            }
        }
        private const string nameSelectSubTab = "SelectSubTab";
        // 
        // ====================================================================================================
        /// <summary>
        /// 
        /// </summary>
        /// <returns></returns>
        public int subTab {
            get {
                return cp.User.GetInteger(nameSubTab, 1);
            }
            set {
                cp.User.SetProperty(nameSubTab, value);
            }
        }
        private const string nameSubTab = "SubTab";
        // 
        // ====================================================================================================
        /// <summary>
        /// 
        /// </summary>
        /// <returns></returns>
        public int contactContentID {
            get {
                return cp.User.GetInteger(nameContactContentID, cp.Content.GetID("people"));
            }
            set {
                cp.User.SetProperty(nameContactContentID, value);
            }
        }
        private const string nameContactContentID = "ContactContentID";
        // 
        // 
        // 
    }
}