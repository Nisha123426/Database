using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Graph;
using Microsoft.SharePoint.Client;

namespace ECRC.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class SharePointController : ControllerBase
    {
        string siteUrl = "https:accionglobal.sharepoint.com/sites/testsite-poc";
        string clientId = "";
        string clientSecret = "";


        [HttpGet(Name = "getTitle")]
        public string GetWebTitle()
        {
            var title = "";

            return title;
        }

        [HttpGet(Name = "adduser")]
        public string AddUser(string groupName, string userEmail)
        {
            using (ClientContext context = new ClientContext(siteUrl))
            {
                // For SharePoint Online, use an AccessToken or SharePointOnlineCredentials
                 //context.Credentials = new SharePointOnlineCredentials(userName, securePassword);

                Web web = context.Web;

                // Get the specific group by its name
                Microsoft.SharePoint.Client.Group group = web.SiteGroups.GetByName(groupName);

                // Ensure the user exists in the site collection before adding to the group
                Microsoft.SharePoint.Client.User user = web.EnsureUser(userEmail);

                // Add the user to the group's user collection
                group.Users.AddUser(user);
                context.Load(group);
                context.Load(user);
                context.ExecuteQuery();
                Console.WriteLine($"{user.Title} successfully added to {group.Title}");
                return "";
            }
        }
    }
}
