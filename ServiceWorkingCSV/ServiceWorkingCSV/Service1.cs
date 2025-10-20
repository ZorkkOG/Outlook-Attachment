using Azure.Identity;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Runtime.InteropServices.Expando;
using System.Security.Cryptography;
using System.ServiceProcess;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.TreeView;
using GraphModels = Microsoft.Graph.Models;

namespace ServiceWorkingCSV
{
    public partial class Service1 : ServiceBase
    {
        public string email = File.ReadAllText(@"C:\temp\userEmail.txt");
        private readonly CancellationTokenSource _cancellationTokenSource = new CancellationTokenSource();
        //private const string TokenFilePath = "@@@@@@@@@@@@@@@@@@@@";  
        private static readonly string LocalFolderPath = Path.Combine(@"c:\DownloadedCSVs"); // Path for downloaded CSV

        private const string ClientId = "@@@@@@@@@@@@@@@@@@@@@@"; //Client ID, Register purpose
        private const string TenantId = "@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@"; //TenantID, Register Purpose
        private const string ClientSecret = "@@@@@@@@@@@@@@@@@@@@@@@@@"; // Only for secure Auth
        public Service1()
        {
            InitializeComponent();
            Directory.CreateDirectory(LocalFolderPath); //Create dicrectory
        }

        protected override void OnStart(string[] args)
        {
            Log("Service starting..."); // ADDED: Log startup
            _ = Task.Run(() => StartServiceAsync(_cancellationTokenSource.Token)); //Starts service with timer
        }
        private async Task StartServiceAsync(CancellationToken cancellationToken)
        {
            Log("Initializing Graph client..."); // ADDED: Log auth init
            var credential = new ClientSecretCredential(TenantId, ClientId, ClientSecret); //Creates an Azure AD credential for authenticating with Microsoft Graph.
            var graphClient = new GraphServiceClient(credential, new[] { "https://graph.microsoft.com/.default" }); //Initializes the Graph client with credential and default permissions.

            Log("Entering polling loop."); // ADDED: Confirm loop start
            while (!cancellationToken.IsCancellationRequested)
            {
                Log("Starting new poll cycle."); // ADDED: Log each cycle
                await FetchAndSaveAttachments(graphClient); //Calls method to Fetch CSV
                await Task.Delay(TimeSpan.FromMinutes(5)); //Waits 5 minutes before the next scan
            }
        }
        //private string LoadToken() //GAY STUFF
        //{
        //    if (!File.Exists(TokenFilePath)) return null; //Checks if Token exists

        //    var encryptedToken = File.ReadAllBytes(TokenFilePath); //Reads encrypted token
        //    var decryptedToken = ProtectedData.Unprotect(    //Decrypting Token using Users info
        //        encryptedToken,
        //        null,
        //        DataProtectionScope.CurrentUser);

        //    return Encoding.UTF8.GetString(decryptedToken); //From byte to string for Auth
        //}
        private async Task FetchAndSaveAttachments(GraphServiceClient graphClient) //Fetch that CSV
        {
            string email; //Declare Var [Needed for later use]
            try
            {
                email = File.ReadAllText(@"C:\temp\userEmail.txt"); //Reads email.txt created in Console App
                Log($"Successfully read email: {email}"); // ADDED: Confirm email read
            }
            catch (Exception ex)
            {
                Log($"Error reading email: {ex.Message} - StackTrace: {ex.StackTrace}"); // UPDATED: Add stack trace for better debug
                return;
            }
            try
            {
                Log($"Fetching unread messages for {email}..."); // ADDED: Log before API call
                //Fetch unread messages with attachments
                var messagePage = await graphClient.Users[email] //Access mailbox with specified email
                    .MailFolders["Inbox"]
                    .Messages
                    .GetAsync(requestConfiguration =>
                    {
                        requestConfiguration.QueryParameters.Filter = "isRead eq false"; // Filters messages to only get unread ones.
                        requestConfiguration.QueryParameters.Select = new[] { "subject", "id", "isRead" }; // Selects specific message properties.
                        requestConfiguration.QueryParameters.Expand = new[] { "attachments" };// Expands the message to include attachment details
                        requestConfiguration.QueryParameters.Top = 50; // Limits the result to the top 50 messages.
                    });

                if (messagePage?.Value != null) // Checks if there are any messages in the result.
                {
                    Log($"Found {messagePage.Value.Count} unread messages."); // ADDED: Log count of messages
                    foreach (var message in messagePage.Value) // Iterates through each message.
                    {
                        Log($"Processing message: {message.Subject} (ID: {message.Id})"); // ADDED: Log each message
                        if (message.Attachments != null && message.Attachments.Any()) // Checks if there are attachments in the message.
                        {
                            Log($"Message has {message.Attachments.Count} attachments."); // ADDED: Log attachment count
                            foreach (var attachment in message.Attachments)// Iterates through each attachment.
                            {
                                if (attachment is FileAttachment fileAttachment &&
                                    (fileAttachment.Name.EndsWith(".csv", StringComparison.OrdinalIgnoreCase) ||  // UPDATED: Check for .csv
                                     fileAttachment.Name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || // UPDATED: Add .xlsx
                                     fileAttachment.Name.EndsWith(".xls", StringComparison.OrdinalIgnoreCase)))   // UPDATED: Add .xls for older Excel
                                {
                                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                                    var newFileName = $"{timestamp}_{fileAttachment.Name}";
                                    var localPath = Path.Combine(LocalFolderPath, newFileName);// Defines the local path to save the attachment
                                    File.WriteAllBytes(localPath, fileAttachment.ContentBytes); // Saves the attachment to the specified path.
                                    Log($"Downloaded: {newFileName}"); // Logs the download event

                                    // Mark message as read after processing
                                    var requestBody = new GraphModels.Message { IsRead = true }; // Prepares a request body to mark the message as read.
                                    await graphClient.Users[email].Messages[message.Id] // Accesses the specific message.
                                        .PatchAsync(requestBody); // Updates the message to mark it as read
                                    Log($"Marked message {message.Subject} as read."); // Logs the marking of the message as read.
                                }
                                else
                                {
                                    Log($"Skipping non-CSV/Excel attachment: {attachment.Name}"); // UPDATED: Reflect new logic in log message
                                }
                            }
                        }
                        else
                        {
                            Log("No attachments found in this message."); // ADDED: Log if no attachments
                        }
                    }
                }
                else
                {
                    Log("No unread messages found (messagePage.Value is null)."); // ADDED: Log if no results
                }
            }
            catch (Exception ex)
            {
                Log($"Error in FetchAndSaveAttachments: {ex.Message} - StackTrace: {ex.StackTrace} - Email: {email}"); // UPDATED: Add stack trace and email for better debug
            }
            finally
            {
                Log("Fetch cycle completed."); // ADDED: Log end of cycle
            }
        }

        protected override void OnStop()
        {
            Log("Service stopped."); // Logs the stop event.
            _cancellationTokenSource.Cancel(); //cancel loop

        }
        private void Log(string message) // Method to log messages to a log file.
        {
            string logFilePath = Path.Combine(LocalFolderPath, "service_log.txt"); // Defines the path for the log file.
            using (var writer = new StreamWriter(logFilePath, true)) // Opens the file in append mode.
            {
                writer.WriteLine($"{DateTime.Now}: {message}"); // Writes the timestamped message to the log file.
            }
        }
    }
}
