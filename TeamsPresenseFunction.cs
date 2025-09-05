using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Azure.Data.Tables;

namespace TeamsPresenceMonitor
{
    public class TeamsPresenceFunction
    {
        private readonly ILogger<TeamsPresenceFunction> _logger;
        private readonly GraphServiceClient _graphServiceClient;
        private readonly TableServiceClient _tableServiceClient;
        private readonly HttpClient _httpClient;

        public TeamsPresenceFunction(
            ILogger<TeamsPresenceFunction> logger,
            GraphServiceClient graphServiceClient,
            TableServiceClient tableServiceClient,
            HttpClient httpClient)
        {
            _logger = logger;
            _graphServiceClient = graphServiceClient;
            _tableServiceClient = tableServiceClient;
            _httpClient = httpClient;
        }

        [Function("MonitorPresence")]
        public async Task MonitorPresence([TimerTrigger("0 */5 * * * *")] TimerInfo myTimer)
        {
            _logger.LogInformation($"Teams presence monitor executed at: {DateTime.Now}");

            try
            {
                var usersToMonitor = GetUsersToMonitor();
                _logger.LogInformation($"Monitoring {usersToMonitor.Count} users");

                await EnsureTableExists();

                foreach (var userId in usersToMonitor)
                {
                    await ProcessUserPresence(userId);
                }

                _logger.LogInformation("Presence monitoring cycle completed successfully");
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error in MonitorPresence: {ex.Message}");
            }
        }

        [Function("TestPresence")]
        public async Task<HttpResponseData> TestPresence(
            [HttpTrigger(AuthorizationLevel.Function, "get", "post")] HttpRequestData req)
        {
            _logger.LogInformation("Manual presence test triggered");

            var response = req.CreateResponse(System.Net.HttpStatusCode.OK);
            response.Headers.Add("Content-Type", "application/json");

            try
            {
                await EnsureTableExists();

                var requestBody = string.Empty;
                if (req.Body != null)
                {
                    requestBody = await new StreamReader(req.Body).ReadToEndAsync();
                }

                if (!string.IsNullOrEmpty(requestBody))
                {
                    var testRequest = JsonSerializer.Deserialize<TestPresenceRequest>(requestBody);
                    
                    if (!string.IsNullOrEmpty(testRequest?.UserId))
                    {
                        await ProcessUserPresence(testRequest.UserId);
                        await response.WriteStringAsync(JsonSerializer.Serialize(new { 
                            success = true, 
                            message = $"Processed presence for user {testRequest.UserId}",
                            timestamp = DateTime.UtcNow
                        }));
                    }
                    else
                    {
                        await response.WriteStringAsync(JsonSerializer.Serialize(new { 
                            success = false, 
                            message = "UserId required in request body"
                        }));
                    }
                }
                else
                {
                    var usersToMonitor = GetUsersToMonitor();
                    await response.WriteStringAsync(JsonSerializer.Serialize(new { 
                        success = true,
                        status = "Teams Presence Monitor is running",
                        usersMonitored = usersToMonitor.Count,
                        users = usersToMonitor,
                        lastRun = DateTime.UtcNow
                    }));
                }
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error in TestPresence: {ex.Message}");
                await response.WriteStringAsync(JsonSerializer.Serialize(new { 
                    success = false, 
                    message = ex.Message
                }));
            }

            return response;
        }

        [Function("HealthCheck")]
        public async Task<HttpResponseData> HealthCheck(
            [HttpTrigger(AuthorizationLevel.Anonymous, "get")] HttpRequestData req)
        {
            var response = req.CreateResponse(System.Net.HttpStatusCode.OK);
            response.Headers.Add("Content-Type", "application/json");

            var healthStatus = new
            {
                status = "healthy",
                timestamp = DateTime.UtcNow,
                version = "1.0.0",
                service = "Teams Presence Monitor"
            };

            await response.WriteStringAsync(JsonSerializer.Serialize(healthStatus));
            return response;
        }

        private async Task ProcessUserPresence(string userId)
        {
            try
            {
                _logger.LogInformation($"Processing presence for user: {userId}");

                var currentPresence = await GetUserPresence(userId);
                if (currentPresence == null)
                {
                    _logger.LogWarning($"Could not retrieve presence for user {userId}");
                    return;
                }

                var previousPresence = await GetPreviousPresence(userId);

                if (HasPresenceChanged(previousPresence, currentPresence))
                {
                    _logger.LogInformation($"Presence changed for user {userId}: {previousPresence?.Availability} -> {currentPresence.Availability}");

                    await StorePreviousPresence(userId, currentPresence);
                    await SendSalesforceWebhook(userId, currentPresence, previousPresence);
                }
                else
                {
                    _logger.LogInformation($"No presence change for user {userId}: {currentPresence.Availability}");
                }
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error processing presence for user {userId}: {ex.Message}");
            }
        }

        private async Task<Presence> GetUserPresence(string userId)
        {
            try
            {
                var presence = await _graphServiceClient.Users[userId].Presence.GetAsync();
                return presence;
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error getting presence for user {userId}: {ex.Message}");
                // Return dummy presence for testing
                return new Presence 
                { 
                    Availability = "Available", 
                    Activity = "Available",
                    Id = userId
                };
            }
        }

        private async Task<PresenceEntity> GetPreviousPresence(string userId)
        {
            try
            {
                var tableClient = _tableServiceClient.GetTableClient("presencehistory");
                var response = await tableClient.GetEntityIfExistsAsync<PresenceEntity>("presence", userId);
                return response.HasValue ? response.Value : null;
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error getting previous presence for user {userId}: {ex.Message}");
                return null;
            }
        }

        private async Task StorePreviousPresence(string userId, Presence currentPresence)
        {
            try
            {
                var tableClient = _tableServiceClient.GetTableClient("presencehistory");
                
                var entity = new PresenceEntity
                {
                    PartitionKey = "presence",
                    RowKey = userId,
                    Availability = currentPresence.Availability,
                    Activity = currentPresence.Activity,
                    LastUpdated = DateTimeOffset.UtcNow,
                    Timestamp = DateTimeOffset.UtcNow
                };

                await tableClient.UpsertEntityAsync(entity);
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error storing presence for user {userId}: {ex.Message}");
            }
        }

        private bool HasPresenceChanged(PresenceEntity previous, Presence current)
        {
            if (previous == null) return true;
            
            return previous.Availability != current.Availability || 
                   previous.Activity != current.Activity;
        }

        private async Task SendSalesforceWebhook(string userId, Presence currentPresence, PresenceEntity previousPresence)
        {
            try
            {
                var webhookUrl = Environment.GetEnvironmentVariable("SALESFORCE_WEBHOOK_URL");
                if (string.IsNullOrEmpty(webhookUrl))
                {
                    _logger.LogWarning("SALESFORCE_WEBHOOK_URL not configured");
                    return;
                }

                var payload = new
                {
                    userId = userId,
                    timestamp = DateTimeOffset.UtcNow,
                    currentPresence = new
                    {
                        availability = currentPresence.Availability,
                        activity = currentPresence.Activity
                    },
                    previousPresence = previousPresence != null ? new
                    {
                        availability = previousPresence.Availability,
                        activity = previousPresence.Activity
                    } : null
                };

                var jsonContent = JsonSerializer.Serialize(payload);
                var content = new StringContent(jsonContent, Encoding.UTF8, "application/json");

                var response = await _httpClient.PostAsync(webhookUrl, content);
                
                if (response.IsSuccessStatusCode)
                {
                    _logger.LogInformation($"Successfully sent webhook for user {userId}");
                }
                else
                {
                    _logger.LogError($"Failed to send webhook for user {userId}. Status: {response.StatusCode}");
                }
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error sending webhook for user {userId}: {ex.Message}");
            }
        }

        private async Task EnsureTableExists()
        {
            try
            {
                var tableClient = _tableServiceClient.GetTableClient("presencehistory");
                await tableClient.CreateIfNotExistsAsync();
            }
            catch (Exception ex)
            {
                _logger.LogError($"Error ensuring table exists: {ex.Message}");
            }
        }

        private List<string> GetUsersToMonitor()
        {
            var usersConfig = Environment.GetEnvironmentVariable("USERS_TO_MONITOR");
            if (string.IsNullOrEmpty(usersConfig))
            {
                return new List<string> 
                { 
                    "user1@contoso.com", 
                    "user2@contoso.com", 
                    "user3@contoso.com" 
                };
            }

            return new List<string>(usersConfig.Split(',', StringSplitOptions.RemoveEmptyEntries));
        }
    }

    public class PresenceEntity : ITableEntity
    {
        public string PartitionKey { get; set; }
        public string RowKey { get; set; }
        public DateTimeOffset? Timestamp { get; set; }
        public Azure.ETag ETag { get; set; }
        
        public string Availability { get; set; }
        public string Activity { get; set; }
        public DateTimeOffset LastUpdated { get; set; }
    }

    public class TestPresenceRequest
    {
        public string UserId { get; set; }
    }
}