using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace TeamTask
{
    /// <summary>Answer of one API call: status code and parsed JSON object (null when the body is empty or not JSON).</summary>
    public sealed class ApiResult
    {
        public int Status { get; set; }
        public Dictionary<string, object> Body { get; set; }
        public bool Ok => Status >= 200 && Status < 300;
    }

    /// <summary>Thrown when the server says the device token is no longer valid (401). The app returns to registration.</summary>
    public sealed class DeviceRevokedException : Exception
    {
        public DeviceRevokedException() : base("device_revoked") { }
    }

    /// <summary>Calls to the VPS for the PC app (spec section 5). The token is sent only as a Bearer header.</summary>
    public sealed class ApiClient : IDisposable
    {
        private readonly HttpClient _http;
        public string BaseUrl { get; }
        public string Token { get; set; }

        public ApiClient(string baseUrl)
        {
            BaseUrl = baseUrl.TrimEnd('/');
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            _http = new HttpClient { Timeout = TimeSpan.FromSeconds(30) };
            _http.DefaultRequestHeaders.UserAgent.ParseAdd("TeamTask/" + AppPaths.CurrentVersionText);
        }

        public Uri Resolve(string pathOrUrl) => new Uri(new Uri(BaseUrl + "/"), pathOrUrl);

        public async Task<ApiResult> PostAsync(string path, object body, CancellationToken ct = default, bool auth = true)
        {
            using (var req = new HttpRequestMessage(HttpMethod.Post, Resolve(path)))
            {
                req.Content = new StringContent(Json.Serialize(body ?? new Dictionary<string, object>()), Encoding.UTF8, "application/json");
                if (auth && !string.IsNullOrEmpty(Token)) req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", Token);
                using (var res = await _http.SendAsync(req, ct).ConfigureAwait(false))
                {
                    var text = res.Content == null ? null : await res.Content.ReadAsStringAsync().ConfigureAwait(false);
                    var result = new ApiResult { Status = (int)res.StatusCode, Body = Json.ParseObject(text) };
                    if (auth && result.Status == 401) throw new DeviceRevokedException();
                    return result;
                }
            }
        }

        /// <summary>Downloads a file (update zip) to <paramref name="path"/>.</summary>
        public async Task DownloadAsync(Uri url, string path, CancellationToken ct)
        {
            using (var http = new HttpClient { Timeout = TimeSpan.FromMinutes(10) })
            using (var res = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false))
            {
                res.EnsureSuccessStatusCode();
                using (var src = await res.Content.ReadAsStreamAsync().ConfigureAwait(false))
                using (var dst = System.IO.File.Create(path))
                {
                    await src.CopyToAsync(dst, 81920, ct).ConfigureAwait(false);
                }
            }
        }

        public void Dispose() => _http.Dispose();
    }
}
