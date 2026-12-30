using System.Buffers.Text;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Extensions.Logging;
using StackExchange.Redis;

namespace CellBridge.AspNetCore;

/// <summary>Redis-backed transient room state for explicitly multi-instance hosts.</summary>
internal sealed class RedisOfficeRealTimeBackplane : IOfficeRealTimeBackplane, IOfficeRealTimeBackplaneWakeSource
{
    private const int MaxSubjectMembers = 8;
    private const int MaxPrune = 32;
    private const int MembershipBatchSize = 32;
    private const int MaxEvents = 256;
    private const int MaxEventBytes = 4 * 1024 * 1024;
    private const long EligibleEventAgeMs = 30_000;
    private const long RoomTtlMs = 120_000;
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);
    private readonly IConnectionMultiplexer _connection;
    private readonly IDatabase _database;
    private readonly string _prefix;
    private readonly string _hostId;
    private readonly ILogger<RedisOfficeRealTimeBackplane>? _logger;
    private long _generation;
    private long _scriptEvaluationCount;
    private long _scriptArgumentBytes;
    private long _wakeHintsReceived;
    private long _wakeHintBytesReceived;
    private int _subscriptionHealthy = 1;
    private readonly byte[] _wakePrefix;
    private readonly RedisChannel _wakePattern;
    private int _healthy = 1;
    private int _disposed;

    public RedisOfficeRealTimeBackplane(CellBridgeOptions options,
        ILogger<RedisOfficeRealTimeBackplane>? logger = null)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (string.IsNullOrWhiteSpace(options.OfficeRealTimeRedisConnectionString))
            throw new InvalidOperationException("Office RTC requires OfficeRealTimeRedisConnectionString when multipleInstances is enabled.");
        if (string.IsNullOrWhiteSpace(options.OfficeRealTimeRedisNamespace) || options.OfficeRealTimeRedisNamespace.Length > 256)
            throw new InvalidOperationException("Office RTC requires a stable OfficeRealTimeRedisNamespace of at most 256 characters.");

        var configuration = ConfigurationOptions.Parse(options.OfficeRealTimeRedisConnectionString);
        if (configuration.EndPoints.Count != 1)
            throw new NotSupportedException("Office RTC supports one authoritative Redis primary endpoint.");
        configuration.AbortOnConnectFail = true;
        configuration.ConnectRetry = Math.Clamp(configuration.ConnectRetry, 1, 3);
        configuration.AsyncTimeout = Math.Min(configuration.AsyncTimeout, 5_000);
        _connection = ConnectionMultiplexer.Connect(configuration);
        if (!_connection.IsConnected) throw new InvalidOperationException("Office RTC Redis is unavailable during startup.");
        _database = _connection.GetDatabase();
        string hashTag = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(options.OfficeRealTimeRedisNamespace)))[..24];
        _prefix = $"cellbridge:rtc:{{{hashTag}}}:";
        _hostId = Guid.NewGuid().ToString("N");
        _logger = logger;
        _connection.ConnectionFailed += OnConnectionFailed;
        _connection.ConnectionRestored += OnConnectionRestored;
        var roomPrefix = _prefix + "room:";
        _wakePrefix = Encoding.ASCII.GetBytes(roomPrefix);
        _wakePattern = RedisChannel.Pattern(roomPrefix + "*:meta:wake");
        try { _connection.GetSubscriber().Subscribe(_wakePattern, OnWakeHint); }
        catch { _connection.Dispose(); throw; }
    }

    public long Generation => Interlocked.Read(ref _generation);
    public bool IsHealthy => Volatile.Read(ref _healthy) == 1 && Volatile.Read(ref _subscriptionHealthy) == 1 && _connection.IsConnected && Volatile.Read(ref _disposed) == 0;
    internal long ScriptEvaluationCount => Interlocked.Read(ref _scriptEvaluationCount);
    internal long ScriptArgumentBytes => Interlocked.Read(ref _scriptArgumentBytes);
    internal string HostId => _hostId;
    internal long WakeHintsReceived => Interlocked.Read(ref _wakeHintsReceived);
    internal long WakeHintBytesReceived => Interlocked.Read(ref _wakeHintBytesReceived);
    public event Action<OfficeRealTimeRoomKey>? RoomChanged;

    private void OnWakeHint(RedisChannel channel, RedisValue value)
    {
        if (Volatile.Read(ref _disposed) != 0 || value != "1") return;
        ReadOnlySpan<byte> name = (byte[]?)channel;
        if (!TryParseWakeRoom(name, _wakePrefix, out var room)) return;
        Interlocked.Increment(ref _wakeHintsReceived);
        Interlocked.Add(ref _wakeHintBytesReceived, name.Length + 1L);
        // This callback only signals bounded local scheduling state. The log,
        // membership observation and authorization still decide delivery.
        RoomChanged?.Invoke(room);
    }

    internal static bool TryParseWakeRoom(ReadOnlySpan<byte> name, ReadOnlySpan<byte> prefix,
        out OfficeRealTimeRoomKey room)
    {
        room = default;
        const int guidLength = 32;
        var suffix = ":meta:wake"u8;
        var length = name.Length - prefix.Length - suffix.Length;
        if (length <= guidLength + 1 || !name.StartsWith(prefix) || !name.EndsWith(suffix)) return false;

        // Match RoomKey's lowercase N GUID and positive decimal generation exactly.
        var identity = name.Slice(prefix.Length, length);
        var id = identity[..guidLength];
        var number = identity[(guidLength + 1)..];
        if (identity[guidLength] != ':' || id.ContainsAnyInRange((byte)'A', (byte)'F') ||
            !Utf8Parser.TryParse(id, out Guid resource, out _, 'N') ||
            number[0] is < (byte)'1' or > (byte)'9' ||
            !Utf8Parser.TryParse(number, out long generation, out var consumed) || consumed != number.Length)
            return false;
        room = new(resource, generation);
        return true;
    }

    public async Task<OfficeRealTimeBackplaneConnectResult> ConnectAsync(OfficeRealTimeBackplaneMember member,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(member);
        if (member.Incarnation == Guid.Empty || member.Ticket.ResourceId != member.Room.ResourceId ||
            member.Ticket.LifecycleGeneration != member.Room.LifecycleGeneration) return new(OfficeRealTimeBackplaneStatus.Denied, null, 0);
        var roomKeys = RoomKeys(member.Room);
        member = Enrich(member);
        RedisResult result = await EvalAsync(ConnectScript, [.. roomKeys, member.SubjectIndexKey],
            [Serialize(member), Guid.NewGuid().ToString("N"), MaxSubjectMembers,
                MaxPrune, RoomTtlMs, 10_000, MaxEvents, MaxEventBytes, EligibleEventAgeMs], cancellationToken).ConfigureAwait(false);
        return ParseConnect(result);
    }

    public async Task<OfficeRealTimeBackplaneMutationResult> RenewTicketAsync(
        OfficeRealTimeBackplaneMember currentMember, OfficeRealTimeBackplaneMember renewedMember,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(currentMember);
        ArgumentNullException.ThrowIfNull(renewedMember);
        if (currentMember.Incarnation == Guid.Empty || currentMember.Room != renewedMember.Room ||
            currentMember.ConnectionId != renewedMember.ConnectionId || currentMember.HostId != renewedMember.HostId ||
            !currentMember.Ticket.CanRenewWith(renewedMember.Ticket))
            return new(OfficeRealTimeBackplaneStatus.Denied, null, 0, 0);
        currentMember = Enrich(currentMember);
        renewedMember = Enrich(renewedMember);
        RedisResult result = await EvalAsync(RenewTicketScript, RoomKeys(currentMember.Room),
            [Serialize(currentMember), Serialize(renewedMember),
                currentMember.Ticket.ExpiresUtc.ToUnixTimeMilliseconds(),
                renewedMember.Ticket.ExpiresUtc.ToUnixTimeMilliseconds(), RoomTtlMs], cancellationToken).ConfigureAwait(false);
        return ParseMutation(result);
    }

    public async Task<OfficeRealTimeBackplaneSnapshotResult> ReadSnapshotAsync(OfficeRealTimeRoomKey room,
        CancellationToken cancellationToken)
    {
        var reaped = await ReapExpiredAsync(room, cancellationToken).ConfigureAwait(false);
        if (reaped.Status is not (OfficeRealTimeBackplaneStatus.Ok or OfficeRealTimeBackplaneStatus.Busy))
            return new(reaped.Status, null);
        return await ReadMembershipPagesAsync(room, cancellationToken).ConfigureAwait(false);
    }

    public async Task<OfficeRealTimeBackplaneEventsResult> ReadEventsAsync(OfficeRealTimeRoomKey room,
        string epoch, long afterSequence, int maxEvents, int maxBytes, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(epoch) || afterSequence < 0 || maxEvents is < 1 or > 32 || maxBytes is < 80 * 1024 or > 256 * 1024)
            return new(OfficeRealTimeBackplaneStatus.Denied, epoch, afterSequence, 0, [], false, false);
        RedisResult result = await EvalAsync(ReadEventsScript, RoomKeys(room),
            [epoch, afterSequence, maxEvents, maxBytes, MaxPrune, MaxEvents, MaxEventBytes,
                EligibleEventAgeMs, RoomTtlMs], cancellationToken).ConfigureAwait(false);
        return ParseEvents(result);
    }

    public async Task<OfficeRealTimeBackplaneMembersResult> ObserveMembersAsync(OfficeRealTimeRoomKey room,
        IReadOnlyList<string> connectionIds, CancellationToken cancellationToken)
    {
        if (connectionIds.Count is < 1 or > MembershipBatchSize) throw new ArgumentOutOfRangeException(nameof(connectionIds));
        RedisValue[] arguments = connectionIds.Select(id => (RedisValue)id).ToArray();
        RedisResult result = await EvalAsync(ObserveMembersScript, RoomKeys(room), arguments, cancellationToken, readOnly: true)
            .ConfigureAwait(false);
        return ParseMembers(result);
    }

    public async Task<OfficeRealTimeBackplaneMembersResult> ReapExpiredAsync(OfficeRealTimeRoomKey room,
        CancellationToken cancellationToken)
    {
        RedisResult result = await EvalAsync(ReapExpiredScript, RoomKeys(room),
            [MaxPrune, RoomTtlMs, MaxEvents, MaxEventBytes, EligibleEventAgeMs], cancellationToken).ConfigureAwait(false);
        return ParseMembers(result);
    }

    private async Task<OfficeRealTimeBackplaneSnapshotResult> ReadMembershipPagesAsync(OfficeRealTimeRoomKey room,
        CancellationToken cancellationToken)
    {
        var keys = RoomKeys(room);
        var members = new List<OfficeRealTimeBackplaneMember>();
        var presence = new List<OfficeRealTimeBackplanePresence>();
        string epoch = "";
        string version = "";
        string cursor = "";
        long watermark = 0;
        long observedAt = 0;
        do
        {
            var raw = await EvalAsync(ReadMembershipPageScript, keys,
                [epoch, version, cursor, MembershipBatchSize], cancellationToken, readOnly: true)
                .ConfigureAwait(false);
            var page = (RedisResult[])raw!;
            var status = ParseStatus(page[0].ToString());
            if (status != OfficeRealTimeBackplaneStatus.Ok) return new(status, null);
            if (epoch.Length == 0)
            {
                epoch = page[1].ToString();
                version = page[2].ToString();
                watermark = Number(page[3]);
            }
            observedAt = Number(page[4]);
            cursor = page[5].ToString();
            foreach (var value in (RedisResult[])page[6]!)
                members.Add(JsonSerializer.Deserialize<OfficeRealTimeBackplaneMember>((byte[])value!, Json)!);
            foreach (var value in (RedisResult[])page[7]!)
                presence.Add(JsonSerializer.Deserialize<OfficeRealTimeBackplanePresence>((byte[])value!, Json)!);
        }
        while (cursor.Length > 0);

        var live = members.Where(member => member.LeaseExpiresUnixMilliseconds > observedAt)
            .Select(member => member.Incarnation).ToHashSet();
        members.RemoveAll(member => !live.Contains(member.Incarnation));
        presence.RemoveAll(entry => !live.Contains(entry.Incarnation));
        return new(OfficeRealTimeBackplaneStatus.Ok, new(epoch, watermark, observedAt, members, presence));
    }

    public async Task<OfficeRealTimeBackplaneMutationResult> MutateAsync(OfficeRealTimeBackplaneMember member,
        string epoch, string eventId, string kind, string clientKey, string method, string payloadJson,
        CancellationToken cancellationToken)
    {
        if (kind is not ("presence" or "notification") || string.IsNullOrEmpty(eventId) || eventId.Length > 64 ||
            payloadJson.Length > 80 * 1024 || Encoding.UTF8.GetByteCount(payloadJson) > 80 * 1024)
            return new(OfficeRealTimeBackplaneStatus.Denied, epoch, 0, 0);
        byte[] eventTemplate = JsonSerializer.SerializeToUtf8Bytes(new
        {
            eventId, epoch, createdUtc = DateTimeOffset.UtcNow, redisTimeMilliseconds = 0L, sequence = 0L,
            kind, clientKey, method, payloadJson,
        }, Json);
        RedisResult result = await EvalAsync(MutateScript, RoomKeys(member.Room),
            [epoch, member.Incarnation.ToString("D"), member.ConnectionId, eventId, kind, clientKey,
                eventTemplate, MaxPrune, MaxEvents, MaxEventBytes,
                EligibleEventAgeMs, RoomTtlMs], cancellationToken).ConfigureAwait(false);
        return ParseMutation(result);
    }

    public async Task<OfficeRealTimeBackplaneMutationResult> PublishServerNotificationAsync(OfficeRealTimeServerNotification notification,
        CancellationToken cancellationToken)
    {
        if (!notification.IsValid)
            return new(OfficeRealTimeBackplaneStatus.Denied, null, 0, 0);
        var template = OfficeRealTimeBackplaneEvent.CreateServerNotification(notification);
        RedisResult result = await EvalAsync(PublishServerNotificationScript, RoomKeys(notification.Room),
            [Serialize(template), MaxPrune, MaxEvents, MaxEventBytes, EligibleEventAgeMs, RoomTtlMs],
            cancellationToken).ConfigureAwait(false);
        return ParseMutation(result);
    }

    public async Task<OfficeRealTimeBackplaneHeartbeatResult> HeartbeatAsync(
        IReadOnlyList<OfficeRealTimeBackplaneMember> members, CancellationToken cancellationToken)
    {
        if (members.Count == 0)
            return new(OfficeRealTimeBackplaneStatus.Denied, new HashSet<Guid>(), 0);
        var room = members[0].Room;
        if (members.Any(member => member.Room != room))
            return new(OfficeRealTimeBackplaneStatus.Denied, new HashSet<Guid>(), 0);
        var current = new HashSet<Guid>();
        long now = 0;
        var keys = RoomKeys(room);
        for (int start = 0; start < members.Count; start += MembershipBatchSize)
        {
            int count = Math.Min(MembershipBatchSize, members.Count - start);
            var args = new RedisValue[2 + 2 * count];
            args[0] = 10_000;
            args[1] = RoomTtlMs;
            for (int i = 0; i < count; i++)
            {
                args[2 + 2 * i] = members[start + i].ConnectionId;
                args[3 + 2 * i] = members[start + i].Incarnation.ToString("D");
            }
            var result = ParseHeartbeat(await EvalAsync(HeartbeatScript, keys, args, cancellationToken).ConfigureAwait(false));
            if (result.Status != OfficeRealTimeBackplaneStatus.Ok) return result;
            current.UnionWith(result.CurrentIncarnations);
            now = result.RedisTimeMilliseconds;
        }
        return new(OfficeRealTimeBackplaneStatus.Ok, current, now);
    }

    public async Task<OfficeRealTimeBackplaneRemoveResult> RemoveAsync(OfficeRealTimeBackplaneMember member,
        string? presenceClientKey, string eventId, CancellationToken cancellationToken)
    {
        RedisResult result = await EvalAsync(RemoveScript, RoomKeys(member.Room),
            [member.Incarnation.ToString("D"), member.ConnectionId, presenceClientKey ?? "", eventId,
                MaxPrune, MaxEvents, MaxEventBytes, EligibleEventAgeMs, RoomTtlMs], cancellationToken).ConfigureAwait(false);
        return ParseRemove(result);
    }

    public ValueTask DisposeAsync()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0) return ValueTask.CompletedTask;
        _connection.ConnectionFailed -= OnConnectionFailed;
        _connection.ConnectionRestored -= OnConnectionRestored;
        RoomChanged = null;
        _connection.Dispose();
        return ValueTask.CompletedTask;
    }

    private async Task<RedisResult> EvalAsync(string script, RedisKey[] keys, RedisValue[] values,
        CancellationToken cancellationToken, bool readOnly = false)
    {
        ObjectDisposedException.ThrowIf(Volatile.Read(ref _disposed) != 0, this);
        cancellationToken.ThrowIfCancellationRequested();
        Task<RedisResult>? pending = null;
        try
        {
            Interlocked.Increment(ref _scriptEvaluationCount);
            // Logical input size, independent of the client's script cache.
            // Scripts and generated keys contain only ASCII.
            long argumentBytes = script.Length;
            foreach (RedisKey key in keys) argumentBytes += ((string)key)!.Length;
            foreach (RedisValue value in values) argumentBytes += value.GetByteCount();
            Interlocked.Add(ref _scriptArgumentBytes, argumentBytes);
            // The string overload uses StackExchange.Redis's per-server script
            // cache and NOSCRIPT fallback. Never retry an ambiguous mutation.
            pending = _database.ScriptEvaluateAsync(script, keys, values, CommandFlags.DemandMaster);
            RedisResult result = await pending.WaitAsync(cancellationToken).ConfigureAwait(false);
            if (_connection.IsConnected) Volatile.Write(ref _healthy, 1);
            return result;
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
        {
            // A dispatched mutation may have committed despite caller cancellation. Mark
            // the broker generation unhealthy; session code must invalidate and reconnect.
            if (!readOnly) MarkReset("A Redis operation ended with an unknown outcome.");
            if (pending is not null)
            {
                try { await pending.ConfigureAwait(false); }
                catch { /* Keep scheduler accounting until the dispatched command settles. */ }
            }
            throw;
        }
        catch (RedisException error)
        {
            MarkReset("Redis coordination failed.");
            throw new InvalidOperationException("Office RTC Redis coordination failed; the active room must reconnect.", error);
        }
    }

    private void OnConnectionFailed(object? sender, ConnectionFailedEventArgs args)
    {
        if (args.ConnectionType == ConnectionType.Subscription) Volatile.Write(ref _subscriptionHealthy, 0);
        MarkReset("Redis connection failed.");
    }
    private void OnConnectionRestored(object? sender, ConnectionFailedEventArgs args)
    {
        if (args.ConnectionType == ConnectionType.Subscription) Volatile.Write(ref _subscriptionHealthy, 1);
        Interlocked.Increment(ref _generation);
        Volatile.Write(ref _healthy, 1);
        _logger?.LogWarning("Office RTC Redis was restored; active sessions must reconnect.");
    }
    private void MarkReset(string reason)
    {
        Interlocked.Increment(ref _generation);
        Volatile.Write(ref _healthy, 0);
        _logger?.LogWarning("Office RTC backplane state requires reconnect. Reason: {Reason}", reason);
    }

    private string RoomKey(OfficeRealTimeRoomKey room) => $"{_prefix}room:{room.ResourceId:N}:{room.LifecycleGeneration}";
    private RedisKey[] RoomKeys(OfficeRealTimeRoomKey room)
    {
        string key = RoomKey(room);
        return [$"{key}:meta", $"{key}:members", $"{key}:expiry", $"{key}:presence", $"{key}:events", $"{key}:clients"];
    }
    private string SubjectKey(string subject) => $"{_prefix}subject:{Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(subject)))}";
    private OfficeRealTimeBackplaneMember Enrich(OfficeRealTimeBackplaneMember member) => member with
    {
        ClientKey = member.Ticket.ClientId.ToString("B"),
        SubjectIndexKey = SubjectKey(member.Ticket.Actor.Identity.Subject),
        SubjectIndexMember = IndexMember(member),
    };
    private static string IndexMember(OfficeRealTimeBackplaneMember member) =>
        $"{member.Room.ResourceId:N}:{member.Room.LifecycleGeneration}:{member.ConnectionId}:{member.Incarnation:N}";
    private static byte[] Serialize<T>(T value) => JsonSerializer.SerializeToUtf8Bytes(value, Json);

    private static OfficeRealTimeBackplaneConnectResult ParseConnect(RedisResult result)
    {
        var array = (RedisResult[])result!;
        var status = ParseStatus(array[0].ToString());
        return status == OfficeRealTimeBackplaneStatus.Ok
            ? new(status, NullIfEmpty(array[1].ToString()), (long)array[2])
            : new(status, null, 0);
    }

    private static OfficeRealTimeBackplaneEventsResult ParseEvents(RedisResult result)
    {
        var array = (RedisResult[])result!;
        var status = ParseStatus(array[0].ToString());
        return new(status, NullIfEmpty(array[1].ToString()), Number(array[2]), Number(array[3]),
            status == OfficeRealTimeBackplaneStatus.Ok
                ? ParseEncodedEvents((RedisResult[])array[4]!) : [],
            array[5].ToString() == "1", array[6].ToString() == "1");
    }

    private static OfficeRealTimeBackplaneEvent[] ParseEncodedEvents(RedisResult[] records)
    {
        // Each Redis bulk string is the exact stored UTF-8 event, including escapes.
        var events = new OfficeRealTimeBackplaneEvent[records.Length];
        for (int i = 0; i < records.Length; i++)
        {
            var raw = (byte[])records[i]!;
            events[i] = JsonSerializer.Deserialize<OfficeRealTimeBackplaneEvent>(raw, Json)!
                with { EncodedBytes = raw.Length };
        }
        return events;
    }

    private static OfficeRealTimeBackplaneMembersResult ParseMembers(RedisResult result)
    {
        var array = (RedisResult[])result!;
        var status = ParseStatus(array[0].ToString());
        return new(status, NullIfEmpty(array[1].ToString()),
            status == OfficeRealTimeBackplaneStatus.Ok
                ? JsonSerializer.Deserialize<OfficeRealTimeBackplaneMember[]>((byte[])array[2]!, Json) ?? [] : [], Number(array[3]));
    }

    private static OfficeRealTimeBackplaneMutationResult ParseMutation(RedisResult result)
    {
        var array = (RedisResult[])result!;
        return new(ParseStatus(array[0].ToString()), NullIfEmpty(array[1].ToString()), Number(array[2]), Number(array[3]));
    }

    private static OfficeRealTimeBackplaneHeartbeatResult ParseHeartbeat(RedisResult result)
    {
        var array = (RedisResult[])result!;
        return new(ParseStatus(array[0].ToString()),
            ((string[])array[1]!).Select(Guid.Parse).ToHashSet(), Number(array[2]));
    }

    private static OfficeRealTimeBackplaneRemoveResult ParseRemove(RedisResult result)
    {
        var array = (RedisResult[])result!;
        var seq = Number(array[2]);
        return new(ParseStatus(array[0].ToString()), NullIfEmpty(array[1].ToString()), seq == 0 ? null : seq, Number(array[3]));
    }

    private static OfficeRealTimeBackplaneStatus ParseStatus(string value) => value switch
    {
        "ok" => OfficeRealTimeBackplaneStatus.Ok,
        "busy" => OfficeRealTimeBackplaneStatus.Busy,
        "denied" => OfficeRealTimeBackplaneStatus.Denied,
        "missing" => OfficeRealTimeBackplaneStatus.Missing,
        "reset" => OfficeRealTimeBackplaneStatus.Reset,
        _ => throw new InvalidDataException("Redis returned an unknown RTC coordination status."),
    };
    private static long Number(RedisResult value) => long.TryParse(value.ToString(), out long parsed) ? parsed : 0;
    private static string? NullIfEmpty(string value) => value.Length == 0 ? null : value;

    // The lexicographic index maps a client ID to its connection and gives snapshots
    // a stable cursor that lease heartbeats never reorder.
    private const string RoomMembershipScript = """
        local meta=KEYS[1]; local members=KEYS[2]; local expiry=KEYS[3]; local presence=KEYS[4]; local events=KEYS[5]; local clients=KEYS[6]
        local t=redis.call('TIME'); local now=tonumber(t[1])*1000+math.floor(tonumber(t[2])/1000)
        local epoch=redis.call('HGET',meta,'epoch')
        local function touch(ttl)
          for i=1,6 do redis.call('PEXPIRE',KEYS[i],ttl) end
        end
        local function indexed()
          return redis.call('HGET',meta,'schema')=='2' and redis.call('ZCARD',clients)==redis.call('HLEN',members)
        end
        local function indexEntry(m)
          return m.clientKey..':'..m.connectionId
        end
        local function alive(m)
          return (tonumber(redis.call('ZSCORE',expiry,m.connectionId)) or 0)>now
        end
        """ + "\n";

    private const string RoomEventScript = RoomMembershipScript + """
        local maxEncodedEventBytes=81920
        local function encodeEvent(e)
          local seq=tonumber(redis.call('HGET',meta,'seq') or '0')+1
          e.sequence=seq; e.epoch=epoch; e.redisTimeMilliseconds=now
          return seq,cjson.encode(e)
        end
        local function reserveEventSpace(encoded,prune,maxCount,maxBytes,eligible)
          local pruned=0; local bytes=tonumber(redis.call('HGET',meta,'bytes') or '0')
          local function expired(raw)
            return now-tonumber(cjson.decode(raw).redisTimeMilliseconds or 0)>eligible
          end
          while pruned<prune do
            local raw=redis.call('LINDEX',events,0); if not raw then break end
            if not expired(raw) and redis.call('LLEN',events)<maxCount and bytes+#encoded<=maxBytes then break end
            redis.call('LPOP',events); bytes=bytes-#raw; pruned=pruned+1
          end
          redis.call('HSET',meta,'bytes',bytes)
          local head=redis.call('LINDEX',events,0)
          if head and expired(head) then return false,pruned end
          return redis.call('LLEN',events)<maxCount and bytes+#encoded<=maxBytes,pruned
        end
        local function appendEvent(seq,encoded)
          redis.call('HSET',meta,'seq',seq); redis.call('RPUSH',events,encoded); redis.call('HINCRBY',meta,'bytes',#encoded)
          redis.call('PUBLISH',meta..':wake','1')
        end
        """ + "\n";

    private const string MembershipCleanupScript = RoomEventScript + """
        local eventPruned=0
        local function remove(m,eventId,prune,maxCount,maxBytes,eligible)
          local p=redis.call('HGET',presence,m.clientKey)
          local hasPresence=p and cjson.decode(p).incarnation==m.incarnation
          if hasPresence then
            local seq,encoded=encodeEvent({eventId=eventId,createdUtc=m.ticket.expiresUtc,
              kind='departure',clientKey=m.clientKey,sender=m,method='presenceUpdated',payloadJson='{}'})
            local reserved,pruned=reserveEventSpace(encoded,prune-eventPruned,maxCount,maxBytes,eligible)
            eventPruned=eventPruned+pruned
            if not reserved or #encoded>maxEncodedEventBytes then return false end
            redis.call('HDEL',presence,m.clientKey)
            appendEvent(seq,encoded)
          end
          redis.call('HDEL',members,m.connectionId)
          redis.call('ZREM',clients,indexEntry(m))
          redis.call('ZREM',expiry,m.connectionId)
          redis.call('ZREM',m.subjectIndexKey,m.subjectIndexMember)
          redis.call('HINCRBY',meta,'version',1)
          return true
        end
        """ + "\n";

    private const string ConnectScript = MembershipCleanupScript + """
        local subject=KEYS[7]; local lease=tonumber(ARGV[6]); local ttl=tonumber(ARGV[5])
        local candidate=cjson.decode(ARGV[1])
        if (epoch and not indexed()) or (not epoch and redis.call('EXISTS',unpack(KEYS,2,6))>0) then
          redis.call('UNLINK',unpack(KEYS,1,6)); return {'reset'}
        end
        if not epoch then
          epoch=ARGV[2]
          redis.call('HSET',meta,'epoch',epoch,'schema',2,'version',0,'seq',0,'bytes',0)
          touch(ttl)
        end
        if redis.call('HEXISTS',members,candidate.connectionId)==1 then return {'denied'} end
        local prefix=candidate.clientKey..':'
        local match=redis.call('ZRANGEBYLEX',clients,'['..prefix,'['..prefix..string.char(255),'LIMIT',0,2)
        if #match>1 then return {'reset'} end
        local old=nil
        if #match==1 then
          local raw=redis.call('HGET',members,string.sub(match[1],40))
          if not raw then return {'reset'} end
          old=cjson.decode(raw)
          if old.clientKey~=candidate.clientKey then return {'reset'} end
          if alive(old) and old.ticket.actor.identity.subject~=candidate.ticket.actor.identity.subject then return {'denied'} end
        end
        local limit=tonumber(ARGV[4])
        local stale=redis.call('ZRANGEBYSCORE',subject,'-inf',now,'LIMIT',0,limit+1)
        for i=1,math.min(#stale,limit) do redis.call('ZREM',subject,stale[i]) end
        if #stale>limit then return {'busy'} end
        local count=redis.call('ZCARD',subject)
        if old and old.subjectIndexKey==candidate.subjectIndexKey and redis.call('ZSCORE',subject,old.subjectIndexMember) then count=count-1 end
        if count>=tonumber(ARGV[3]) then return {'denied'} end
        if old and not remove(old,ARGV[2]..':'..old.incarnation,limit,tonumber(ARGV[7]),tonumber(ARGV[8]),tonumber(ARGV[9])) then
          return {'busy'}
        end
        candidate.leaseExpiresUnixMilliseconds=now+lease
        redis.call('HSET',members,candidate.connectionId,cjson.encode(candidate))
        redis.call('ZADD',clients,0,indexEntry(candidate))
        redis.call('ZADD',expiry,now+lease,candidate.connectionId)
        redis.call('ZADD',subject,now+lease,candidate.subjectIndexMember)
        redis.call('PEXPIRE',subject,lease+60000)
        redis.call('HINCRBY',meta,'version',1)
        touch(ttl)
        return {'ok',epoch,redis.call('HGET',meta,'seq') or '0'}
        """;

    private const string ReapExpiredScript = MembershipCleanupScript + """
        if not epoch then return {'missing','','[]',tostring(now)} end
        if not indexed() then return {'reset',epoch,'[]',tostring(now)} end
        local limit=tonumber(ARGV[1])
        local dead=redis.call('ZRANGEBYSCORE',expiry,'-inf',now,'LIMIT',0,limit+1)
        for i=1,math.min(#dead,limit) do
          local raw=redis.call('HGET',members,dead[i])
          if raw then
            local m=cjson.decode(raw)
            if not remove(m,dead[i]..':'..m.incarnation,limit,tonumber(ARGV[3]),tonumber(ARGV[4]),tonumber(ARGV[5])) then
              touch(tonumber(ARGV[2])); return {'busy',epoch,'[]',tostring(now)}
            end
          else
            redis.call('ZREM',expiry,dead[i])
          end
        end
        touch(tonumber(ARGV[2]))
        return {#dead>limit and 'busy' or 'ok',epoch,'[]',tostring(now)}
        """;

    private const string ReadMembershipPageScript = RoomMembershipScript + """
        if not epoch then return {'missing'} end
        if not indexed() or (ARGV[1]~='' and ARGV[1]~=epoch) then return {'reset'} end
        local version=redis.call('HGET',meta,'version')
        if ARGV[2]~='' and ARGV[2]~=version then return {'busy'} end
        local limit=tonumber(ARGV[4])
        local lower=ARGV[3]=='' and '-' or '('..ARGV[3]
        local entries=redis.call('ZRANGEBYLEX',clients,lower,'+','LIMIT',0,limit+1)
        local ms={}; local ps={}
        for i=1,math.min(#entries,limit) do
          local raw=redis.call('HGET',members,string.sub(entries[i],40))
          if not raw then return {'reset'} end
          local m=cjson.decode(raw)
          if indexEntry(m)~=entries[i] then return {'reset'} end
          if alive(m) then
            table.insert(ms,raw)
            local p=redis.call('HGET',presence,m.clientKey)
            if p and cjson.decode(p).incarnation==m.incarnation then table.insert(ps,p) end
          end
        end
        return {'ok',epoch,version,redis.call('HGET',meta,'seq') or '0',tostring(now),
          #entries>limit and entries[limit] or '',ms,ps}
        """;

    private const string ReadEventsScript = RoomMembershipScript + """
        if not epoch then return {'missing','','0',tostring(now),{},'0','0'} end
        if epoch~=ARGV[1] or not indexed() then return {'reset',epoch,redis.call('HGET',meta,'seq') or '0',tostring(now),{},'1','0'} end
        local limit=tonumber(ARGV[5]); local age=tonumber(ARGV[8]); local pruned=0; local bytes=tonumber(redis.call('HGET',meta,'bytes') or '0')
        local head=nil
        while true do
          local raw=redis.call('LINDEX',events,0)
          if not raw then break end
          head=cjson.decode(raw)
          if now-tonumber(head.redisTimeMilliseconds or 0)<=age or pruned==limit then break end
          redis.call('LPOP',events); bytes=bytes-#raw; pruned=pruned+1; head=nil
        end
        if pruned>0 then redis.call('HSET',meta,'bytes',bytes) end
        for i=1,6 do redis.call('PEXPIRE',KEYS[i],tonumber(ARGV[9])) end
        if head and now-tonumber(head.redisTimeMilliseconds or 0)>age then return {'busy',epoch,redis.call('HGET',meta,'seq') or '0',tostring(now),{},'0','1'} end
        local watermark=tonumber(redis.call('HGET',meta,'seq') or '0'); local first=head and tonumber(head.sequence) or 0
        if not head and tonumber(ARGV[2])<watermark then return {'ok',epoch,tostring(watermark),tostring(now),{},'1','0'} end
        if tonumber(ARGV[2])>watermark then return {'ok',epoch,tostring(watermark),tostring(now),{},'1','0'} end
        if first>tonumber(ARGV[2])+1 then return {'ok',epoch,tostring(watermark),tostring(now),{},'1','0'} end
        local out={}; local total=0
        if tonumber(ARGV[2])<watermark then
          local offset=math.max(0,tonumber(ARGV[2])+1-first)
          local batch=redis.call('LRANGE',events,offset,offset+tonumber(ARGV[3])-1)
          for _,raw in ipairs(batch) do if total+#raw>tonumber(ARGV[4]) then break end; table.insert(out,raw); total=total+#raw end
        end
        return {'ok',epoch,tostring(watermark),tostring(now),out,'0','0'}
        """;
    private const string ObserveMembersScript = RoomMembershipScript + """
        if not epoch then return {'missing','','[]',tostring(now)} end
        if not indexed() then return {'reset',epoch,'[]',tostring(now)} end
        local result={}
        for _,id in ipairs(ARGV) do
          local raw=redis.call('HGET',members,id)
          if raw then
            local m=cjson.decode(raw)
            if alive(m) then table.insert(result,raw) end
          end
        end
        return {'ok',epoch,'['..table.concat(result,',')..']',tostring(now)}
        """;
    private const string MutateScript = RoomEventScript + """
        if not epoch then return {'reset','','0',tostring(now)} end
        if epoch~=ARGV[1] or not indexed() then return {'reset',epoch,'0',tostring(now)} end
        local raw=redis.call('HGET',members,ARGV[3]); if not raw then return {'missing',epoch,'0',tostring(now)} end; local sender=cjson.decode(raw)
        if sender.incarnation~=ARGV[2] or not alive(sender) then return {'missing',epoch,'0',tostring(now)} end
        if ARGV[6]~=sender.clientKey then return {'denied',epoch,'0',tostring(now)} end
        local e=cjson.decode(ARGV[7]); e.sender=sender
        local seq,encoded=encodeEvent(e)
        if #encoded>maxEncodedEventBytes then return {'denied',epoch,'0',tostring(now)} end
        if not reserveEventSpace(encoded,tonumber(ARGV[8]),tonumber(ARGV[9]),tonumber(ARGV[10]),tonumber(ARGV[11])) then
          return {'busy',epoch,'0',tostring(now)}
        end
        if ARGV[5]=='presence' then
          redis.call('HSET',presence,ARGV[6],cjson.encode({clientKey=ARGV[6],incarnation=sender.incarnation,payload=e.payloadJson}))
          redis.call('HINCRBY',meta,'version',1)
        end
        appendEvent(seq,encoded); touch(tonumber(ARGV[12]))
        return {'ok',epoch,tostring(seq),tostring(now)}
        """;
    private const string PublishServerNotificationScript = RoomEventScript + """
        if not epoch then return {'missing','','0',tostring(now)} end
        if not indexed() then return {'reset',epoch,'0',tostring(now)} end
        local live=redis.call('ZRANGEBYSCORE',expiry,'('..tostring(now),'+inf','LIMIT',0,1)
        if #live==0 then return {'missing',epoch,'0',tostring(now)} end
        if redis.call('HEXISTS',members,live[1])==0 then return {'reset',epoch,'0',tostring(now)} end
        local seq,encoded=encodeEvent(cjson.decode(ARGV[1]))
        if #encoded>maxEncodedEventBytes then return {'denied',epoch,'0',tostring(now)} end
        if not reserveEventSpace(encoded,tonumber(ARGV[2]),tonumber(ARGV[3]),tonumber(ARGV[4]),tonumber(ARGV[5])) then
          return {'busy',epoch,'0',tostring(now)}
        end
        appendEvent(seq,encoded); touch(tonumber(ARGV[6]))
        return {'ok',epoch,tostring(seq),tostring(now)}
        """;
    private const string HeartbeatScript = RoomMembershipScript + """
        if not epoch then return {'missing',{},tostring(now)} end
        if not indexed() then return {'reset',{},tostring(now)} end
        local current={}; local lease=tonumber(ARGV[1])
        for i=3,#ARGV,2 do
          local raw=redis.call('HGET',members,ARGV[i])
          if raw then
            local m=cjson.decode(raw)
            if m.incarnation==ARGV[i+1] and alive(m) then
              m.leaseExpiresUnixMilliseconds=now+lease
              redis.call('HSET',members,m.connectionId,cjson.encode(m)); redis.call('ZADD',expiry,now+lease,m.connectionId)
              redis.call('ZADD',m.subjectIndexKey,now+lease,m.subjectIndexMember); redis.call('PEXPIRE',m.subjectIndexKey,lease+60000)
              table.insert(current,m.incarnation)
            end
          end
        end
        if #current*2==#ARGV-2 then for i=1,6 do redis.call('PEXPIRE',KEYS[i],tonumber(ARGV[2])) end end
        return {'ok',current,tostring(now)}
        """;
    private const string RenewTicketScript = RoomMembershipScript + """
        if not epoch then return {'missing','','0',tostring(now)} end
        if not indexed() then return {'reset',epoch,'0',tostring(now)} end
        if tonumber(ARGV[3])<=now or tonumber(ARGV[4])<=now or tonumber(ARGV[4])<tonumber(ARGV[3]) then
          return {'missing',epoch,'0',tostring(now)}
        end
        local expected=cjson.decode(ARGV[1]); local renewed=cjson.decode(ARGV[2])
        local raw=redis.call('HGET',members,expected.connectionId); if not raw then return {'missing',epoch,'0',tostring(now)} end
        local current=cjson.decode(raw)
        local function sameLimit(a,b)
          local aMissing=a==nil or a==cjson.null; local bMissing=b==nil or b==cjson.null
          if aMissing and bMissing then return true end
          if aMissing or bMissing then return false end
          return a.resourceId==b.resourceId and a.access==b.access
        end
        if current.incarnation~=expected.incarnation or current.connectionId~=expected.connectionId or
          current.hostId~=expected.hostId or current.room.resourceId~=expected.room.resourceId or
          current.room.lifecycleGeneration~=expected.room.lifecycleGeneration or
          current.clientKey~=expected.clientKey or current.subjectIndexKey~=expected.subjectIndexKey or
          current.subjectIndexMember~=expected.subjectIndexMember or
          not alive(current) or
          current.ticket.resourceId~=expected.ticket.resourceId or
          current.ticket.lifecycleGeneration~=expected.ticket.lifecycleGeneration or
          current.ticket.clientId~=expected.ticket.clientId or
          current.ticket.expiresUtc~=expected.ticket.expiresUtc or
          current.ticket.actor.identity.subject~=expected.ticket.actor.identity.subject or
          not sameLimit(current.ticket.actor.accessLimit,expected.ticket.actor.accessLimit) or
          renewed.incarnation~=current.incarnation or renewed.connectionId~=current.connectionId or
          renewed.hostId~=current.hostId or renewed.room.resourceId~=current.room.resourceId or
          renewed.room.lifecycleGeneration~=current.room.lifecycleGeneration or
          renewed.ticket.resourceId~=current.ticket.resourceId or
          renewed.ticket.lifecycleGeneration~=current.ticket.lifecycleGeneration or
          renewed.ticket.clientId~=current.ticket.clientId or
          renewed.ticket.actor.identity.subject~=current.ticket.actor.identity.subject or
          not sameLimit(current.ticket.actor.accessLimit,renewed.ticket.actor.accessLimit) then
          return {'denied',epoch,'0',tostring(now)}
        end
        renewed.leaseExpiresUnixMilliseconds=current.leaseExpiresUnixMilliseconds
        renewed.clientKey=current.clientKey; renewed.subjectIndexKey=current.subjectIndexKey
        renewed.subjectIndexMember=current.subjectIndexMember
        redis.call('HSET',members,current.connectionId,cjson.encode(renewed)); redis.call('HINCRBY',meta,'version',1)
        for i=1,6 do redis.call('PEXPIRE',KEYS[i],tonumber(ARGV[5])) end
        return {'ok',epoch,'0',tostring(now)}
        """;
    private const string RemoveScript = MembershipCleanupScript + """
        if not epoch then return {'missing','','0',tostring(now)} end
        if not indexed() then return {'reset',epoch,'0',tostring(now)} end
        local raw=redis.call('HGET',members,ARGV[2]); if not raw then return {'missing',epoch,'0',tostring(now)} end
        local m=cjson.decode(raw)
        if m.incarnation~=ARGV[1] then return {'missing',epoch,'0',tostring(now)} end
        if ARGV[3]~='' and ARGV[3]~=m.clientKey then return {'denied',epoch,'0',tostring(now)} end
        local prior=redis.call('HGET',meta,'seq') or '0'
        if not remove(m,ARGV[4],tonumber(ARGV[5]),tonumber(ARGV[6]),tonumber(ARGV[7]),tonumber(ARGV[8])) then
          return {'busy',epoch,'0',tostring(now)}
        end
        touch(tonumber(ARGV[9]))
        local seq=redis.call('HGET',meta,'seq') or '0'
        return {'ok',epoch,seq~=prior and seq or '0',tostring(now)}
        """;
}
