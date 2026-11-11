// ============================================================================
// CalBlock — Clockwise Replacement
// Google Apps Script — runs under your work Google account
// ============================================================================

// ---------------------------------------------------------------------------
// CONFIGURATION — Update these values during setup
// ---------------------------------------------------------------------------
const CONFIG = {
  // Calendar IDs
  personalCalendarId: 'your-personal-email@gmail.com',   // Shared TO work account (read-only)
  workCalendarId: 'primary',                       // Native work calendar

  // Travel time
  homeAddress: '',                                 // TODO: Set your home address
  mapsApiKey: '',                                  // TODO: Set your Google Maps API key
  travelTimeBufferMin: 10,                         // Extra buffer on top of Maps estimate
  defaultTravelMinutes: 30,                        // Fallback if Maps API fails or location is vague
  maxDriveTravelMinutes: 180,                      // Skip travel blocks if drive time exceeds this (interstate/overseas — you'd fly)

  // Sync behaviour
  syncWindowDays: 14,                              // How far ahead to sync
  syncAllDayEvents: false,                         // Whether to sync all-day personal events
  syncTentativeEvents: true,                       // Whether to sync tentative/maybe personal events

  // Event identification tags
  syncTagPrefix: '[CalBlock]',
  travelTagPrefix: '[Travel]',

  // Error notification
  errorNotifyEmail: 'your-email@gmail.com',

  // Maps API cache duration (hours)
  mapsCacheDurationHours: 24,
};

// ---------------------------------------------------------------------------
// ADAPTIVE THROTTLE — Slows down API calls when rate limits are encountered
// ---------------------------------------------------------------------------
var _throttleMs = 250;        // Current delay between Calendar API writes (ms)
var _rateLimitHitCount = 0;   // Number of rate limit errors this execution

/** Pause between Calendar API writes to stay within quotas. */
function calendarThrottle_() {
  Utilities.sleep(_throttleMs);
}

/** Escalate throttle after a rate limit hit — doubles the inter-call delay. */
function escalateThrottle_() {
  _rateLimitHitCount++;
  _throttleMs = Math.min(3000, 250 * Math.pow(2, _rateLimitHitCount));
  Logger.log('CalBlock: Throttle escalated to ' + _throttleMs + 'ms (rate limit hit #' + _rateLimitHitCount + ')');
}

/**
 * Set all metadata on a newly created calendar block with throttling between
 * each API call to avoid triggering Google's rate limits.
 *
 * @param {CalendarEvent} block - The event to configure.
 * @param {string} description - The description text.
 * @param {Object} tags - Key-value pairs to set as tags.
 */
function setBlockMetadata_(block, description, tags) {
  withCalendarRetry_(function () {
    block.setDescription(description);
  });
  var keys = Object.keys(tags);
  for (var i = 0; i < keys.length; i++) {
    var key = keys[i];
    withCalendarRetry_(function () {
      block.setTag(key, tags[key]);
    });
  }
  withCalendarRetry_(function () {
    block.setVisibility(CalendarApp.Visibility.PRIVATE);
  });
  withCalendarRetry_(function () {
    block.removeAllReminders();
  });
}

// ---------------------------------------------------------------------------
// MAIN ENTRY POINT — Called by the 10-minute trigger
// ---------------------------------------------------------------------------
function syncAll() {
  // Prevent concurrent runs — if a previous trigger is still executing, skip
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('CalBlock: Another sync is already running — skipping this run');
    return;
  }

  const stats = {
    personalSynced: 0,
    personalUpdated: 0,
    personalDeleted: 0,
    travelCreated: 0,
    travelUpdated: 0,
    travelDeleted: 0,
    errors: [],
  };

  try {
    Logger.log('CalBlock: Starting sync run...');

    syncPersonalToWork_(stats);
    syncTravelBlocks_(stats);
    cleanupOrphans_(stats);

    // Store stats for debugging
    PropertiesService.getScriptProperties().setProperty(
      'lastSync',
      JSON.stringify({
        timestamp: new Date().toISOString(),
        stats: stats,
      })
    );

    Logger.log('CalBlock: Sync complete. Stats: ' + JSON.stringify(stats));

    // Send alert if there were non-fatal errors
    if (stats.errors.length > 0) {
      MailApp.sendEmail(
        CONFIG.errorNotifyEmail,
        '[CalBlock] Sync completed with errors',
        'CalBlock ran but encountered errors:\n\n' +
          stats.errors.join('\n\n') +
          '\n\nStats: ' +
          JSON.stringify(stats, null, 2)
      );
    }
  } catch (e) {
    Logger.log('CalBlock: CRITICAL ERROR — ' + e.message);
    try {
      MailApp.sendEmail(
        CONFIG.errorNotifyEmail,
        '[CalBlock] CRITICAL: Sync failed',
        'CalBlock failed entirely.\n\nError: ' +
          e.message +
          '\nStack: ' +
          e.stack +
          '\n\nPartial stats: ' +
          JSON.stringify(stats, null, 2)
      );
    } catch (mailErr) {
      Logger.log('CalBlock: Could not send error email — ' + mailErr.message);
    }
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// FEATURE 1: Personal Calendar → Work Calendar Sync
// ---------------------------------------------------------------------------
function syncPersonalToWork_(stats) {
  const now = new Date();
  const endDate = new Date(now.getTime() + CONFIG.syncWindowDays * 24 * 60 * 60 * 1000);

  // 1. Fetch personal events using CalendarApp (reliable for shared calendars)
  var personalCal;
  try {
    personalCal = withCalendarReadRetry_(function () {
      return CalendarApp.getCalendarById(CONFIG.personalCalendarId);
    });
  } catch (e) {
    stats.errors.push(
      'Cannot access personal calendar (' +
        CONFIG.personalCalendarId +
        '). Is it shared with this account? Error: ' + calendarErrorMessage_(e)
    );
    return;
  }

  if (!personalCal) {
    stats.errors.push(
      'Personal calendar not found: ' +
        CONFIG.personalCalendarId +
        '. Make sure it is shared with this work account.'
    );
    return;
  }

  var personalEvents;
  try {
    personalEvents = withCalendarReadRetry_(function () {
      return personalCal.getEvents(now, endDate);
    });
  } catch (e) {
    stats.errors.push(
      'Cannot fetch personal calendar events; skipping personal sync so existing blocks are not deleted on a partial read. Error: ' +
        calendarErrorMessage_(e)
    );
    return;
  }
  Logger.log('CalBlock: Found ' + personalEvents.length + ' personal events in window');

  // 2. Build transparency lookup using Advanced Calendar Service (best-effort)
  //    CalendarApp doesn't expose transparency (free/busy). We attempt the
  //    Calendar API v3 to get it. If it fails (common with cross-account shared
  //    calendars), we degrade gracefully — all non-declined events get synced.
  var transparencyMap = {};  // eventId → 'transparent' | 'opaque'
  var hasTransparencyData = false;

  try {
    var apiEvents = fetchPersonalEventsAdvanced_(CONFIG.personalCalendarId, now, endDate);
    if (apiEvents && apiEvents.length > 0) {
      apiEvents.forEach(function (ae) {
        if (ae.id && ae.transparency) {
          transparencyMap[ae.id] = ae.transparency;
        }
      });
      hasTransparencyData = true;
      Logger.log('CalBlock: Advanced Calendar API succeeded — transparency data for ' +
        Object.keys(transparencyMap).length + ' events');
    }
  } catch (e) {
    Logger.log('CalBlock: Advanced Calendar API unavailable (' + calendarErrorMessage_(e) +
      '). Free/busy filtering disabled — all non-declined events will sync.');
  }

  // 3. Get existing CalBlock blocks from work calendar
  var workCal;
  var existingBlocks;
  try {
    workCal = withCalendarReadRetry_(function () {
      return CalendarApp.getCalendarById(CONFIG.workCalendarId);
    });
    if (!workCal) {
      stats.errors.push('Work calendar not found: ' + CONFIG.workCalendarId);
      return;
    }
    existingBlocks = getTaggedEvents_(workCal, CONFIG.syncTagPrefix, now, endDate);
  } catch (e) {
    stats.errors.push(
      'Cannot read existing work calendar blocks; skipping personal sync so blocks are not duplicated or deleted from a partial read. Error: ' +
        calendarErrorMessage_(e)
    );
    return;
  }
  Logger.log('CalBlock: Found ' + existingBlocks.length + ' existing sync blocks');

  // Build lookup of existing blocks by source event ID (normalized)
  // Uses tag first, then falls back to parsing the description (tags can be
  // unreliable in CalendarApp across runs). Also deduplicates — if multiple
  // blocks share the same sourceId, keep the first and delete the rest.
  var blocksBySourceId = {};
  var existingBlockReadFailed = false;
  existingBlocks.forEach(function (block) {
    try {
      var sourceId = withCalendarReadRetry_(function () {
        return block.getTag('sourceEventId');
      });
      if (!sourceId) {
        sourceId = extractIdFromDescription_(
          withCalendarReadRetry_(function () {
            return block.getDescription();
          }),
          'sourceId'
        );
      }
      if (sourceId) {
        var normId = normalizeEventId_(sourceId);
        if (blocksBySourceId[normId]) {
          // Duplicate detected — delete this one, keep the first
          try {
            withCalendarRetry_(function () {
              block.deleteEvent();
            });
            stats.personalDeleted++;
            Logger.log('CalBlock: Deleted duplicate sync block for: ' + normId);
          } catch (e) {
            stats.errors.push('Error deleting duplicate sync block: ' + calendarErrorMessage_(e));
          }
        } else {
          blocksBySourceId[normId] = block;
        }
      }
    } catch (e) {
      existingBlockReadFailed = true;
      stats.errors.push('Error reading existing sync block metadata: ' + calendarErrorMessage_(e));
    }
  });
  if (existingBlockReadFailed) {
    stats.errors.push(
      'Skipped personal sync because existing block metadata could not be read safely.'
    );
    return;
  }

  // 4. Process personal events
  var processedSourceIds = {};
  var personalProcessingHadErrors = false;

  personalEvents.forEach(function (personalEvent) {
    try {
      var isAllDay = withCalendarReadRetry_(function () {
        return personalEvent.isAllDayEvent();
      });

      // Skip all-day events unless configured to sync them
      if (isAllDay && !CONFIG.syncAllDayEvents) {
        return;
      }

      var myStatus = withCalendarReadRetry_(function () {
        return personalEvent.getMyStatus();
      });

      // Skip declined events
      if (myStatus === CalendarApp.GuestStatus.NO) {
        return;
      }

      // Skip tentative events if configured
      if (
        !CONFIG.syncTentativeEvents &&
        myStatus === CalendarApp.GuestStatus.MAYBE
      ) {
        return;
      }

      // Skip events marked as "free" (if transparency data is available)
      var rawId = withCalendarReadRetry_(function () {
        return personalEvent.getId();
      });
      var baseId = normalizeEventId_(rawId);
      // Create a unique instance ID for recurring events by appending the start time.
      // CalendarApp.getId() returns the same base ID for every instance of a
      // recurring event, so without this, all instances would collide on the same key.
      var eventId = baseId;
      var startTime = null;
      var endTime = null;
      var allDayStartDate = null;
      if (!isAllDay) {
        startTime = withCalendarReadRetry_(function () {
          return personalEvent.getStartTime();
        });
        endTime = withCalendarReadRetry_(function () {
          return personalEvent.getEndTime();
        });
        eventId = baseId + '_' + startTime.getTime();
      } else {
        allDayStartDate = withCalendarReadRetry_(function () {
          return personalEvent.getAllDayStartDate();
        });
        eventId = baseId + '_' + allDayStartDate.getTime();
      }
      if (hasTransparencyData) {
        var transparency = transparencyMap[rawId] || transparencyMap[baseId];
        if (transparency === 'transparent') {
          Logger.log('CalBlock: Skipping free/transparent personal event');
          return;
        }
      }

      processedSourceIds[eventId] = true;

      // Store address-like locations in a hidden tag for travel blocking.
      // Only the cheap heuristic runs here; the Maps geocode check runs at
      // travel-sync time so a transient Maps failure (or a missing API key)
      // when the block was first created doesn't permanently disable travel.
      var personalLocation = withCalendarReadRetry_(function () {
        return personalEvent.getLocation();
      });
      var trimmedLocation = personalLocation ? personalLocation.trim() : '';
      var desiredAddressTag = looksLikeAddress_(trimmedLocation) ? trimmedLocation : '';

      var eventHash = hashEventValues_(
        isAllDay,
        startTime,
        endTime,
        allDayStartDate,
        myStatus,
        personalLocation
      );

      if (blocksBySourceId[eventId]) {
        // Existing block — check if it needs updating
        var existingBlock = blocksBySourceId[eventId];
        var existingHash = withCalendarReadRetry_(function () {
          return existingBlock.getTag('lastSyncHash');
        });

        var existingAddressTag = withCalendarReadRetry_(function () {
          return existingBlock.getTag('physicalAddress');
        }) || '';

        var hashChanged = existingHash !== eventHash;
        var tagChanged = existingAddressTag !== desiredAddressTag;

        if (hashChanged) {
          // Update times
          if (isAllDay) {
            withCalendarRetry_(function () {
              existingBlock.setAllDayDate(allDayStartDate);
            });
          } else {
            withCalendarRetry_(function () {
              existingBlock.setTime(startTime, endTime);
            });
          }
        }
        // Update hidden location tag (for travel blocking). Checked independently
        // of the hash so blocks whose tag was never set (e.g. geocode failed when
        // they were created) self-heal on the next run.
        if (tagChanged) {
          withCalendarRetry_(function () {
            existingBlock.setTag('physicalAddress', desiredAddressTag);
          });
        }
        if (hashChanged) {
          withCalendarRetry_(function () {
            existingBlock.setTag('lastSyncHash', eventHash);
          });
        }
        if (hashChanged || tagChanged) {
          stats.personalUpdated++;
          Logger.log('CalBlock: Updated block for: ' + eventId);
        }
      } else {
        // New event — create a block (with rate-limit retry)
        var newBlock = withCalendarRetry_(function () {
          if (isAllDay) {
            return workCal.createAllDayEvent('Busy', allDayStartDate);
          } else {
            return workCal.createEvent(
              'Busy',
              startTime,
              endTime
            );
          }
        });

        var blockTags = {
          sourceEventId: eventId,
          sourceCalendar: CONFIG.personalCalendarId,
          lastSyncHash: eventHash,
          managedBy: CONFIG.syncTagPrefix,
        };
        if (desiredAddressTag) {
          blockTags.physicalAddress = desiredAddressTag;
        }
        setBlockMetadata_(
          newBlock,
          CONFIG.syncTagPrefix + ' Auto-synced — do not edit manually\n[sourceId:' + eventId + ']',
          blockTags
        );
        // Add to lookup so recurring instances don't create duplicate blocks
        blocksBySourceId[eventId] = newBlock;

        stats.personalSynced++;
        Logger.log('CalBlock: Created block for personal event: ' + eventId);
      }
    } catch (e) {
      personalProcessingHadErrors = true;
      stats.errors.push('Error processing personal event: ' + calendarErrorMessage_(e));
    }
  });

  if (personalProcessingHadErrors) {
    stats.errors.push(
      'Skipped personal orphan cleanup because one or more personal events could not be processed safely.'
    );
    return;
  }

  // 5. Delete blocks for personal events that no longer exist
  Object.keys(blocksBySourceId).forEach(function (sourceId) {
    if (!processedSourceIds[sourceId]) {
      try {
        withCalendarRetry_(function () {
          blocksBySourceId[sourceId].deleteEvent();
        });
        stats.personalDeleted++;
        Logger.log('CalBlock: Deleted orphaned block for: ' + sourceId);
      } catch (e) {
        stats.errors.push('Error deleting orphaned block: ' + calendarErrorMessage_(e));
      }
    }
  });
}

// ---------------------------------------------------------------------------
// FEATURE 2: Travel Time Blocking
// ---------------------------------------------------------------------------
function syncTravelBlocks_(stats) {
  if (!CONFIG.mapsApiKey || !CONFIG.homeAddress) {
    Logger.log('CalBlock: Skipping travel blocks — Maps API key or home address not configured');
    return;
  }

  const now = new Date();
  const endDate = new Date(now.getTime() + CONFIG.syncWindowDays * 24 * 60 * 60 * 1000);
  var workCal;
  try {
    workCal = withCalendarReadRetry_(function () {
      return CalendarApp.getCalendarById(CONFIG.workCalendarId);
    });
    if (!workCal) {
      stats.errors.push('Work calendar not found: ' + CONFIG.workCalendarId);
      return;
    }
  } catch (e) {
    stats.errors.push(
      'Cannot access work calendar for travel sync. Error: ' + calendarErrorMessage_(e)
    );
    return;
  }

  // 1. Get ALL work calendar events (real + synced) that have a physical address
  //    For regular work events: check the visible location field
  //    For [CalBlock] blocks: check the hidden 'physicalAddress' tag
  //    (personal events don't have a visible location — it's stored as a tag to preserve privacy)
  var allWorkEvents;
  try {
    allWorkEvents = withCalendarReadRetry_(function () {
      return workCal.getEvents(now, endDate);
    });
  } catch (e) {
    stats.errors.push(
      'Cannot fetch work calendar events for travel sync; skipping travel sync so existing travel blocks are not deleted on a partial read. Error: ' +
        calendarErrorMessage_(e)
    );
    return;
  }

  var eventsWithLocation = [];
  var travelReadHadErrors = false;
  allWorkEvents.forEach(function (event) {
    try {
      // Skip travel blocks themselves
      if (isTaggedEvent_(event, CONFIG.travelTagPrefix)) return;
      // Get the effective physical address (visible location or hidden tag)
      var addr = getEffectiveAddress_(event);
      if (!addr) return;
      // Skip events AT the home address — no travel needed
      if (normalizeAddress_(addr) === normalizeAddress_(CONFIG.homeAddress)) {
        Logger.log('CalBlock: Skipping travel for event at home address');
        return;
      }

      var startTime = withCalendarReadRetry_(function () {
        return event.getStartTime();
      });
      var endTime = withCalendarReadRetry_(function () {
        return event.getEndTime();
      });
      var rawEventId = withCalendarReadRetry_(function () {
        return event.getId();
      });
      var eventTitle = withCalendarReadRetry_(function () {
        return event.getTitle();
      });

      eventsWithLocation.push({
        event: event,
        eventId: normalizeEventId_(rawEventId),
        location: addr,
        title: eventTitle,
        startTime: startTime,
        endTime: endTime,
        isCalBlock: isTaggedEvent_(event, CONFIG.syncTagPrefix),
      });
    } catch (e) {
      travelReadHadErrors = true;
      stats.errors.push('Error reading work event for travel sync: ' + calendarErrorMessage_(e));
    }
  });

  Logger.log(
    'CalBlock: Found ' + eventsWithLocation.length + ' events with physical addresses for travel blocking'
  );

  // 2. Get existing travel blocks — build lookup with normalized IDs
  //    CalendarApp.getId() returns IDs in inconsistent formats:
  //      - "abc123" or "abc123@google.com" for regular events
  //      - "abc123_20260325T060000Z" for recurring instances
  //    We normalize to avoid duplicate blocks on each sync cycle.
  var existingTravelBlocks;
  try {
    existingTravelBlocks = getTaggedEvents_(workCal, CONFIG.travelTagPrefix, now, endDate);
  } catch (e) {
    stats.errors.push(
      'Cannot read existing travel blocks; skipping travel sync so travel blocks are not duplicated or deleted from a partial read. Error: ' +
        calendarErrorMessage_(e)
    );
    return;
  }

  var travelBlocksByLinkedId = {};
  var existingTravelBlockReadFailed = false;
  existingTravelBlocks.forEach(function (block) {
    try {
      var linkedId = withCalendarReadRetry_(function () {
        return block.getTag('linkedEventId');
      });
      var description = null;
      if (!linkedId) {
        description = withCalendarReadRetry_(function () {
          return block.getDescription();
        });
        linkedId = extractIdFromDescription_(description, 'linkedId');
      }
      var direction = withCalendarReadRetry_(function () {
        return block.getTag('travelDirection');
      });
      if (!direction) {
        if (description === null) {
          description = withCalendarReadRetry_(function () {
            return block.getDescription();
          });
        }
        direction = extractIdFromDescription_(description, 'direction');
      }
      if (!direction) {
        direction = 'to';
      }
      if (linkedId) {
        var normKey = normalizeEventId_(linkedId) + '_' + direction;
        if (travelBlocksByLinkedId[normKey]) {
          // Duplicate detected — delete this one, keep the first
          try {
            withCalendarRetry_(function () {
              block.deleteEvent();
            });
            stats.travelDeleted++;
            Logger.log('CalBlock: Deleted duplicate travel block: ' + normKey);
          } catch (e) {
            stats.errors.push('Error deleting duplicate travel block: ' + calendarErrorMessage_(e));
          }
        } else {
          travelBlocksByLinkedId[normKey] = block;
        }
      }
    } catch (e) {
      existingTravelBlockReadFailed = true;
      stats.errors.push('Error reading existing travel block metadata: ' + calendarErrorMessage_(e));
    }
  });
  if (existingTravelBlockReadFailed) {
    stats.errors.push(
      'Skipped travel sync because existing travel block metadata could not be read safely.'
    );
    return;
  }

  Logger.log('CalBlock: Found ' + existingTravelBlocks.length + ' existing travel blocks');

  // Sort events by start time for chaining
  eventsWithLocation.sort(function (a, b) {
    return a.startTime.getTime() - b.startTime.getTime();
  });

  var processedKeys = {};
  var travelProcessingHadErrors = false;

  // 3. Create/update travel blocks
  for (var i = 0; i < eventsWithLocation.length; i++) {
    var eventInfo = eventsWithLocation[i];
    var eventId = eventInfo.eventId;  // Normalized for consistent matching
    var eventLocation = eventInfo.location;
    var eventTitle = eventInfo.title;

    // For [CalBlock] blocks, the title is "Busy" — use a more descriptive travel block title
    var travelLabel = eventInfo.isCalBlock ? 'Personal event' : eventTitle;

    try {
      // --- TRAVEL TO EVENT ---
      var origin;
      if (i > 0) {
        var prevEvent = eventsWithLocation[i - 1];
        var prevLoc = prevEvent.location;
        // Only chain from previous event if it ends within 4 hours of this one starting
        var gap = eventInfo.startTime.getTime() - prevEvent.endTime.getTime();
        if (prevLoc && gap < 4 * 60 * 60 * 1000) {
          origin = prevLoc;
        } else {
          origin = CONFIG.homeAddress;
        }
      } else {
        origin = CONFIG.homeAddress;
      }

      var travelMinutes = getCachedTravelTime_(origin, eventLocation);

      // Skip travel blocks for long-distance trips (interstate/overseas — you'd fly, not drive)
      if (CONFIG.maxDriveTravelMinutes && travelMinutes > CONFIG.maxDriveTravelMinutes) {
        Logger.log(
          'CalBlock: Skipping travel block — drive time ' +
            travelMinutes +
            ' min exceeds threshold (' +
            CONFIG.maxDriveTravelMinutes +
            ' min)'
        );
        continue;
      }

      var totalMinutes = travelMinutes + CONFIG.travelTimeBufferMin;
      var travelHash = hashString_(
        eventInfo.startTime.getTime() + '|' + eventLocation + '|' + origin + '|' + travelMinutes + '|to'
      );

      var toKey = eventId + '_to';
      processedKeys[toKey] = true;

      if (travelBlocksByLinkedId[toKey]) {
        // Update existing travel block if needed
        var existingBlock = travelBlocksByLinkedId[toKey];
        var existingHash = withCalendarReadRetry_(function () {
          return existingBlock.getTag('lastSyncHash');
        });

        if (existingHash !== travelHash) {
          var toStart = new Date(eventInfo.startTime.getTime() - totalMinutes * 60 * 1000);
          withCalendarRetry_(function () {
            existingBlock.setTime(toStart, eventInfo.startTime);
          });
          withCalendarRetry_(function () {
            existingBlock.setTitle(CONFIG.travelTagPrefix + ' → ' + travelLabel);
          });
          withCalendarRetry_(function () {
            existingBlock.setTag('lastSyncHash', travelHash);
          });
          withCalendarRetry_(function () {
            existingBlock.setTag('travelMinutes', String(totalMinutes));
          });
          stats.travelUpdated++;
        }
      } else {
        // Create new travel-to block (with rate-limit retry)
        var toStart = new Date(eventInfo.startTime.getTime() - totalMinutes * 60 * 1000);
        var toBlock = withCalendarRetry_(function () {
          return workCal.createEvent(
            CONFIG.travelTagPrefix + ' → ' + travelLabel,
            toStart,
            eventInfo.startTime
          );
        });

        setBlockMetadata_(
          toBlock,
          CONFIG.travelTagPrefix +
            ' Auto-generated travel time — do not edit manually\n' +
            '[linkedId:' + eventId + '][direction:to]\n' +
            'From: ' + origin + '\n' +
            'To: ' + eventLocation + '\n' +
            'Estimated: ' + travelMinutes + ' min + ' + CONFIG.travelTimeBufferMin + ' min buffer',
          {
            linkedEventId: eventId,
            travelDirection: 'to',
            travelMinutes: String(totalMinutes),
            lastSyncHash: travelHash,
            managedBy: CONFIG.travelTagPrefix,
          }
        );

        stats.travelCreated++;
        Logger.log('CalBlock: Created travel-to block for event ' + redactIdentifier_(eventId));
      }

      // --- RETURN TRAVEL (from event → home) ---
      // Only create return travel if next event is far away or doesn't have a location
      var needsReturn = true;
      if (i < eventsWithLocation.length - 1) {
        var nextEvent = eventsWithLocation[i + 1];
        var nextGap = nextEvent.startTime.getTime() - eventInfo.endTime.getTime();
        // If the next event with a location is within 4 hours, we'll chain to it instead
        if (nextGap < 4 * 60 * 60 * 1000) {
          needsReturn = false;
        }
      }

      if (needsReturn) {
        var returnMinutes = getCachedTravelTime_(eventLocation, CONFIG.homeAddress);
        var returnTotal = returnMinutes + CONFIG.travelTimeBufferMin;
        var returnHash = hashString_(
          eventInfo.endTime.getTime() + '|' + eventLocation + '|' + CONFIG.homeAddress + '|' + returnMinutes + '|from'
        );

        var fromKey = eventId + '_from';
        processedKeys[fromKey] = true;

        if (travelBlocksByLinkedId[fromKey]) {
          var existingReturn = travelBlocksByLinkedId[fromKey];
          var existingReturnHash = withCalendarReadRetry_(function () {
            return existingReturn.getTag('lastSyncHash');
          });

          if (existingReturnHash !== returnHash) {
            var fromEnd = new Date(eventInfo.endTime.getTime() + returnTotal * 60 * 1000);
            withCalendarRetry_(function () {
              existingReturn.setTime(eventInfo.endTime, fromEnd);
            });
            withCalendarRetry_(function () {
              existingReturn.setTitle(CONFIG.travelTagPrefix + ' ← ' + travelLabel);
            });
            withCalendarRetry_(function () {
              existingReturn.setTag('lastSyncHash', returnHash);
            });
            withCalendarRetry_(function () {
              existingReturn.setTag('travelMinutes', String(returnTotal));
            });
            stats.travelUpdated++;
          }
        } else {
          // Create new return travel block (with rate-limit retry)
          var fromEnd = new Date(eventInfo.endTime.getTime() + returnTotal * 60 * 1000);
          var fromBlock = withCalendarRetry_(function () {
            return workCal.createEvent(
              CONFIG.travelTagPrefix + ' ← ' + travelLabel,
              eventInfo.endTime,
              fromEnd
            );
          });

          setBlockMetadata_(
            fromBlock,
            CONFIG.travelTagPrefix +
              ' Auto-generated return travel time — do not edit manually\n' +
              '[linkedId:' + eventId + '][direction:from]\n' +
              'From: ' + eventLocation + '\n' +
              'To: ' + CONFIG.homeAddress + '\n' +
              'Estimated: ' + returnMinutes + ' min + ' + CONFIG.travelTimeBufferMin + ' min buffer',
            {
              linkedEventId: eventId,
              travelDirection: 'from',
              travelMinutes: String(returnTotal),
              lastSyncHash: returnHash,
              managedBy: CONFIG.travelTagPrefix,
            }
          );

          stats.travelCreated++;
          Logger.log('CalBlock: Created return travel block for event ' + redactIdentifier_(eventId));
        }
      }
    } catch (e) {
      travelProcessingHadErrors = true;
      stats.errors.push(
        'Error processing travel for event ' + redactIdentifier_(eventId) + ': ' + calendarErrorMessage_(e)
      );
    }
  }

  if (travelReadHadErrors || travelProcessingHadErrors) {
    stats.errors.push(
      'Skipped travel orphan cleanup because one or more work events could not be processed safely.'
    );
    return;
  }

  // 4. Delete orphaned travel blocks
  Object.keys(travelBlocksByLinkedId).forEach(function (key) {
    if (!processedKeys[key]) {
      try {
        withCalendarRetry_(function () {
          travelBlocksByLinkedId[key].deleteEvent();
        });
        stats.travelDeleted++;
        Logger.log('CalBlock: Deleted orphaned travel block: ' + key);
      } catch (e) {
        stats.errors.push('Error deleting orphaned travel block: ' + calendarErrorMessage_(e));
      }
    }
  });
}

// ---------------------------------------------------------------------------
// CLEANUP — Remove any orphaned managed events
// ---------------------------------------------------------------------------
function cleanupOrphans_(stats) {
  // This is handled within each sync function above.
  // This function exists as a hook for any additional cleanup logic.
  Logger.log('CalBlock: Cleanup pass complete');
}

// ---------------------------------------------------------------------------
// GOOGLE MAPS API — Travel Time Calculation with Caching (Routes API)
// ---------------------------------------------------------------------------
// Per-execution memos (Apps Script globals reset every run). They stop one
// failing address/route from being re-requested for every recurring instance.
var travelRunMemo_ = {};
var geocodeRunMemo_ = {};

/** Maps cache lifetime in seconds (CacheService caps entries at 6 hours). */
function mapsCacheSeconds_() {
  return Math.min(CONFIG.mapsCacheDurationHours * 3600, 21600);
}

/**
 * Driving minutes from origin to destination via the Routes API. Successful
 * results are cached; on failure returns defaultTravelMinutes without caching
 * so the next run retries.
 */
function getCachedTravelTime_(origin, destination) {
  var routeId = redactIdentifier_(origin + '|' + destination);
  var cacheKey = 'travel2_' + hashString_(origin + '|' + destination);
  if (travelRunMemo_.hasOwnProperty(cacheKey)) return travelRunMemo_[cacheKey];

  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);
  if (cached) {
    Logger.log('CalBlock: Cache hit for travel route ' + routeId);
    travelRunMemo_[cacheKey] = parseInt(cached, 10);
    return travelRunMemo_[cacheKey];
  }

  var result = callRoutesApi_(origin, destination);
  if (result.minutes === null) {
    Logger.log('CalBlock: Routes API failed for route ' + routeId + ' (' + result.error + ') — using default');
    travelRunMemo_[cacheKey] = CONFIG.defaultTravelMinutes;
    return CONFIG.defaultTravelMinutes;
  }

  Logger.log('CalBlock: Routes API returned ' + result.minutes + ' min for route ' + routeId);
  cache.put(cacheKey, String(result.minutes), mapsCacheSeconds_());
  travelRunMemo_[cacheKey] = result.minutes;
  return result.minutes;
}

/**
 * Low-level Routes API call. Returns { minutes: number|null, error: string|null }.
 */
function callRoutesApi_(origin, destination) {
  try {
    var response = UrlFetchApp.fetch('https://routes.googleapis.com/directions/v2:computeRoutes', {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'X-Goog-Api-Key': CONFIG.mapsApiKey,
        'X-Goog-FieldMask': 'routes.duration,routes.staticDuration',
      },
      payload: JSON.stringify({
        origin: { address: origin },
        destination: { address: destination },
        travelMode: 'DRIVE',
        routingPreference: 'TRAFFIC_AWARE_OPTIMAL',
        trafficModel: 'PESSIMISTIC',
      }),
      muteHttpExceptions: true,
    });
    var data = JSON.parse(response.getContentText() || '{}');

    if (data.error) {
      return {
        minutes: null,
        error: (data.error.status || response.getResponseCode()) + ': ' + data.error.message,
      };
    }
    if (!data.routes || data.routes.length === 0) {
      return { minutes: null, error: 'no route found' };
    }
    // duration includes traffic; staticDuration is the no-traffic estimate
    var route = data.routes[0];
    var durationStr = route.duration || route.staticDuration;
    var seconds = parseInt(String(durationStr).replace(/s$/, ''), 10);
    if (isNaN(seconds)) {
      return { minutes: null, error: 'unparseable duration: ' + durationStr };
    }
    return { minutes: Math.ceil(seconds / 60), error: null };
  } catch (e) {
    return { minutes: null, error: e.message };
  }
}

// ---------------------------------------------------------------------------
// ADVANCED CALENDAR SERVICE — Fetch events with full API fields
// ---------------------------------------------------------------------------

/**
 * Fetch events from a calendar using the Advanced Calendar Service (Calendar API v3).
 * This gives us access to fields not available in the basic CalendarApp, including:
 * - transparency ('transparent' = free, 'opaque' = busy)
 * - location
 * - full attendee details with response status
 *
 * Requires the Advanced Calendar Service to be enabled in the Apps Script project:
 *   Services → Calendar API → Add
 *
 * Returns an array of raw event objects from the API.
 */
function fetchPersonalEventsAdvanced_(calendarId, startDate, endDate) {
  var allEvents = [];
  var pageToken = null;

  do {
    var options = {
      timeMin: startDate.toISOString(),
      timeMax: endDate.toISOString(),
      singleEvents: true,        // Expand recurring events into instances
      orderBy: 'startTime',
      maxResults: 250,
    };
    if (pageToken) {
      options.pageToken = pageToken;
    }

    var response = withCalendarReadRetry_(function () {
      return Calendar.Events.list(calendarId, options);
    });

    if (response.items) {
      allEvents = allEvents.concat(response.items);
    }

    pageToken = response.nextPageToken;
  } while (pageToken);

  return allEvents;
}

// ---------------------------------------------------------------------------
// HELPER FUNCTIONS
// ---------------------------------------------------------------------------

/**
 * Get the effective physical address for an event.
 * - For regular work events: checks the visible location field
 * - For [CalBlock] blocks (synced personal events): checks the hidden
 *   'physicalAddress' tag (location is not set on the visible event to
 *   preserve privacy — the block just shows "Busy")
 *
 * Returns the address string if it's a valid physical address, or null if not.
 */
function getEffectiveAddress_(event) {
  // First check the visible location field
  var loc = withCalendarReadRetry_(function () {
    return event.getLocation();
  });
  if (loc && loc.trim().length > 0 && isPhysicalAddress_(loc.trim())) {
    return loc.trim();
  }

  // For CalBlock blocks, check the hidden tag
  var taggedAddress = withCalendarReadRetry_(function () {
    return event.getTag('physicalAddress');
  });
  if (taggedAddress && taggedAddress.trim().length > 0) {
    // Stored after a heuristic check only — confirm with Maps here
    if (isPhysicalAddress_(taggedAddress.trim())) {
      return taggedAddress.trim();
    }
    Logger.log(
      'CalBlock: Ignoring non-physical location for travel: ' +
        redactIdentifier_(taggedAddress.trim())
    );
  }

  return null;
}

/**
 * Get all events in a range that are managed by CalBlock (identified by tag).
 */
function getTaggedEvents_(calendar, tagPrefix, startDate, endDate) {
  var allEvents = withCalendarReadRetry_(function () {
    return calendar.getEvents(startDate, endDate);
  });
  return allEvents.filter(function (event) {
    return isTaggedEvent_(event, tagPrefix);
  });
}

/**
 * Check if an event is managed by CalBlock.
 */
function isTaggedEvent_(event, tagPrefix) {
  var managedBy = withCalendarReadRetry_(function () {
    return event.getTag('managedBy');
  });
  if (managedBy === tagPrefix) return true;

  // Fallback: check description for tag prefix
  var desc = withCalendarReadRetry_(function () {
    return event.getDescription();
  }) || '';
  return desc.indexOf(tagPrefix) === 0;
}

/**
 * Determine if a location string is a real physical address (not a URL,
 * video call link, or generic label like "Office" or "TBD").
 *
 * Uses a two-layer approach:
 *   1. Heuristic reject — instantly filter out obvious non-addresses
 *   2. Google Maps Geocoding API — confirm the location resolves to a
 *      physical place (street address, establishment, point of interest)
 *
 * Results are cached to avoid redundant API calls.
 */
function isPhysicalAddress_(location) {
  // --- Layer 1: Heuristic reject ---
  if (!looksLikeAddress_(location)) return false;

  // --- Layer 2: Google Maps Geocoding API validation ---
  if (!CONFIG.mapsApiKey) return false;
  return isGeocodableAddress_(location);
}

/**
 * Cheap heuristic check (no API calls): rejects empty strings, URLs, video
 * call links, phone numbers and generic labels like "Zoom" or "TBD".
 */
function looksLikeAddress_(location) {
  if (!location) return false;
  var loc = location.toLowerCase().trim();

  // Reject URLs and video call links
  if (/^https?:\/\//.test(loc)) return false;
  if (/^meet\.google\.com/.test(loc)) return false;
  if (/^zoom\.us/.test(loc)) return false;
  if (/^teams\.microsoft\.com/.test(loc)) return false;

  // Reject known virtual / non-place keywords (exact match or starts with)
  var rejectExact = [
    'zoom', 'google meet', 'microsoft teams', 'teams', 'webex', 'slack',
    'slack huddle', 'skype', 'facetime', 'discord', 'phone', 'call',
    'online', 'virtual', 'remote', 'wfh', 'work from home', 'home office',
    'tbd', 'tba', 'tbc', 'n/a', 'none', 'anywhere',
  ];
  if (rejectExact.indexOf(loc) !== -1) return false;

  // Reject if it looks like a phone number (digits, spaces, dashes, plus, parens)
  if (/^[\d\s\-\+\(\)]{7,}$/.test(loc)) return false;

  // Reject very short generic strings (1-3 chars) — unlikely to be addresses
  if (loc.length <= 3) return false;

  return true;
}

/** Raw Geocoding API call; returns the parsed JSON response. */
function callGeocodeApi_(location) {
  var url =
    'https://maps.googleapis.com/maps/api/geocode/json' +
    '?address=' + encodeURIComponent(location) +
    '&key=' + CONFIG.mapsApiKey;
  return JSON.parse(UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText());
}

/**
 * Use the Google Maps Geocoding API to check if a location string resolves
 * to a physical place. Returns true only if the result type indicates a
 * real-world location you could drive to.
 *
 * Definitive answers are cached for mapsCacheDurationHours. API failures
 * (bad key, quota, network) THROW instead of returning false: the travel
 * sync then records an error and skips orphan cleanup, rather than treating
 * every address as non-physical and deleting all travel blocks.
 */
function isGeocodableAddress_(location) {
  var cacheKey = 'geo2_' + hashString_(location.toLowerCase().trim());
  if (geocodeRunMemo_.hasOwnProperty(cacheKey)) {
    var memo = geocodeRunMemo_[cacheKey];
    if (memo instanceof Error) throw memo;
    return memo;
  }

  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);
  if (cached !== null) {
    geocodeRunMemo_[cacheKey] = cached === 'true';
    return geocodeRunMemo_[cacheKey];
  }

  var data;
  try {
    data = callGeocodeApi_(location);
  } catch (e) {
    data = { status: 'FETCH_ERROR', error_message: e.message };
  }

  if (data.status !== 'OK' && data.status !== 'ZERO_RESULTS') {
    var err = new Error(
      'Geocoding API ' + data.status + (data.error_message ? ': ' + data.error_message : '')
    );
    Logger.log('CalBlock: Geocode ' + redactIdentifier_(location) + ' failed — ' + err.message);
    geocodeRunMemo_[cacheKey] = err;
    throw err;
  }

  var isPhysical = false;
  var types = [];
  if (data.results && data.results.length > 0) {
    var result = data.results[0];
    types = result.types || [];

    // These result types indicate a real physical place
    var physicalTypes = [
      'street_address',    // "123 Collins St, Melbourne"
      'premise',           // A named building or complex
      'subpremise',        // A unit/suite within a building
      'establishment',     // A business / named place
      'point_of_interest', // A landmark or POI
      'route',             // A street name (partial address)
      'intersection',      // A street intersection
      'airport',           // An airport
      'park',              // A park
      'train_station',     // A station
      'transit_station',   // A transit hub
      'bus_station',       // A bus station
    ];

    for (var i = 0; i < types.length; i++) {
      if (physicalTypes.indexOf(types[i]) !== -1) {
        isPhysical = true;
        break;
      }
    }

    // Also accept ROOFTOP / RANGE_INTERPOLATED — precise street-level geocoding
    if (!isPhysical && result.geometry) {
      var locationType = result.geometry.location_type;
      if (locationType === 'ROOFTOP' || locationType === 'RANGE_INTERPOLATED') {
        isPhysical = true;
      }
    }
  }

  Logger.log(
    'CalBlock: Geocode ' +
      redactIdentifier_(location) +
      ' → ' +
      (isPhysical ? 'PHYSICAL' : 'NOT PHYSICAL') +
      ' (status: ' + data.status + ', types: ' + types.join(', ') + ')'
  );
  cache.put(cacheKey, String(isPhysical), mapsCacheSeconds_());
  geocodeRunMemo_[cacheKey] = isPhysical;
  return isPhysical;
}

/**
 * Extract an embedded ID from an event description.
 * Descriptions contain fallback IDs in the format [key:value] because
 * CalendarApp.getTag() can be unreliable across script executions.
 * e.g. extractIdFromDescription_("[CalBlock]...\n[sourceId:abc123]", "sourceId") → "abc123"
 */
function extractIdFromDescription_(description, keyName) {
  if (!description) return null;
  var pattern = new RegExp('\\[' + keyName + ':([^\\]]+)\\]');
  var match = description.match(pattern);
  return match ? match[1] : null;
}

/**
 * Normalize a Google Calendar event ID for consistent matching.
 * CalendarApp.getId() returns IDs in inconsistent formats:
 *   - "abc123" (short form)
 *   - "abc123@google.com" (with domain suffix)
 *   - "abc123_20260325T060000Z" (recurring instance with timestamp)
 * We strip the @domain suffix to get a stable base ID.
 */
function normalizeEventId_(eventId) {
  if (!eventId) return '';
  return eventId.replace(/@.*$/, '');
}

/**
 * Normalize an address string for comparison (e.g. checking if event is at home).
 * Lowercases, strips extra whitespace, removes common punctuation.
 */
function normalizeAddress_(address) {
  if (!address) return '';
  return address
    .toLowerCase()
    .replace(/[,.\-\/\\]/g, ' ')   // Replace punctuation with spaces
    .replace(/\s+/g, ' ')          // Collapse multiple spaces
    .trim();
}

/**
 * Create a hash of a CalendarApp event's time, status, and location for change detection.
 */
function hashEventCalApp_(event) {
  var isAllDay = withCalendarReadRetry_(function () {
    return event.isAllDayEvent();
  });
  var startTime = null;
  var endTime = null;
  var allDayStartDate = null;
  if (isAllDay) {
    allDayStartDate = withCalendarReadRetry_(function () {
      return event.getAllDayStartDate();
    });
  } else {
    startTime = withCalendarReadRetry_(function () {
      return event.getStartTime();
    });
    endTime = withCalendarReadRetry_(function () {
      return event.getEndTime();
    });
  }
  var myStatus = withCalendarReadRetry_(function () {
    return event.getMyStatus();
  });
  var location = withCalendarReadRetry_(function () {
    return event.getLocation();
  });
  return hashEventValues_(isAllDay, startTime, endTime, allDayStartDate, myStatus, location);
}

function hashEventValues_(isAllDay, startTime, endTime, allDayStartDate, myStatus, location) {
  var str;
  if (isAllDay) {
    str = 'allday|' + allDayStartDate.getTime();
  } else {
    str = startTime.getTime() + '|' + endTime.getTime();
  }
  str += '|' + (myStatus || 'owner');
  str += '|' + (location || '');
  return hashString_(str);
}

/**
 * Simple string hash (djb2).
 */
function hashString_(str) {
  var hash = 5381;
  for (var i = 0; i < str.length; i++) {
    hash = (hash * 33) ^ str.charCodeAt(i);
  }
  return (hash >>> 0).toString(36);
}

/**
 * Redact an identifier or address for logs while keeping enough stability for debugging.
 */
function redactIdentifier_(value) {
  if (!value) return 'unknown';
  return hashString_(String(value)).substring(0, 8);
}

// ---------------------------------------------------------------------------
// RATE LIMIT HANDLING — Retry with exponential backoff
// ---------------------------------------------------------------------------

function calendarErrorMessage_(e) {
  if (!e) return 'Unknown error';
  return e.message || String(e);
}

function isCalendarRateLimitError_(e) {
  var message = calendarErrorMessage_(e);
  return (
    message.indexOf('too many calendars or calendar events') !== -1 ||
    message.indexOf('Rate Limit Exceeded') !== -1 ||
    message.indexOf('Calendar usage limits exceeded') !== -1
  );
}

function isCalendarTransientError_(e) {
  var message = calendarErrorMessage_(e).toLowerCase();
  return (
    message.indexOf('service unavailable') !== -1 ||
    message.indexOf('temporarily unavailable') !== -1 ||
    message.indexOf('server error') !== -1 ||
    message.indexOf('backend error') !== -1 ||
    message.indexOf('internal error') !== -1
  );
}

function isCalendarRetriableError_(e) {
  return isCalendarRateLimitError_(e) || isCalendarTransientError_(e);
}

/**
 * Retry Calendar reads on transient Google service failures. Reads do not use
 * the write throttle on success, otherwise normal sync runs become too slow.
 */
function withCalendarReadRetry_(fn, maxRetries) {
  maxRetries = maxRetries || 3;
  var baseDelay = 1000; // 1 second

  for (var attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      return fn();
    } catch (e) {
      if (isCalendarRetriableError_(e) && attempt < maxRetries) {
        if (isCalendarRateLimitError_(e)) {
          escalateThrottle_();
        }
        var delay = baseDelay * Math.pow(2, attempt); // 1s, 2s, 4s
        Logger.log(
          'CalBlock: Calendar read failed (' +
            calendarErrorMessage_(e) +
            ') — retrying in ' +
            delay / 1000 +
            's (attempt ' +
            (attempt + 1) +
            '/' +
            maxRetries +
            ')'
        );
        Utilities.sleep(delay);
      } else {
        throw e;
      }
    }
  }
}

/**
 * Wrap a Calendar API write with retry logic for Google's rate limit and
 * transient service-unavailable errors.
 * Google Calendar returns "You have been creating or deleting too many
 * calendars or calendar events in a short time" when the quota is exceeded.
 *
 * Retries up to maxRetries times with exponential backoff (5s, 10s, 20s, 40s, 80s).
 * Uses the adaptive throttle system to pace consecutive writes — the inter-call
 * delay escalates automatically when rate limits are hit, slowing down ALL
 * subsequent Calendar API calls for the remainder of the execution.
 *
 * @param {Function} fn - A zero-argument function that performs the API call
 *   and returns the result (e.g., the created CalendarEvent).
 * @param {number} [maxRetries=5] - Maximum number of retry attempts.
 * @return {*} The return value of fn().
 * @throws {Error} The original error if all retries are exhausted.
 */
function withCalendarRetry_(fn, maxRetries) {
  maxRetries = maxRetries || 5;
  var baseDelay = 5000; // 5 seconds

  for (var attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      var result = fn();
      calendarThrottle_();
      return result;
    } catch (e) {
      var isRateLimit = isCalendarRateLimitError_(e);
      var isRetriable = isRateLimit || isCalendarTransientError_(e);

      if (isRetriable && attempt < maxRetries) {
        if (isRateLimit) {
          escalateThrottle_();
        }
        var delay = baseDelay * Math.pow(2, attempt); // 5s, 10s, 20s, 40s, 80s
        Logger.log(
          'CalBlock: Calendar write failed (' +
            calendarErrorMessage_(e) +
            ') — retrying in ' +
            delay / 1000 +
            's (attempt ' +
            (attempt + 1) +
            '/' +
            maxRetries +
            ')'
        );
        Utilities.sleep(delay);
      } else {
        throw e; // Not a rate limit error, or retries exhausted
      }
    }
  }
}

// ---------------------------------------------------------------------------
// TRIGGER MANAGEMENT
// ---------------------------------------------------------------------------

/**
 * Run this once to set up the 10-minute trigger.
 * Execute manually from the Apps Script editor: Run → setupTriggers
 */
function setupTriggers() {
  // Remove any existing CalBlock triggers to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'syncAll') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Create 10-minute trigger
  ScriptApp.newTrigger('syncAll').timeBased().everyMinutes(10).create();

  Logger.log('CalBlock: Trigger set — syncAll will run every 10 minutes');
}

/**
 * Run this to remove all CalBlock triggers (pause the sync).
 */
function removeTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'syncAll') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  Logger.log('CalBlock: All triggers removed — sync is paused');
}

// ---------------------------------------------------------------------------
// MANUAL UTILITIES
// ---------------------------------------------------------------------------

/**
 * Run a sync immediately (for testing).
 */
function runSyncNow() {
  syncAll();
}

/**
 * Diagnose Maps setup: calls the Geocoding and Routes APIs directly (no cache)
 * and logs Google's raw status / error message.
 * Edit TEST_ADDRESS if you like, then Run → testMapsApi.
 */
function testMapsApi() {
  var TEST_ADDRESS = 'Federation Square, Melbourne VIC 3000';
  var geo = callGeocodeApi_(TEST_ADDRESS);
  Logger.log(
    'Geocoding API: status=' + geo.status +
      (geo.error_message ? ' error=' + geo.error_message : '') +
      (geo.results && geo.results[0]
        ? ' types=' + (geo.results[0].types || []).join(',') +
          ' location_type=' + (geo.results[0].geometry || {}).location_type
        : '')
  );
  var route = callRoutesApi_(CONFIG.homeAddress, TEST_ADDRESS);
  Logger.log(
    'Routes API: ' +
      (route.minutes !== null ? 'status=OK duration=' + route.minutes + ' min' : 'FAILED error=' + route.error)
  );
}

/**
 * View the last sync stats (check Logs after running).
 */
function viewLastSyncStats() {
  var lastSync = PropertiesService.getScriptProperties().getProperty('lastSync');
  if (lastSync) {
    Logger.log('Last sync: ' + lastSync);
  } else {
    Logger.log('No sync has run yet.');
  }
}

/**
 * DANGER: Delete ALL CalBlock-managed events from work calendar.
 * Also cleans up legacy [CalSync] tagged events from before the rename.
 * Use this to clean up if something goes wrong or to remove duplicates.
 */
function purgeAllCalBlockEvents() {
  var workCal = withCalendarReadRetry_(function () {
    return CalendarApp.getCalendarById(CONFIG.workCalendarId);
  });
  var now = new Date();
  var endDate = new Date(now.getTime() + CONFIG.syncWindowDays * 24 * 60 * 60 * 1000);
  var allEvents = withCalendarReadRetry_(function () {
    return workCal.getEvents(now, endDate);
  });

  var deleted = 0;
  allEvents.forEach(function (event) {
    try {
      var shouldDelete = false;

      // Check current tags
      if (
        isTaggedEvent_(event, CONFIG.syncTagPrefix) ||
        isTaggedEvent_(event, CONFIG.travelTagPrefix)
      ) {
        shouldDelete = true;
      }

      // Also check legacy [CalSync] tags from before rename
      if (
        isTaggedEvent_(event, '[CalSync]') ||
        isTaggedEvent_(event, '[Travel]')
      ) {
        shouldDelete = true;
      }

      if (shouldDelete) {
        withCalendarRetry_(function () {
          event.deleteEvent();
        });
        deleted++;
      }
    } catch (e) {
      Logger.log('CalBlock: Skipped event during purge because Calendar failed: ' + calendarErrorMessage_(e));
    }
  });

  Logger.log('CalBlock: Purged ' + deleted + ' managed events (including legacy [CalSync] events)');
}
