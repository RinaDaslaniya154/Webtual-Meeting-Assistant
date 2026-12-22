const axios = require('axios');
const { GoogleGenerativeAI } = require('@google/generative-ai');
const graphService = require('./graphService');
require('dotenv').config();

class MeetingBrain {
  constructor() {
    this.azureEndpoint = (process.env.AZURE_OPENAI_ENDPOINT || '').replace(/\/+$/, '').trim();
    this.azureKey = (process.env.AZURE_OPENAI_KEY || '').trim();
    this.azureDeployment = (process.env.AZURE_OPENAI_DEPLOYMENT || 'gpt-4.1-mini').trim();
    this.azureApiVersion = (process.env.AZURE_OPENAI_API_VERSION || '2024-10-21').trim();
    this.isAzureOpenAI = Boolean(this.azureEndpoint && this.azureKey && this.azureDeployment);

    this.geminiKey = (process.env.GEMINI_API_KEY || '').trim();
    this.isGemini = Boolean(this.geminiKey && (this.geminiKey.startsWith('AQ.') || this.geminiKey.startsWith('AIza')));

    if (this.isAzureOpenAI) {
      this.modelName = this.azureDeployment;
      console.log(`✅ Azure OpenAI (${this.azureDeployment}) Connected for Webtual Meeting Assistant`);
    } else if (this.isGemini) {
      this.genAI = new GoogleGenerativeAI(this.geminiKey);
      this.modelName = 'gemini-3.1-flash-lite';
      console.log('✅ Gemini AI Connected for Webtual Meeting Assistant');
    } else {
      console.log('ℹ️ AI key not set — running Built-in Smart Meeting Rule Engine');
    }
    this.sessions = new Map();
  }

  _normalizeSchema(schema) {
    if (!schema || typeof schema !== 'object') return schema;
    const copy = { ...schema };
    if (typeof copy.type === 'string') copy.type = copy.type.toLowerCase();
    if (copy.properties) {
      copy.properties = Object.fromEntries(
        Object.entries(copy.properties).map(([k, v]) => [k, this._normalizeSchema(v)])
      );
    }
    if (copy.items) copy.items = this._normalizeSchema(copy.items);
    return copy;
  }

  _getOpenAITools() {
    const decls = this.getTools()[0]?.functionDeclarations || [];
    return decls.map((fn) => ({
      type: 'function',
      function: {
        name: fn.name,
        description: fn.description,
        parameters: this._normalizeSchema(fn.parameters),
      },
    }));
  }

  async _callAzureOpenAI(messages, options = {}) {
    const url = `${this.azureEndpoint}/openai/deployments/${encodeURIComponent(this.azureDeployment)}/chat/completions?api-version=${encodeURIComponent(this.azureApiVersion)}`;
    const payload = { messages, temperature: options.temperature ?? 0.2 };
    if (options.tools) {
      payload.tools = options.tools;
      payload.tool_choice = 'auto';
    }
    if (options.response_format) payload.response_format = options.response_format;
    const res = await axios.post(url, payload, {
      headers: {
        'Content-Type': 'application/json',
        'api-key': this.azureKey,
      },
      timeout: options.timeout || 15000,
    });
    return res.data?.choices?.[0]?.message || null;
  }

  getTools() {
    return [
      {
        functionDeclarations: [
          {
            name: 'get_my_team',
            description: 'List all employees reporting under the logged-in user in the organization hierarchy.',
            parameters: { type: 'OBJECT', properties: {} },
          },
          {
            name: 'get_my_schedule',
            description: 'Get the CEO or logged-in user schedule/meetings for today, tomorrow, or a specific YYYY-MM-DD date.',
            parameters: {
              type: 'OBJECT',
              properties: {
                date: { type: 'STRING', description: 'Date like "today", "tomorrow", or "YYYY-MM-DD"' },
              },
            },
          },
          {
            name: 'check_employee_schedule',
            description: 'Check a specific employee meetings and busy times for today, tomorrow, or a YYYY-MM-DD date.',
            parameters: {
              type: 'OBJECT',
              properties: {
                employeeName: { type: 'STRING', description: 'Employee name or email (e.g. "Rina", "Bhargav")' },
                date: { type: 'STRING', description: 'Date like "today", "tomorrow", or "YYYY-MM-DD"' },
              },
              required: ['employeeName'],
            },
          },
          {
            name: 'find_common_free_slots',
            description: 'Find common free time slots for one or more employees, or for the logged-in user themselves when they ask for their own free slots ("for me", "for mine", "my free slots", "when am I free").',
            parameters: {
              type: 'OBJECT',
              properties: {
                employees: {
                  type: 'ARRAY',
                  items: { type: 'STRING' },
                  description: 'List of employee names or emails (e.g. ["Rina", "Bhargav"]). If checking only the logged-in user, pass ["me"] or their email.',
                },
                date: { type: 'STRING', description: 'Date like "today", "tomorrow", or "YYYY-MM-DD"' },
                durationMinutes: { type: 'NUMBER', description: 'Meeting duration in minutes (default 30)' },
              },
              required: ['employees'],
            },
          },
          {
            name: 'book_teams_meeting',
            description: 'Book a Microsoft Teams meeting with one or more employees on a specific date and time.',
            parameters: {
              type: 'OBJECT',
              properties: {
                employees: {
                  type: 'ARRAY',
                  items: { type: 'STRING' },
                  description: 'Employee names or emails to invite',
                },
                subject: { type: 'STRING', description: 'Meeting title/topic' },
                date: { type: 'STRING', description: 'Date like "today", "tomorrow", or "YYYY-MM-DD"' },
                startTime24: { type: 'STRING', description: 'Start time in 24-hour HH:MM IST format (e.g. "16:00" for 4 PM)' },
                durationMinutes: { type: 'NUMBER', description: 'Duration in minutes (default 30)' },
              },
              required: ['employees', 'subject', 'startTime24'],
            },
          },
          {
            name: 'cancel_meeting',
            description: 'Cancel or remove one meeting (by subject, time like "3:30 PM", or ID) OR cancel all meetings on a date (set cancelAll=true when user says "remove all today meetings").',
            parameters: {
              type: 'OBJECT',
              properties: {
                subjectOrId: { type: 'STRING', description: 'Meeting subject, start time (e.g. "3:30 PM"), event ID, or "all"' },
                cancelAll: { type: 'BOOLEAN', description: 'Set true when user asks to cancel/remove ALL meetings on the date' },
                date: { type: 'STRING', description: 'Date like "today", "tomorrow", or "YYYY-MM-DD"' },
              },
              required: ['subjectOrId'],
            },
          },
          {
            name: 'reschedule_meeting',
            description: 'Move or reschedule one existing meeting OR all meetings on a date (set moveAll=true when user says "all meetings move to tomorrow") to a new date and/or time.',
            parameters: {
              type: 'OBJECT',
              properties: {
                subjectOrTime: { type: 'STRING', description: 'Existing meeting subject, time like "3 PM", or "all" when moveAll is true' },
                moveAll: { type: 'BOOLEAN', description: 'Set true when user asks to move ALL meetings from fromDate to newDate' },
                fromDate: { type: 'STRING', description: 'Original date like "today", "tomorrow", or "YYYY-MM-DD"' },
                newDate: { type: 'STRING', description: 'New target date like "today", "tomorrow", or "YYYY-MM-DD"' },
                newStartTime24: { type: 'STRING', description: 'New start time in 24-hour HH:MM IST format (optional when moveAll=true, keeps each meeting original time)' },
                durationMinutes: { type: 'NUMBER', description: 'Optional new duration in minutes' },
              },
              required: ['newDate'],
            },
          },
          {
            name: 'update_meeting_attendees',
            description: 'Add or remove attendees/participants on an existing meeting without cancelling or rescheduling it.',
            parameters: {
              type: 'OBJECT',
              properties: {
                subjectOrTime: { type: 'STRING', description: 'Existing meeting subject (e.g. "standup") OR time like "4 PM"' },
                date: { type: 'STRING', description: 'Date like "today", "tomorrow", or "YYYY-MM-DD"' },
                addNamesOrEmails: {
                  type: 'ARRAY',
                  items: { type: 'STRING' },
                  description: 'Employee names or emails to add to the meeting',
                },
                removeNamesOrEmails: {
                  type: 'ARRAY',
                  items: { type: 'STRING' },
                  description: 'Employee names or emails to remove from the meeting',
                },
              },
              required: ['subjectOrTime'],
            },
          },
          {
            name: 'get_working_hours',
            description: 'Get the live Outlook working hours and time zone for one or more employees (or the logged-in user). Use this whenever the user asks about someone\'s working hours, office hours, shift timings, or time zone.',
            parameters: {
              type: 'OBJECT',
              properties: {
                employees: {
                  type: 'ARRAY',
                  items: { type: 'STRING' },
                  description: 'List of employee names or emails (e.g. ["Rina Patel", "Gaurav Vaniya"]).',
                },
              },
              required: ['employees'],
            },
          },
          {
            name: 'get_team_availability',
            description: 'Get live team availability and leave/off-day summary for today (who is Available, In Meeting, On Leave/Off-day, or Off-hours). Use when user asks "team availability", "who is on leave today", "who is available", or "<manager> team availability".',
            parameters: {
              type: 'OBJECT',
              properties: {
                teamOwner: {
                  type: 'STRING',
                  description: 'Optional manager/lead name if user asks for a specific team (e.g. "Bhargav", "Avani"). Leave empty for logged-in user team.',
                },
                filter: {
                  type: 'STRING',
                  description: 'Default active filter pill: "leave" if user asks who is on leave/off, "available" if asking who is free/available, "busy" if asking who is in meetings, otherwise "all".',
                },
              },
            },
          },
          {
            name: 'summarize_last_meeting',
            description: 'Get details summary of the user most recently completed meeting (topic, time, organizer, attendees, agenda/notes).',
            parameters: { type: 'OBJECT', properties: {} },
          },
        ],
      },
    ];
  }

  _buildIstRange(dateInput, startTime24 = '11:00', durationMinutes = 30) {
    const dateStr = graphService.resolveDateInput(dateInput);
    const [hh, mm] = String(startTime24 || '11:00').split(':').map((n) => parseInt(n, 10) || 0);
    const pad = (n) => String(n).padStart(2, '0');
    const startLocal = `${dateStr}T${pad(hh)}:${pad(mm)}:00+05:30`;
    const startMs = new Date(startLocal).getTime();
    const endMs = startMs + (durationMinutes || 30) * 60 * 1000;
    return {
      dateStr,
      startIso: new Date(startMs).toISOString(),
      endIso: new Date(endMs).toISOString(),
    };
  }

  async executeTool(fnName, args = {}, organizerEmail, tz) {
    if (fnName === 'get_my_team') {
      const team = await graphService.getSubordinates(organizerEmail);
      if (!team.length) {
        return { reply: `👥 No employees report under **${organizerEmail}** in the hierarchy. You can manage your own calendar.` };
      }
      const list = team.map((t) => `• **${t.displayName}** (${t.jobTitle}) — \`${t.mail}\``).join('\n');
      return { reply: `👥 **Employees Under You (${team.length}):**\n${list}` };
    }

    if (fnName === 'get_my_schedule') {
      const dateInput = args.date || 'today';
      const data = await graphService.getUserMeetings(organizerEmail, dateInput, tz);
      const label = dateInput.toLowerCase() === 'tomorrow' ? 'Tomorrow' : (dateInput.toLowerCase() === 'today' ? 'Today' : data.date);
      if (!data.events.length) {
        return { reply: `📅 You have **no meetings** scheduled for **${label}** (${data.date}). You are completely free!`, cards: [] };
      }
      return {
        reply: `📅 **Your Schedule for ${label} (${data.events.length} Meeting${data.events.length > 1 ? 's' : ''})**`,
        cards: data.events,
      };
    }

    if (fnName === 'check_employee_schedule') {
      const resolved = await graphService.resolveEmployeeEmails([args.employeeName]);
      if (!resolved.length) {
        return { reply: `🔍 Could not find any employee matching **"${args.employeeName}"**.` };
      }
      const emp = resolved[0];
      const access = await graphService.checkHierarchyAccess(organizerEmail, [emp]);
      if (!access.allowed) {
        return {
          reply: `🔒 **Access Denied (Hierarchy Policy):** You can only view schedules for yourself or employees under you. **${emp.displayName}** does not report under you.`,
        };
      }
      const [sched, free] = await Promise.all([
        graphService.getUserMeetings(emp.mail, args.date || 'today', tz),
        graphService.findCommonFreeSlots([emp.mail], args.date || 'today', 30, organizerEmail, false, tz),
      ]);
      const busyText = sched.events.length
        ? sched.events.map((e) => `• **${e.timeLabel}:** ${e.subject}`).join('\n')
        : '• *No meetings scheduled (Completely free!)*';
      return {
        reply: `👤 **${emp.displayName}'s Schedule (${sched.date}):**\n${busyText}\n\n✅ **Available Free Slots (Click to book):**`,
        slots: free.freeSlots.map((s) => ({ ...s, attendees: [emp.mail], attendeeNames: [emp.displayName] })),
      };
    }

    if (fnName === 'get_team_availability') {
      const data = await graphService.getTeamAvailability(organizerEmail, {
        teamOwnerName: args.teamOwner || '',
        tz,
      });
      const defaultFilter = ['all', 'available', 'busy', 'leave'].includes(String(args.filter || '').toLowerCase())
        ? String(args.filter).toLowerCase()
        : 'all';
      return {
        reply: `👥 **${data.scopeLabel} Availability — Today (${data.date})**`,
        teamAvailability: { ...data, defaultFilter },
      };
    }

    if (fnName === 'get_working_hours') {
      const rawEmps = (args.employees || []).map((s) => String(s || '').trim()).filter(Boolean);
      const normalizedEmps = !rawEmps.length || rawEmps.every((s) => /^(me|mine|myself|self)$/i.test(s))
        ? [organizerEmail]
        : rawEmps.map((s) => (/^(me|mine|myself|self)$/i.test(s) ? organizerEmail : s));
      const resolved = await graphService.resolveEmployeeEmails(normalizedEmps);
      if (!resolved.length) {
        return { reply: `🔍 Please specify valid employee names (e.g., Rina Patel, Gaurav Vaniya).` };
      }
      const emails = resolved.map((r) => r.mail);
      const res = await graphService.findCommonFreeSlots(emails, 'today', 15, organizerEmail, false, tz);
      const infoList = res.workingHoursInfo || [];
      if (!infoList.length) {
        return { reply: `🕒 No Outlook working hours configured for **${resolved.map((r) => r.displayName).join(', ')}**.` };
      }
      const lines = infoList.map((w) => {
        const emp = resolved.find((r) => r.mail.toLowerCase() === String(w.user || '').toLowerCase());
        const name = emp ? emp.displayName : w.user;
        return `• **${name}:** ${w.startTime} – ${w.endTime} (${w.tzLabel}, ${w.timeZone})${w.isWorkingDay ? '' : ' — *Off-day today*'}`;
      });
      return { reply: `🕒 **Outlook Working Hours:**\n${lines.join('\n')}` };
    }

    if (fnName === 'find_common_free_slots') {
      const rawEmps = (args.employees || []).map((s) => String(s || '').trim()).filter(Boolean);
      const wantsSelfOnly = !rawEmps.length || rawEmps.every((s) => /^(me|mine|myself|self)$/i.test(s));
      const normalizedEmps = wantsSelfOnly
        ? [organizerEmail]
        : rawEmps.map((s) => (/^(me|mine|myself|self)$/i.test(s) ? organizerEmail : s));
      const resolved = await graphService.resolveEmployeeEmails(normalizedEmps);
      if (!resolved.length) {
        return { reply: `🔍 Please specify valid employee names (e.g., Rina, Bhargav, Amit).` };
      }
      const emails = resolved.map((r) => r.mail);
      const names = resolved.map((r) => r.displayName);
      const includeMe = Boolean(args.includeMe);
      let displayNames = [...names];
      let chipEmails = [...emails];
      if (includeMe && organizerEmail && !emails.some((e) => e.toLowerCase() === organizerEmail.toLowerCase())) {
        const orgRes = await graphService.resolveEmployeeEmails([organizerEmail]);
        const orgName = orgRes?.[0]?.displayName || organizerEmail.split('@')[0];
        displayNames.push(orgName);
        chipEmails.push(organizerEmail);
      }
      const res = await graphService.findCommonFreeSlots(emails, args.date || 'today', args.durationMinutes || 15, organizerEmail, includeMe, tz);
      const whSummary = (res.workingHoursInfo || [])
        .map((w) => {
          const emp = resolved.find((r) => r.mail.toLowerCase() === String(w.user || '').toLowerCase());
          const label = emp ? emp.displayName : (w.user.toLowerCase() === String(organizerEmail || '').toLowerCase() ? displayNames[displayNames.length - 1] : w.user.split('@')[0]);
          return `${label} (${w.startTime}–${w.endTime} ${w.tzLabel}${w.isWorkingDay ? '' : ', Off-day'})`;
        })
        .join(', ');
      if (!res.freeSlots.length) {
        return {
          reply: `⚠️ No common ${args.durationMinutes || 15}-min free slots found on **${res.date}** for **${displayNames.join(', ')}**.${whSummary ? `\n\n🕒 *Working Hours:* ${whSummary}` : ''}`,
        };
      }
      return {
        reply: `🟢 **Common Free Slots on ${res.date}** for **${displayNames.join(', ')}** *(Click any slot to pick time & book)*:`,
        slots: res.freeSlots.map((s) => ({
          ...s,
          attendees: emails,
          attendeeNames: names,
          chipAttendees: chipEmails,
          chipAttendeeNames: displayNames,
          includeMe,
        })),
      };
    }

    if (fnName === 'book_teams_meeting') {
      const resolved = await graphService.resolveEmployeeEmails(args.employees || []);
      if (!resolved.length) {
        return { reply: `🔍 Could not find employees matching: **${(args.employees || []).join(', ')}**.` };
      }
      const emails = resolved.map((r) => r.mail);
      const names = resolved.map((r) => r.displayName);
      const access = await graphService.checkHierarchyAccess(organizerEmail, resolved);
      if (!access.allowed) {
        return {
          reply: `🔒 **Access Denied (Hierarchy Policy):** You can only book meetings for employees reporting under you. Not authorized for: **${access.unauthorized.join(', ')}**.`,
        };
      }
      const { dateStr, startIso, endIso } = this._buildIstRange(args.date || 'today', args.startTime24 || '16:00', args.durationMinutes || 30);

      const booking = await graphService.bookTeamsMeeting({
        organizerEmail,
        attendeeEmails: emails,
        subject: args.subject || 'CEO Team Sync',
        startIso,
        endIso,
      });

      if (!booking.success && booking.conflict) {
        return {
          reply: `⚠️ **Conflict Detected!** Someone is already busy with **"${booking.conflictSubject}"** at that time on **${dateStr}**.\n\n💡 **Suggested Common Free Slots (Click to book):**`,
          slots: (booking.suggestedSlots || []).map((s) => ({
            ...s,
            attendees: emails,
            attendeeNames: names,
            suggestedSubject: args.subject || 'CEO Team Sync',
          })),
        };
      }

      const evt = booking.event;
      const orgResolved = await graphService.resolveEmployeeEmails([organizerEmail]);
      const orgObj = orgResolved[0] || { displayName: organizerEmail, mail: organizerEmail };
      return {
        reply: `✅ **Teams Meeting Booked Successfully!**\n• **Topic:** ${evt.subject}\n• **Date:** ${dateStr}\n• **Time:** ${graphService.formatTimeIst(startIso)} – ${graphService.formatTimeIst(endIso)} (IST)\n• **Attendees:** ${names.join(', ')}`,
        cards: [
          {
            id: evt.id,
            subject: evt.subject,
            organizer: orgObj.displayName,
            organizerEmail: orgObj.mail,
            attendeesCount: names.length + 1,
            attendees: resolved.map((r) => ({ name: r.displayName, email: r.mail })),
            timeLabel: `${graphService.formatTimeIst(startIso)} – ${graphService.formatTimeIst(endIso)} (IST)`,
            joinUrl: evt.joinUrl,
          },
        ],
      };
    }

    if (fnName === 'cancel_meeting') {
      const targetDate = args.date || 'today';
      const sched = await graphService.getUserMeetings(organizerEmail, targetDate);
      const targetLower = String(args.subjectOrId || '').trim().toLowerCase();
      const wantsAll = Boolean(args.cancelAll) || /^all(\s+(?:today'?s\s+)?meetings?)?$/i.test(targetLower);

      if (wantsAll) {
        const nowMs = Date.now();
        let targets = sched.events || [];
        if (/^today$/i.test(targetDate)) {
          const upcoming = targets.filter((e) => graphService.parseIstDate(e.end).getTime() > nowMs);
          if (upcoming.length) targets = upcoming;
        }
        if (!targets.length) {
          return { reply: `🔍 No meetings found on **${sched.date}** to cancel.` };
        }
        const cancelledLines = [];
        for (const m of targets) {
          await graphService.cancelMeeting(organizerEmail, m.id);
          cancelledLines.push(`• *${m.subject}* (${m.timeLabel})`);
        }
        return {
          reply: `🗑️ **Cancelled ${cancelledLines.length} Meeting(s) on ${sched.date}:**\n${cancelledLines.join('\n')}\n\nAttendees have been notified.`,
        };
      }

      const normTime = targetLower
        .replace(/^(\d{1,2})\s*(am|pm)$/i, (_, h, ap) => `${h.padStart(2, '0')}:00 ${ap.toLowerCase()}`)
        .replace(/^(\d{1,2}):(\d{2})\s*(am|pm)$/i, (_, h, m, ap) => `${h.padStart(2, '0')}:${m} ${ap.toLowerCase()}`);
      const match = sched.events.find(
        (e) =>
          e.id === args.subjectOrId ||
          e.subject.toLowerCase().includes(targetLower) ||
          (e.timeLabel || '').toLowerCase().includes(targetLower) ||
          (e.timeLabel || '').toLowerCase().includes(normTime)
      );
      if (!match) {
        return { reply: `🔍 No meeting found matching **"${args.subjectOrId}"** on **${sched.date}**.` };
      }
      await graphService.cancelMeeting(organizerEmail, match.id);
      return { reply: `🗑️ **Meeting Cancelled:** *${match.subject}* (${match.timeLabel}). Attendees have been notified.` };
    }

    if (fnName === 'reschedule_meeting') {
      const fromDate = args.fromDate || 'today';
      const sched = await graphService.getUserMeetings(organizerEmail, fromDate);
      const q = String(args.subjectOrTime || '').trim().toLowerCase();
      const wantsAll = Boolean(args.moveAll) || /^all(\s+meetings?)?$/i.test(q);

      if (wantsAll) {
        const nowMs = Date.now();
        let targets = sched.events || [];
        if (/^today$/i.test(fromDate)) {
          const upcoming = targets.filter((e) => graphService.parseIstDate(e.end).getTime() > nowMs);
          if (upcoming.length) targets = upcoming;
        }
        if (!targets.length) {
          return { reply: `🔍 No meetings found on **${sched.date}** to move.` };
        }
        const targetDateInput = args.newDate || 'tomorrow';
        const movedCards = [];
        const movedLines = [];
        for (const m of targets) {
          const sMs = graphService.parseIstDate(m.start).getTime();
          const eMs = graphService.parseIstDate(m.end).getTime();
          const origDurMin = Math.max(15, Math.round((eMs - sMs) / 60000) || 30);
          const durMin = args.durationMinutes || origDurMin;
          const origIstHHMM = new Date(sMs + 5.5 * 60 * 60 * 1000).toISOString().slice(11, 16);
          const { dateStr, startIso, endIso } = this._buildIstRange(targetDateInput, args.newStartTime24 || origIstHHMM, durMin);
          const updated = await graphService.rescheduleMeeting(organizerEmail, m.id, startIso, endIso);
          const newLabel = `${graphService.formatTimeIst(startIso)} – ${graphService.formatTimeIst(endIso)} (IST)`;
          movedLines.push(`• **${m.subject}** ➔ ${dateStr}, ${newLabel}`);
          movedCards.push({
            id: m.id,
            subject: m.subject,
            organizer: m.organizer,
            organizerEmail: m.organizerEmail,
            attendeesCount: m.attendeesCount,
            attendees: m.attendees || [],
            timeLabel: `${dateStr}, ${newLabel}`,
            joinUrl: updated.event?.joinUrl || m.joinUrl,
          });
        }
        return {
          reply: `✅ **All ${movedCards.length} Meetings Rescheduled Successfully!**\n${movedLines.join('\n')}`,
          cards: movedCards,
        };
      }

      const normTime = q.replace(/^(\d{1,2})\s*(am|pm)$/i, (_, h, ap) => `${h.padStart(2, '0')}:00 ${ap.toLowerCase()}`);
      const match = sched.events.find(
        (e) =>
          e.id === args.subjectOrTime ||
          e.subject.toLowerCase().includes(q) ||
          (e.timeLabel || '').toLowerCase().includes(q) ||
          (e.timeLabel || '').toLowerCase().includes(normTime)
      );
      if (!match) {
        return { reply: `🔍 No meeting found matching **"${args.subjectOrTime}"** on **${sched.date}**.` };
      }
      const sMs = graphService.parseIstDate(match.start).getTime();
      const eMs = graphService.parseIstDate(match.end).getTime();
      const origDurMin = Math.max(15, Math.round((eMs - sMs) / 60000) || 30);
      const durMin = args.durationMinutes || origDurMin;
      const origIstHHMM = new Date(sMs + 5.5 * 60 * 60 * 1000).toISOString().slice(11, 16);
      const { dateStr, startIso, endIso } = this._buildIstRange(args.newDate || fromDate, args.newStartTime24 || origIstHHMM, durMin);
      const updated = await graphService.rescheduleMeeting(organizerEmail, match.id, startIso, endIso);
      const newLabel = `${graphService.formatTimeIst(startIso)} – ${graphService.formatTimeIst(endIso)} (IST)`;
      return {
        reply: `✅ **Teams Meeting Rescheduled Successfully!**\n• **Topic:** ${match.subject}\n• **New Date:** ${dateStr}\n• **New Time:** ${newLabel}`,
        cards: [
          {
            id: match.id,
            subject: match.subject,
            organizer: match.organizer,
            organizerEmail: match.organizerEmail,
            attendeesCount: match.attendeesCount,
            attendees: match.attendees || [],
            timeLabel: `${dateStr}, ${newLabel}`,
            joinUrl: updated.event?.joinUrl || match.joinUrl,
          },
        ],
      };
    }

    if (fnName === 'update_meeting_attendees') {
      const targetDate = args.date || 'today';
      const sched = await graphService.getUserMeetings(organizerEmail, targetDate);
      const q = String(args.subjectOrTime || '').trim().toLowerCase();
      const normTime = q.replace(/^(\d{1,2})\s*(am|pm)$/i, (_, h, ap) => `${h.padStart(2, '0')}:00 ${ap.toLowerCase()}`);
      const match = sched.events.find(
        (e) =>
          e.id === args.subjectOrTime ||
          e.subject.toLowerCase().includes(q) ||
          (e.timeLabel || '').toLowerCase().includes(q) ||
          (e.timeLabel || '').toLowerCase().includes(normTime)
      );
      if (!match) {
        return { reply: `🔍 No meeting found matching **"${args.subjectOrTime}"** on **${sched.date}**.` };
      }

      const resolveList = async (items = []) => {
        const resolved = [];
        for (const item of items) {
          const s = String(item || '').trim();
          if (!s) continue;
          if (s.includes('@')) {
            resolved.push({ displayName: s.split('@')[0], mail: s });
          } else {
            const emps = await graphService.findEmployees(s);
            if (emps.length) resolved.push(emps[0]);
          }
        }
        return resolved;
      };

      const toAdd = await resolveList(args.addNamesOrEmails || []);
      const toRemove = await resolveList(args.removeNamesOrEmails || []);
      if (!toAdd.length && !toRemove.length) {
        return { reply: '⚠️ Could not find any matching employee name or email to add or remove.' };
      }

      const updated = await graphService.updateMeetingAttendees(
        organizerEmail,
        match.id,
        toAdd.map((r) => r.mail),
        toRemove.map((r) => r.mail)
      );
      const changes = [];
      if (toAdd.length) changes.push(`➕ **Added:** ${toAdd.map((r) => r.displayName).join(', ')}`);
      if (toRemove.length) changes.push(`➖ **Removed:** ${toRemove.map((r) => r.displayName).join(', ')}`);

      return {
        reply: `✅ **Meeting Attendees Updated!**\n• **Topic:** ${match.subject}\n• **When:** ${sched.date}, ${match.timeLabel}\n${changes.join('\n')}`,
        cards: [
          {
            id: match.id,
            subject: match.subject,
            organizer: match.organizer,
            organizerEmail: match.organizerEmail,
            attendeesCount: updated.attendees.length || match.attendeesCount,
            attendees: updated.attendees,
            timeLabel: `${sched.date}, ${match.timeLabel}`,
            joinUrl: match.joinUrl,
          },
        ],
      };
    }

    if (fnName === 'summarize_last_meeting') {
      const m = await graphService.getLastCompletedMeeting(organizerEmail);
      if (!m) {
        return { reply: `🔍 No completed meetings found in the last 7 days for **${organizerEmail}**.` };
      }
      const durMin = Math.max(15, Math.round((new Date(m.end) - new Date(m.start)) / 60000) || 30);
      const attNames = (m.attendees || []).map((a) => a.name || a.email).join(', ') || m.organizer;
      const notesLine = m.notes ? `\n• **Agenda / Notes:** ${m.notes}` : '';
      return {
        reply: `📄 **Last Meeting Summary**\n• **Topic:** ${m.subject}\n• **When:** ${m.timeLabel} (${durMin} min)\n• **Organizer:** ${m.organizer}\n• **Attendees (${m.attendeesCount}):** ${attNames}${notesLine}`,
        cards: [m],
      };
    }

    return { reply: 'How can I help you manage your meetings today?' };
  }

  async _tryLocalIntent(userMessage, organizerEmail, forceFallback = false, tz) {
    const lower = userMessage.toLowerCase();
    if (/\b(book|schedule\s+a|create|set\s+up|cancel|delete|reschedule)\b/i.test(lower)) {
      return null;
    }

    const dateRegex =
      /(after\s+\d+\s+days?|\b(?:today|tomorrow|tommorow|tomorow|tommoro|tmrw|kale|monday|tuesday|wednesday|thursday|friday|saturday|sunday)\b|\b\d{4}-\d{2}-\d{2}\b|\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b)/i;
    const dateMatch = lower.match(dateRegex)?.[0] || null;
    const normDate = dateMatch && /^(tommorow|tomorow|tommoro|tmrw|kale)$/i.test(dateMatch) ? 'tomorrow' : dateMatch;

    if (lower.includes('summarize') && lower.includes('last meeting')) {
      return await this.executeTool('summarize_last_meeting', {}, organizerEmail, tz);
    }
    if (lower.includes('team') && lower.includes('hierarchy')) {
      return await this.executeTool('get_my_team', {}, organizerEmail, tz);
    }
    if (lower.includes('free')) {
      const m = userMessage.match(/\bfree\s+(?:slots?|times?)?\s*(.*?)\s*\bfor\s+(.+?)(?:\s+(?:today|tomorrow|tommorow|tomorow|tommoro|tmrw|kale|on|after)\b|$)/i);
      const middle = (m?.[1] || '').trim();
      // If there's an unrecognized word/typo before "for" (and no valid date matched), let Gemini AI understand it!
      if (middle && !dateMatch) return null;
      const rawNames = m ? m[2] : '';
      const includeMe = /\b(me|mine|myself)\b/i.test(rawNames) || /\bwith\s+me\b/i.test(lower);
      const employees = rawNames.split(/,|\band\b|&/i).map((s) => s.trim()).filter((s) => s && !/^(me|mine|myself)$/i.test(s));
      if (!employees.length && includeMe) {
        return await this.executeTool('find_common_free_slots', { employees: [organizerEmail], date: normDate || 'today', includeMe: false }, organizerEmail, tz);
      }
      if (employees.length) {
        if (!forceFallback) {
          const resolved = await graphService.resolveEmployeeEmails(employees);
          if (resolved.length < employees.length) return null;
        }
        return await this.executeTool('find_common_free_slots', { employees, date: normDate || 'today', includeMe }, organizerEmail, tz);
      }
    }
    const checkMatch = userMessage.match(/(?:check|show)\s+([a-z\s.]+?)(?:'s|s)?\s+schedule(?:\s+(.*))?$/i);
    if (checkMatch && !/\bmy\b/i.test(checkMatch[1])) {
      const tail = (checkMatch[2] || '').trim();
      if (tail && !dateMatch) return null;
      return await this.executeTool('check_employee_schedule', { employeeName: checkMatch[1].trim(), date: normDate || 'today' }, organizerEmail, tz);
    }
    if (/\bmy\b/.test(lower) && (lower.includes('meeting') || lower.includes('schedule')) && dateMatch) {
      return await this.executeTool('get_my_schedule', { date: normDate }, organizerEmail, tz);
    }
    return null;
  }

  async processMessageStream(sessionId, userMessage, context = {}, onChunk = () => { }, onStatus = () => { }) {
    if (!this.sessions.has(sessionId)) {
      this.sessions.set(sessionId, []);
    }
    const history = this.sessions.get(sessionId);
    const organizerEmail = context.userEmail || graphService.defaultOrganizer;

    // Fast-path for direct schedule / free-slot / hierarchy queries (avoids Gemini 503 wait)
    try {
      onStatus('⏳ Checking Microsoft Teams & Calendars...');
      const fastResult = await this._tryLocalIntent(userMessage, organizerEmail, false, context.timeZone);
      if (fastResult) {
        history.push({ role: 'user', parts: [{ text: userMessage }] });
        history.push({ role: 'model', parts: [{ text: fastResult.reply }] });
        return fastResult;
      }
    } catch (fastErr) {
      const status = fastErr.response?.status;
      if (status === 403 || status === 401) {
        return {
          reply: `🔐 **Microsoft Graph Permission Pending (${status}):** Admin Consent is not granted yet for \`Webtual-Meeting-Assistant\`. Please ask your CEO/Admin to click **Accept** on the Admin Consent link.`,
        };
      }
    }

    const todayStr = graphService.getDateString(0);
    const tomorrowStr = graphService.getDateString(1);

    const systemInstruction = `You are "Webtual Meeting Assistant", the dedicated AI Calendar, Microsoft Teams & Outlook Assistant for Webtual employees.
Today's Date (IST): ${todayStr}. Tomorrow's Date (IST): ${tomorrowStr}.
Active User Email: ${organizerEmail}.

Rules:
- Use your tools to check the user's schedule, check employee calendars, find common free slots, book Microsoft Teams meetings, update attendees, reschedule, or cancel meetings.
- When the user asks for their own free slots or availability (e.g. "for me", "for mine", "my free slots", "when am I free"), call find_common_free_slots with employees: ["${organizerEmail}"] (do NOT call get_my_team unless they explicitly ask about their team or reporting employees).
- Always convert relative times like "4 PM" into 24-hour HH:MM format ("16:00") when calling book_teams_meeting.
- SCOPE GUARDRAIL (STRICT): You ONLY handle topics related to Microsoft Teams meetings, Outlook calendar schedules, employee availability/free slots, booking/rescheduling/cancelling meetings, attendees, meeting summaries, and Outlook email summaries. Basic greetings ("hi", "hello", "thanks") and "what can you do" are allowed. For ANY off-topic or general-knowledge question (e.g. IT companies, coding, GK, news, weather, jokes, essays, movies, etc.), DO NOT answer the off-topic question — politely say you are the Webtual Meeting Assistant and can only help with Microsoft Teams meetings, calendars, and schedules.
- Keep replies concise, executive-friendly, and direct.`;

    if (this.isAzureOpenAI) {
      try {
        onStatus('🤖 Thinking with Azure OpenAI...');
        const oaMessages = [
          { role: 'system', content: systemInstruction },
          ...history.slice(-8).map((m) => ({
            role: m.role === 'model' ? 'assistant' : 'user',
            content: m.parts?.[0]?.text || '',
          })),
          { role: 'user', content: userMessage },
        ];
        const msg = await this._callAzureOpenAI(oaMessages, {
          tools: this._getOpenAITools(),
          timeout: 12000,
        });
        if (msg?.tool_calls?.length) {
          const tc = msg.tool_calls[0];
          const args = JSON.parse(tc.function?.arguments || '{}');
          try {
            const toolOut = await this.executeTool(tc.function.name, args, organizerEmail, context.timeZone);
            history.push({ role: 'user', parts: [{ text: userMessage }] });
            history.push({ role: 'model', parts: [{ text: toolOut.reply }] });
            return toolOut;
          } catch (toolErr) {
            const status = toolErr.response?.status;
            const errMsg = toolErr.response?.data?.error?.message || toolErr.message;
            if (status === 403 || status === 401) {
              return {
                reply: `🔐 **Microsoft Graph Permission Pending (${status}):** Admin Consent is not granted yet for \`Webtual-Meeting-Assistant\`. Please ask your CEO/Admin to click **Accept** on the Admin Consent link.`,
              };
            }
            return { reply: `⚠️ **Graph API Error:** ${errMsg}` };
          }
        }
        if (msg?.content) {
          onChunk(msg.content);
          history.push({ role: 'user', parts: [{ text: userMessage }] });
          history.push({ role: 'model', parts: [{ text: msg.content }] });
          return { reply: msg.content };
        }
      } catch (err) {
        console.warn(`Azure OpenAI [${this.azureDeployment}] failed:`, err.response?.data || err.message);
      }
    }

    if (this.isGemini && this.genAI) {
      if (!this._modelCooldown) this._modelCooldown = new Map();
      const now = Date.now();
      const candidates = [this.modelName, 'gemini-3.1-flash-lite-preview']
        .filter((m) => (this._modelCooldown.get(m) || 0) < now);

      for (const modelName of candidates) {
        try {
          const model = this.genAI.getGenerativeModel({
            model: modelName,
            systemInstruction,
            tools: this.getTools(),
          });
          const chat = model.startChat({ history: history.slice(-8) });
          onStatus('⏳ Checking Microsoft Teams & Calendars...');
          const result = await Promise.race([
            chat.sendMessage(userMessage),
            new Promise((_, rej) => setTimeout(() => rej(new Error('Gemini timeout')), 5000)),
          ]);
          const calls = result.response.functionCalls ? result.response.functionCalls() : [];

          if (calls && calls.length > 0) {
            const call = calls[0];
            try {
              const toolOut = await this.executeTool(call.name, call.args || {}, organizerEmail, context.timeZone);
              history.push({ role: 'user', parts: [{ text: userMessage }] });
              history.push({ role: 'model', parts: [{ text: toolOut.reply }] });
              return toolOut;
            } catch (toolErr) {
              const status = toolErr.response?.status;
              const msg = toolErr.response?.data?.error?.message || toolErr.message;
              if (status === 403 || status === 401) {
                return {
                  reply: `🔐 **Microsoft Graph Permission Pending (${status}):** Admin Consent is not granted yet for \`Webtual-Meeting-Assistant\`. Please ask your CEO/Admin to click **Accept** on the Admin Consent link.`,
                };
              }
              return { reply: `⚠️ **Graph API Error:** ${msg}` };
            }
          }

          const text = result.response.text();
          if (text) {
            onChunk(text);
            history.push({ role: 'user', parts: [{ text: userMessage }] });
            history.push({ role: 'model', parts: [{ text }] });
            return { reply: text };
          }
        } catch (err) {
          this._modelCooldown.set(modelName, Date.now() + 2 * 60 * 1000);
          console.warn(`Gemini model [${modelName}] failed:`, err.message);
        }
      }
    }

    const fb = await this._tryLocalIntent(userMessage, organizerEmail, true, context.timeZone);
    if (fb) return fb;

    return {
      reply: `I can check your schedule, inspect any employee's availability, find common free slots, or book a Teams meeting. Try: *"What are my meetings today?"*`,
    };
  }

  async transcribeAudio(base64Audio, mimeType = 'audio/webm') {
    if (!this.isGemini) {
      throw new Error('Gemini AI key not configured for audio transcription');
    }
    for (const modelName of [this.modelName, 'gemini-3.1-flash-lite-preview']) {
      try {
        const model = this.genAI.getGenerativeModel({ model: modelName });
        const result = await model.generateContent([
          {
            inlineData: {
              mimeType: mimeType.split(';')[0] || 'audio/webm',
              data: base64Audio,
            },
          },
          'Transcribe this voice command accurately into clean English text for a meeting scheduling assistant. Return ONLY the transcribed text, nothing else.',
        ]);
        const text = (result.response.text() || '').trim();
        if (text) return text;
      } catch (err) {
        console.warn(`Audio transcribe [${modelName}] failed:`, err.message);
      }
    }
    throw new Error('Could not transcribe audio');
  }

  _ruleClassifyEmail(mail) {
    const text = `${mail.subject} ${mail.preview}`.toLowerCase();
    let priority = 'Low';
    let badge = 'Meeting Follow-up';

    if (
      mail.importance === 'high' ||
      /\b(action required|urgent|asap|upload|deadline|approval|approve|invoice|payment|eod|overdue|escalat)\b/.test(text)
    ) {
      priority = 'High';
      badge = 'Action Needed';
    } else if (
      mail.isDirectTo ||
      /\b(brochure|sales|client|proposal|quote|pricing|lead|demo|contract|inquiry)\b/.test(text)
    ) {
      priority = 'Medium';
      badge = /\b(sprint|meeting|notes|minutes|review|agenda)\b/.test(text) ? 'Meeting Follow-up' : 'Client / Sales';
    }

    return {
      id: mail.id,
      title: mail.subject.replace(/^(action required:|re:|fw:|fwd:)\s*/i, '').slice(0, 60),
      priority,
      badge,
      senderName: mail.fromName,
      senderEmail: mail.fromEmail,
      receivedLabel: mail.receivedLabel,
      subject: mail.subject,
      keyPoint: mail.preview || mail.subject,
      webLink: mail.webLink,
    };
  }

  _getFirstName(userName, userEmail) {
    const cleanName = String(userName || '').trim();
    if (cleanName) return cleanName.split(/\s+/)[0];
    const local = String(userEmail || '').split('@')[0] || 'There';
    const first = local.split(/[._-]/)[0] || local;
    return first.charAt(0).toUpperCase() + first.slice(1);
  }

  _formatEmailBriefing(parsed, sourceEmails, mode, dateLabel, firstName, range = 'today') {
    if (!parsed || typeof parsed !== 'object') return null;
    const priorityGroups = Array.isArray(parsed.priorityGroups) ? parsed.priorityGroups : [];
    const teamProgress = parsed.teamProgress && Array.isArray(parsed.teamProgress.rows) && parsed.teamProgress.rows.length
      ? parsed.teamProgress
      : null;
    const actionList = Array.isArray(parsed.actionList) ? parsed.actionList : [];
    const recommendations = parsed.recommendations && typeof parsed.recommendations === 'object' ? parsed.recommendations : null;

    const hasContent =
      priorityGroups.some((g) => Array.isArray(g.items) && g.items.length) ||
      Boolean(teamProgress) ||
      actionList.length > 0 ||
      Boolean(recommendations && Array.isArray(recommendations.items) && recommendations.items.length);
    if (!hasContent) return null;

    const linkOf = (idx) => (Number.isInteger(idx) && sourceEmails[idx]?.webLink) ? sourceEmails[idx].webLink : '';
    const metaOf = (idx) => {
      const m = Number.isInteger(idx) ? sourceEmails[idx] : null;
      if (!m) return {};
      return {
        emailId: m.id || '',
        fromName: m.fromName || '',
        fromEmail: m.fromEmail || '',
        subject: m.subject || '',
        receivedLabel: m.receivedLabel || '',
        snippet: m.bodyText || m.preview || '',
      };
    };

    return {
      mode,
      range,
      dateLabel,
      greeting: parsed.greeting || `Hi ${firstName},\nHere is your Outlook email summary ${range === '7d' ? 'for the last 7 days' : 'for today'}, focusing on important client communications, project updates, pending actions, and follow-ups.`,
      confidentialNote: parsed.confidentialNote || 'As requested, confidential invoice amounts and financial figures are excluded.',
      priorityGroups: priorityGroups.map((g) => ({
        emoji: g.emoji || '🔴',
        heading: g.heading || 'High Priority: Client Requests & Follow-ups',
        isLowPriority: /low/i.test(g.heading || ''),
        items: (g.items || []).map((it) => {
          const meta = metaOf(it.idx);
          return {
            title: it.title || meta.subject || 'Update',
            from: it.from || meta.fromName || '',
            received: it.received || meta.receivedLabel || '',
            subject: it.subject || meta.subject || '',
            summaryIntro: it.summaryIntro || '',
            summaryBullets: Array.isArray(it.summaryBullets) ? it.summaryBullets.filter(Boolean) : [],
            actionHeading: it.actionHeading || 'Recommended action:',
            actionBullets: Array.isArray(it.actionBullets) ? it.actionBullets.filter(Boolean) : [],
            actionInline: it.actionInline || '',
            priority: it.priority || 'High',
            webLink: linkOf(it.idx),
            ...meta,
          };
        }).filter((it) => it.title || it.summaryIntro || it.summaryBullets.length),
      })).filter((g) => g.items.length),
      teamProgress: teamProgress ? {
        intro: teamProgress.intro || 'The daily employee report received covers recent project progress.',
        rows: teamProgress.rows.map((r) => ({
          member: r.member || '',
          project: r.project || '',
          update: r.update || '',
        })).filter((r) => r.member || r.update),
        observation: teamProgress.observation || '',
        webLink: linkOf(teamProgress.idx),
        subject: Number.isInteger(teamProgress.idx) ? (sourceEmails[teamProgress.idx]?.subject || '') : '',
      } : null,
      actionList: actionList.map((a) => ({
        priority: a.priority || 'Medium',
        action: a.action || '',
        owner: a.owner || firstName,
      })).filter((a) => a.action),
      recommendations: recommendations ? {
        items: (Array.isArray(recommendations.items) ? recommendations.items : []).slice(0, 3).map((r) => ({
          title: r.title || '',
          text: r.text || '',
        })).filter((r) => r.title || r.text),
        overall: recommendations.overall || '',
      } : null,
      sections: [],
      items: [],
    };
  }

  async summarizeImportantEmails(userEmail, userName = '', range = 'today') {
    const firstName = this._getFirstName(userName, userEmail);
    const { mode, emails } = await graphService.getRecentEmails(userEmail, 30);
    const dateLabel = new Date().toLocaleDateString('en-IN', {
      timeZone: 'Asia/Kolkata',
      weekday: 'long',
      day: 'numeric',
      month: 'long',
      year: 'numeric',
    }) + ' | Webtual Technologies';

    if (!emails.length) {
      return { mode, range, dateLabel, priorityGroups: [], actionList: [], sections: [], items: [] };
    }

    const sevenDaysAgoMs = Date.now() - 7 * 24 * 60 * 60 * 1000;
    const todayEmails = emails.filter((e) => e.isToday);
    let sourceEmails;
    let effectiveRange = range;
    if (range === '7d') {
      const weekEmails = emails.filter((e) => new Date(e.receivedAt).getTime() >= sevenDaysAgoMs);
      sourceEmails = (weekEmails.length ? weekEmails : emails).slice(0, 25);
    } else {
      if (todayEmails.length >= 2) {
        sourceEmails = todayEmails.slice(0, 20);
      } else {
        sourceEmails = emails.slice(0, 15);
        effectiveRange = 'recent';
      }
    }

    const compact = sourceEmails.map((e, i) => ({
      idx: i,
      from: `${e.fromName} <${e.fromEmail}>`,
      subject: e.subject,
      time: e.receivedLabel,
      importance: e.importance,
      isRead: e.isRead,
      body: e.bodyText || e.preview,
    }));
    const emailPrompt = `You are Microsoft Copilot creating an executive "Your Daily Email Summary" for ${firstName} at Webtual Technologies.
Time scope: ${effectiveRange === '7d' ? 'Last 7 Days' : effectiveRange === 'today' ? 'Today' : 'Recent Inbox Messages'}.
Return ONLY valid JSON (no markdown fences) matching this exact Microsoft Copilot Daily Email Summary structure:
{
  "greeting": "Hi ${firstName},\\nHere is your Outlook email summary ${effectiveRange === '7d' ? 'for the last 7 days' : 'for today'}, focusing on important client communications, project updates, pending actions, and follow-ups.",
  "confidentialNote": "As requested, confidential invoice amounts and financial figures are excluded.",
  "priorityGroups": [
    {
      "emoji": "🔴",
      "heading": "1. High Priority: Client Requests & Follow-ups",
      "items": [
        {
          "idx": 0,
          "title": "Short numbered-style topic e.g. Client Name: Short Topic",
          "from": "Sender Name",
          "received": "10:45 AM",
          "subject": "Exact email subject",
          "summaryIntro": "1-2 crisp sentences explaining who requested what.",
          "summaryBullets": ["Concise key detail bullet 1", "Key detail bullet 2"],
          "actionHeading": "Recommended action:",
          "actionBullets": ["Specific action step 1", "Specific action step 2"],
          "actionInline": "",
          "priority": "High"
        }
      ]
    },
    {
      "emoji": "🟠",
      "heading": "2. Important Technical Notifications",
      "items": [
        {
          "idx": 1,
          "title": "Short technical topic e.g. AWS / Microsoft Update",
          "from": "Sender Name",
          "received": "2:37 PM",
          "subject": "Exact email subject",
          "summaryIntro": "1-2 crisp sentences summarizing the notification and deadline if any.",
          "summaryBullets": ["Step or impact bullet 1"],
          "actionHeading": "Recommended action:",
          "actionBullets": [],
          "actionInline": "Single concise action sentence if short.",
          "priority": "Medium"
        }
      ]
    },
    {
      "emoji": "⚪",
      "heading": "4. Low-Priority Email",
      "items": [
        {
          "idx": 2,
          "title": "Low priority subject",
          "from": "Sender",
          "received": "9:00 AM",
          "subject": "Exact email subject",
          "summaryIntro": "1-2 crisp sentences. No immediate action is required.",
          "summaryBullets": [],
          "actionHeading": "",
          "actionBullets": [],
          "actionInline": "",
          "priority": "Low"
        }
      ]
    }
  ],
  "teamProgress": {
    "idx": 3,
    "intro": "The daily employee report received covers recent work updates.",
    "rows": [
      { "member": "Employee Name", "project": "Project Name", "update": "Concise 1-line progress update" }
    ],
    "observation": "1-sentence management observation."
  },
  "actionList": [
    { "priority": "High", "action": "Short clear action", "owner": "${firstName}" }
  ],
  "recommendations": {
    "items": [
      { "title": "Short Focus Item Title", "text": "Why this matters today." }
    ],
    "overall": "1-2 sentence overall executive summary of today's inbox."
  }
}
Rules:
- ALWAYS categorize the emails from the Emails list into the appropriate "priorityGroups" (e.g. High Priority: Client/HR/Action Required, Important Technical Notifications, or Low-Priority Email) so "priorityGroups" is NEVER empty when Emails has items. Omit only genuinely empty groups.
- Only include "teamProgress" (with real rows) if an actual employee/team progress report email exists in the Emails list; otherwise set "teamProgress": null.
- Exclude confidential invoice amounts / exact financial numbers.
- ALWAYS populate "actionList" with 2 to 6 items sorted High -> Medium -> Normal, with priority strictly "High", "Medium", or "Normal".
- "recommendations.items" should have up to 3 top focus items.
- Use ONLY real facts from the Emails JSON below; never invent names, projects, or emails.

Emails:
${JSON.stringify(compact)}`;

    if (this.isAzureOpenAI) {
      try {
        const msg = await this._callAzureOpenAI(
          [
            { role: 'system', content: 'You are Microsoft Copilot executive email briefing AI. Return ONLY valid JSON.' },
            { role: 'user', content: emailPrompt },
          ],
          { response_format: { type: 'json_object' }, timeout: 20000 }
        );
        const raw = (msg?.content || '').replace(/```json|```/gi, '').trim();
        const formatted = this._formatEmailBriefing(JSON.parse(raw), sourceEmails, mode, dateLabel, firstName, range);
        if (formatted) return formatted;
      } catch (err) {
        console.warn(`Azure OpenAI Email briefing failed:`, err.response?.data || err.message);
      }
    }

    if (this.isGemini && this.genAI) {
      for (const modelName of [this.modelName, 'gemini-3.1-flash-lite-preview']) {
        try {
          const model = this.genAI.getGenerativeModel({ model: modelName });
          const result = await Promise.race([
            model.generateContent(emailPrompt),
            new Promise((_, rej) => setTimeout(() => rej(new Error('Gemini timeout')), 12000)),
          ]);
          const raw = (result.response.text() || '').replace(/```json|```/gi, '').trim();
          const formatted = this._formatEmailBriefing(JSON.parse(raw), sourceEmails, mode, dateLabel, firstName, range);
          if (formatted) return formatted;
        } catch (err) {
          console.warn(`Email briefing [${modelName}] failed:`, err.message);
        }
      }
    }

    const rank = { High: 0, Medium: 1, Low: 2 };
    const classified = sourceEmails
      .map((m) => this._ruleClassifyEmail(m))
      .sort((a, b) => (rank[a.priority] ?? 2) - (rank[b.priority] ?? 2))
      .slice(0, 5);
    return {
      mode,
      dateLabel,
      topPriorities: classified.slice(0, 3).map((c) => ({
        emoji: c.priority === 'High' ? '🔴' : c.priority === 'Medium' ? '🟡' : '📌',
        text: c.title,
      })),
      sections: [],
      items: classified,
    };
  }

  async generateEmailReply({ fromName = '', fromEmail = '', subject = '', snippet = '', summary = '', action = '', userName = '', tone = 'professional' }) {
    const senderFirst = (fromName || fromEmail.split('@')[0] || 'there').split(/\s+/)[0];
    const myName = (userName || '').trim() || 'Rina Patel';
    const replySubject = /^re:/i.test(subject) ? subject : `Re: ${subject || 'Follow-up'}`;

    const prompt = `Draft a concise, polite, ready-to-send email reply body (no Subject line, just the email body).
Sender of original email: ${fromName} <${fromEmail}>
Original Subject: ${subject}
Original Email Content / Preview: ${String(snippet || summary || '').slice(0, 900)}
Recommended Action Context: ${action || 'Respond appropriately'}
My Name (signature): ${myName}
Tone: ${tone}

Rules:
- Greet "${senderFirst}" naturally (e.g., "Hi ${senderFirst},").
- Directly address the request/question in 3 to 5 crisp sentences.
- End with "Best regards,\\n${myName}".
- Return ONLY the plain email body text.`;

    if (this.isAzureOpenAI) {
      try {
        const msg = await this._callAzureOpenAI([{ role: 'user', content: prompt }], { temperature: 0.4 });
        const draftBody = (msg?.content || '').trim();
        if (draftBody) return { subject: replySubject, draftBody };
      } catch (err) {
        console.warn('Azure OpenAI draft reply failed:', err.response?.data || err.message);
      }
    }

    if (this.genAI) {
      try {
        const model = this.genAI.getGenerativeModel({ model: this.geminiModelName || 'gemini-2.5-flash' });
        const result = await model.generateContent(prompt);
        const draftBody = (result.response.text() || '').trim();
        if (draftBody) return { subject: replySubject, draftBody };
      } catch (err) {
        console.warn('Gemini draft reply failed:', err.message);
      }
    }

    const fallbackBody = `Hi ${senderFirst},\n\nThank you for your email regarding "${subject || 'this update'}". I have reviewed the details and am working on the next steps. I will keep you updated shortly.\n\nBest regards,\n${myName}`;
    return { subject: replySubject, draftBody: fallbackBody };
  }

  async generateMeetingPrep({ userEmail, userName = '', subject = '', timeLabel = '', attendees = [], bodyPreview = '' }) {
    const firstName = this._getFirstName(userName, userEmail);
    const { emails } = await graphService.getRecentEmails(userEmail, 30);

    const attendeeEmails = new Set(
      (attendees || [])
        .map((a) => String(a?.email || a || '').trim().toLowerCase())
        .filter((em) => em && em !== String(userEmail || '').trim().toLowerCase())
    );
    const attendeeNames = (attendees || [])
      .map((a) => String(a?.name || '').trim().toLowerCase())
      .filter((n) => n.length >= 3);
    const subjWords = String(subject || '')
      .toLowerCase()
      .split(/[^a-z0-9]+/)
      .filter((w) => w.length >= 4 && !['meeting', 'call', 'sync', 'teams', 'with', 'weekly', 'daily', 'review'].includes(w));

    const relevant = (emails || []).filter((e) => {
      const fromLower = String(e.fromEmail || '').toLowerCase();
      const hay = `${e.fromName || ''} ${e.subject || ''} ${e.preview || ''} ${e.bodyText || ''}`.toLowerCase();
      if (attendeeEmails.has(fromLower)) return true;
      if (attendeeNames.some((n) => hay.includes(n))) return true;
      if (subjWords.some((w) => hay.includes(w))) return true;
      return false;
    }).slice(0, 6);

    if (!relevant.length && !bodyPreview) {
      return {
        subject,
        timeLabel,
        emailCount: 0,
        keyContext: ['No prior emails or meeting agenda found with these attendees in your recent inbox.'],
        pendingActions: [],
        talkingPoints: ['Review current project status and confirm next action items during the call.'],
      };
    }

    const compactEmails = relevant.map((e) => ({
      from: `${e.fromName} <${e.fromEmail}>`,
      received: e.receivedLabel,
      subject: e.subject,
      body: (e.bodyText || e.preview || '').slice(0, 1200),
    }));

    const prompt = `You are an Executive AI Meeting Prep Assistant for ${firstName}.
Prepare a crisp 10-second Pre-Meeting Brief for this upcoming meeting:
Meeting Title: ${subject}
Time: ${timeLabel}
Meeting Invite Notes / Agenda: ${bodyPreview || 'None'}
Attendees: ${(attendees || []).map((a) => `${a.name || ''} <${a.email || ''}>`).join(', ')}

Recent Relevant Emails:
${JSON.stringify(compactEmails)}

Return ONLY valid JSON (no markdown fences):
{
  "keyContext": ["1-3 crisp bullets summarizing key updates/requests from the recent emails and agenda"],
  "pendingActions": ["0-2 crisp bullets of pending approvals, follow-ups, or open items"],
  "talkingPoints": ["2-3 crisp suggested talking points for this meeting"]
}
Rules: Use ONLY real facts from the emails/agenda above. Keep each bullet under 18 words.`;

    if (this.isAzureOpenAI) {
      try {
        const msg = await this._callAzureOpenAI(
          [
            { role: 'system', content: 'You are an executive pre-meeting briefing AI. Return ONLY valid JSON.' },
            { role: 'user', content: prompt },
          ],
          { response_format: { type: 'json_object' }, timeout: 15000 }
        );
        const raw = (msg?.content || '').replace(/```json|```/gi, '').trim();
        const parsed = JSON.parse(raw);
        return {
          subject,
          timeLabel,
          emailCount: relevant.length,
          keyContext: Array.isArray(parsed.keyContext) ? parsed.keyContext.filter(Boolean) : [],
          pendingActions: Array.isArray(parsed.pendingActions) ? parsed.pendingActions.filter(Boolean) : [],
          talkingPoints: Array.isArray(parsed.talkingPoints) ? parsed.talkingPoints.filter(Boolean) : [],
        };
      } catch (err) {
        console.warn('Azure OpenAI meeting prep failed:', err.response?.data || err.message);
      }
    }

    return {
      subject,
      timeLabel,
      emailCount: relevant.length,
      keyContext: relevant.slice(0, 3).map((e) => `${e.fromName}: ${e.subject} (${e.receivedLabel})`),
      pendingActions: [],
      talkingPoints: ['Discuss open items from recent email threads and align on next steps.'],
    };
  }

  async generateCallTranscriptSummary({ userEmail, subject = '', timeLabel = '', joinUrl = '', organizerEmail = '' }) {
    const tr = await graphService.getMeetingTranscriptText(userEmail, { subject, joinUrl, organizerEmail });
    if (!tr.available) {
      return {
        hasTranscript: false,
        reason: tr.reason,
        message: tr.message,
        subject,
        timeLabel,
      };
    }

    if (this.isAzureOpenAI) {
      try {
        const prompt = `Summarize this Microsoft Teams meeting call transcript into crisp executive bullet points.
Meeting: ${subject} (${timeLabel})
Transcript:
${tr.transcriptText}

Return ONLY valid JSON (no markdown fences):
{
  "discussionPoints": ["2 to 4 crisp key discussion bullets"],
  "decisions": ["1 to 3 decisions made (or empty array if none)"],
  "actionItems": ["1 to 4 action items with owner name if mentioned"]
}`;
        const msg = await this._callAzureOpenAI(
          [
            { role: 'system', content: 'You are an executive Teams meeting transcript summarizer. Return ONLY valid JSON.' },
            { role: 'user', content: prompt },
          ],
          { response_format: { type: 'json_object' }, timeout: 20000 }
        );
        const parsed = JSON.parse((msg?.content || '').replace(/```json|```/gi, '').trim());
        return {
          hasTranscript: true,
          subject,
          timeLabel,
          discussionPoints: Array.isArray(parsed.discussionPoints) ? parsed.discussionPoints.filter(Boolean) : [],
          decisions: Array.isArray(parsed.decisions) ? parsed.decisions.filter(Boolean) : [],
          actionItems: Array.isArray(parsed.actionItems) ? parsed.actionItems.filter(Boolean) : [],
        };
      } catch (err) {
        console.warn('Azure OpenAI transcript summary failed:', err.message);
      }
    }

    return {
      hasTranscript: true,
      subject,
      timeLabel,
      discussionPoints: tr.transcriptText.split('\n').slice(0, 4),
      decisions: [],
      actionItems: [],
    };
  }
}

module.exports = new MeetingBrain();
