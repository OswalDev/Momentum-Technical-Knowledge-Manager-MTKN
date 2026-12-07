<#
    MTKM seed data - documents and document versions
    ---------------------------------------------------------------------------
    ALL CONTENT IS SYNTHETIC AND FICTIONAL, written for this academic prototype.

    Shape
        Documents[]  : one entry per document identity (30)
            Versions[] : one entry per revision (40 across the set)

    Codes
        DOC-<AREA>-NNN  document identity            (unique, BR-01)
        SOP-<AREA>-NNN  procedure that structures it (unique, BR-13)

    Dates are expressed as offsets in days from the build date, computed by
    Seed-Database.ps1. Using offsets keeps relative age meaningful in the
    demonstration (some documents overdue for review, some due soon, some fresh)
    without hard-coding dates that would drift into the past.

    Status vocabulary used here: Draft | Under Review | Approved | Archived.
    Exactly one version per document carries IsCurrentPublished = True, and only
    when that version is Approved (BR-10).
#>
@{
    Documents = @(

        # ------------------------------------------------------------------
        # SOP-backed documents (20). Each owns one procedure.
        # ------------------------------------------------------------------
        @{
            Code = 'DOC-SIP-001'
            Title = 'SIP registration failure diagnostics'
            Description = 'How to determine why an endpoint is not registering with the hosted voice platform, from transport reachability through to the registrar response code.'
            CategoryCode = 'SIPX'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-002'; ReviewDueOffsetDays = 95
            Keywords = 'sip, registration, registrar, 401, 403, 408, transport, udp, tls'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'SIP registration failure diagnostics'
                    Summary = 'Baseline diagnostic sequence for registration failures on the hosted voice platform.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'LocalFile'; FileLocation = 'sip\DOC-SIP-001-v1.0.txt'
                    Content = ''
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -320; ReviewedOffsetDays = -305; ApprovedOffsetDays = -300
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-RTP-001'
            Title = 'One-way audio isolation procedure'
            Description = 'Separates signalling success from media failure when a call connects but only one party hears audio.'
            CategoryCode = 'RTPQ'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-002'; ReviewDueOffsetDays = 40
            Keywords = 'one-way audio, sdp, rtp, nat, codec, media path'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 3; Status = 'Approved'
                    Title = 'One-way audio isolation procedure'
                    Summary = 'Isolates one-way audio to SDP negotiation, NAT binding or an asymmetric media path.'
                    ChangeSummary = 'Added the SDP direction attribute check and the asymmetric NAT case.'
                    StorageType = 'LocalFile'; FileLocation = 'rtp\DOC-RTP-001-v1.3.txt'
                    Content = ''
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -180; ReviewedOffsetDays = -170; ApprovedOffsetDays = -165
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-NET-001'
            Title = 'Packet loss investigation on the voice VLAN'
            Description = 'Determines whether packet loss originates on the local access switch, the WAN link or the carrier handover.'
            CategoryCode = 'NETW'; DocumentType = 'Runbook'
            AuthorCode = 'T-004'; ReviewDueOffsetDays = -15
            Keywords = 'packet loss, voice vlan, qos, wan, handover, jitter buffer'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'Packet loss investigation on the voice VLAN'
                    Summary = 'Hop-by-hop loss attribution using interface counters and RTP sequence gaps.'
                    ChangeSummary = 'Split the check into local-switch and WAN segments.'
                    StorageType = 'LocalFile'; FileLocation = 'network\DOC-NET-001-v1.1.txt'
                    Content = ''
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -400; ReviewedOffsetDays = -390; ApprovedOffsetDays = -385
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-RTP-002'
            Title = 'High latency triage'
            Description = 'Thresholds and measurement points for latency complaints on managed and unmanaged circuits.'
            CategoryCode = 'RTPQ'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-001'; ReviewDueOffsetDays = 210
            Keywords = 'latency, rtt, one-way delay, mos, codec, threshold'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'High latency triage'
                    Summary = 'Measurement points and pass/fail thresholds for latency on VoIP circuits.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'LocalFile'; FileLocation = 'rtp\DOC-RTP-002-v1.0.txt'
                    Content = ''
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -150; ReviewedOffsetDays = -140; ApprovedOffsetDays = -135
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-RTP-003'
            Title = 'Jitter diagnosis and buffer behaviour'
            Description = 'Interprets jitter measurements and explains how adaptive jitter buffers mask or expose the problem.'
            CategoryCode = 'RTPQ'; DocumentType = 'Reference'
            AuthorCode = 'T-001'; ReviewDueOffsetDays = 150
            Keywords = 'jitter, adaptive buffer, rtp, burst, mos'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 2; Minor = 0; Status = 'Approved'
                    Title = 'Jitter diagnosis and buffer behaviour'
                    Summary = 'Jitter measurement interpretation with the buffer sizing rules used in the platform profile.'
                    ChangeSummary = 'Replaced the fixed 30 ms buffer guidance with the adaptive profile.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Jitter is reported as the mean deviation between observed and expected RTP packet arrival times. A single high reading is not a defect; a sustained reading above 30 ms with a corresponding MOS drop is. The platform profile enables adaptive jitter buffering between 20 and 200 ms, so a complaint of choppy audio with a low reported jitter figure usually indicates buffer underrun on the device rather than a network fault. Confirm the device buffer mode before escalating to the carrier.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -520; ReviewedOffsetDays = -510; ApprovedOffsetDays = -505
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-SIP-002'
            Title = 'Inbound call failure triage'
            Description = 'Structure for failures where the number is dialled but the call never reaches the endpoint.'
            CategoryCode = 'SIPX'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-002'; ReviewDueOffsetDays = 60
            Keywords = 'inbound, did, invite, trunk, translation, 404, 480, 503'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 2; Status = 'Approved'
                    Title = 'Inbound call failure triage'
                    Summary = 'Trunk-side versus platform-side isolation for inbound call failures.'
                    ChangeSummary = 'Added the DID translation table check after two cases traced to a stale mapping.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'An inbound failure is one of three things: the carrier is not delivering the call, the platform is rejecting the delivery, or the endpoint is not answering. Read the trunk-side ladder diagram first: if no INVITE appears, the fault is upstream of the platform and belongs to the carrier. If an INVITE appears and the response is 404, the DID is not mapped to a service. If the response is 480 or 503, the endpoint or the media gateway is unavailable. Never open a carrier ticket before having the ladder diagram showing the missing INVITE.'
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -260; ReviewedOffsetDays = -250; ApprovedOffsetDays = -245
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-SIP-003'
            Title = 'Outbound call failure triage'
            Description = 'Structure for failures where a user cannot place a call, including dial plan and authorisation causes.'
            CategoryCode = 'SIPX'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-002'; ReviewDueOffsetDays = 250
            Keywords = 'outbound, dial plan, authorisation, 403, 407, trunk, prefix'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Outbound call failure triage'
                    Summary = 'Dial-plan, authorisation and trunk-capacity causes for outbound failures.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Outbound failures split cleanly by SIP response. A 403 from the platform means the extension is not permitted to dial that destination class. A 407 means the trunk credentials were rejected. A 503 means no trunk capacity was available. Anything else usually indicates a dial-plan prefix mismatch. Capture the dialled digits, the transformed digits and the response code before changing configuration.'
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -110; ReviewedOffsetDays = -100; ApprovedOffsetDays = -95
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-DEV-001'
            Title = 'IP phone connectivity verification'
            Description = 'End-to-end checks for a desk phone that does not come online: link, DHCP, option 66, provisioning and registration.'
            CategoryCode = 'DEVC'; DocumentType = 'Runbook'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 25
            Keywords = 'ip phone, dhcp option 66, provisioning, tftp, https, registration, power'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'IP phone connectivity verification'
                    Summary = 'Layer-by-layer verification from PoE delivery to successful registration.'
                    ChangeSummary = 'Added the HTTPS provisioning check used by newer firmware.'
                    StorageType = 'LocalFile'; FileLocation = 'devices\DOC-DEV-001-v1.1.txt'
                    Content = ''
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -230; ReviewedOffsetDays = -220; ApprovedOffsetDays = -215
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-NET-002'
            Title = 'DNS resolution failure procedure'
            Description = 'Diagnoses platform-name resolution failures from the endpoint and from the local resolver.'
            CategoryCode = 'NETW'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-004'; ReviewDueOffsetDays = 130
            Keywords = 'dns, resolution, srv, a record, resolver, nslookup, timeout'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 2; Minor = 1; Status = 'Approved'
                    Title = 'DNS resolution failure procedure'
                    Summary = 'Resolver-path verification for SIP service discovery.'
                    ChangeSummary = 'Documented the SRV record fallback order and the caching pitfall.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'The endpoint discovers the platform through a DNS SRV lookup followed by an A record lookup. Test both from the endpoint network, not from the engineer workstation. A working resolution from the office and a failing one from the customer site almost always means the local resolver is not forwarding, or is returning a cached negative answer. Check the resolver forwarders, then flush the cache, then retest. Do not change platform DNS records to work around a customer resolver fault.'
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -340; ReviewedOffsetDays = -330; ApprovedOffsetDays = -325
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-NET-003'
            Title = 'DHCP scope and option verification'
            Description = 'Verifies that the voice scope delivers an address, the correct router, and the provisioning options.'
            CategoryCode = 'NETW'; DocumentType = 'Checklist'
            AuthorCode = 'T-004'; ReviewDueOffsetDays = 300
            Keywords = 'dhcp, scope, option 66, option 150, lease, reservation, vlan'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'DHCP scope and option verification'
                    Summary = 'Checklist for voice-scope correctness before any device-level investigation.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Confirm four things in order: the device received an address from the voice scope and not the data scope; the default gateway is the voice VLAN interface; the provisioning option points at the current provisioning service; and the lease is long enough that the device is not renewing mid-call. A device with a data-scope address will never register, and this is the single most common cause of a new deployment failing at the first handset.'
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -75; ReviewedOffsetDays = -70; ApprovedOffsetDays = -65
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-NET-004'
            Title = 'VLAN segmentation verification for voice'
            Description = 'Confirms that the voice VLAN is correctly tagged on the uplink and untagged on the access port.'
            CategoryCode = 'NETW'; DocumentType = 'Runbook'
            AuthorCode = 'T-004'; ReviewDueOffsetDays = 175
            Keywords = 'vlan, tagging, trunk, access port, native vlan, voice vlan, lldp'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 4; Status = 'Approved'
                    Title = 'VLAN segmentation verification for voice'
                    Summary = 'Port-level verification of voice and data segmentation.'
                    ChangeSummary = 'Added the LLDP-MED advertisement check.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'The access port carries the data VLAN untagged and the voice VLAN tagged. The uplink carries both tagged. Verify with the switch configuration, not by inference from a working phone, because a phone can register over the data VLAN and still be misconfigured. Confirm that LLDP-MED advertises the voice VLAN so that the handset switches automatically, and confirm the native VLAN on the uplink is not the voice VLAN.'
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -620; ReviewedOffsetDays = -610; ApprovedOffsetDays = -600
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-NET-005'
            Title = 'NAT and firewall review for hosted voice'
            Description = 'Required ports, ALG behaviour and session timeouts for endpoints behind a customer firewall.'
            CategoryCode = 'NETW'; DocumentType = 'Reference'
            AuthorCode = 'T-004'; ReviewDueOffsetDays = 340
            Keywords = 'nat, firewall, alg, sip, rtp, port range, session timeout, hairpin'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 3; Minor = 0; Status = 'Approved'
                    Title = 'NAT and firewall review for hosted voice'
                    Summary = 'Port matrix and NAT behaviour requirements for the hosted voice service.'
                    ChangeSummary = 'Restructured around the port matrix and removed the deprecated ALG recommendation.'
                    StorageType = 'LocalFile'; FileLocation = 'network\DOC-NET-005-v3.0.txt'
                    Content = ''
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -800; ReviewedOffsetDays = -790; ApprovedOffsetDays = -780
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-RTP-004'
            Title = 'RTP troubleshooting with packet captures'
            Description = 'How to read a capture for RTP stream continuity, SSRC changes and codec mismatch.'
            CategoryCode = 'RTPQ'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-001'; ReviewDueOffsetDays = 240
            Keywords = 'rtp, capture, wireshark, ssrc, codec, payload type, stream, mos'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 2; Status = 'Approved'
                    Title = 'RTP troubleshooting with packet captures'
                    Summary = 'Capture-driven RTP analysis: continuity, SSRC and payload-type verification.'
                    ChangeSummary = 'Added the SSRC-change interpretation and the payload-type mismatch case.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Read the capture in one pass: confirm both RTP streams exist, confirm the payload types match the negotiated codec, and confirm the SSRC does not change mid-stream. A changing SSRC means the media source restarted, which usually points at a device reboot or a NAT rebinding. A payload-type mismatch produces audio that decodes as noise. Absent RTP on one direction is a media-path problem, not a signalling problem, and belongs to the NAT and firewall procedure.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -420; ReviewedOffsetDays = -410; ApprovedOffsetDays = -405
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-VOIP-001'
            Title = 'Hosted PBX feature verification'
            Description = 'Verifies that the hosted PBX delivers the contracted feature set for a new site.'
            CategoryCode = 'VOIP'; DocumentType = 'Checklist'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 190
            Keywords = 'hosted pbx, feature, hunt group, auto attendant, voicemail, forwarding, site'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Hosted PBX feature verification'
                    Summary = 'Acceptance checklist for hosted PBX features at a new site.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Confirm the following before signing off a site: inbound and outbound calls on every extension, internal extension dialling, hunt group distribution, auto attendant answer and timeout, voicemail delivery and notification, and call forwarding both to internal and external destinations. Record the result for each item; a partially completed checklist is not an acceptance.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -200; ReviewedOffsetDays = -190; ApprovedOffsetDays = -185
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-SIP-004'
            Title = 'SIP trunk connectivity verification'
            Description = 'Verifies registration, option ping and call admission on a SIP trunk before declaring it serviceable.'
            CategoryCode = 'SIPX'; DocumentType = 'Runbook'
            AuthorCode = 'T-002'; ReviewDueOffsetDays = 20
            Keywords = 'sip trunk, options ping, registration, credentials, capacity, sbc'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 5; Status = 'Approved'
                    Title = 'SIP trunk connectivity verification'
                    Summary = 'Trunk-side verification sequence including OPTIONS keepalive.'
                    ChangeSummary = 'Added the OPTIONS response-timeout escalation threshold.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'A trunk is serviceable when three conditions hold: the trunk registers or authenticates successfully, an OPTIONS ping is answered within 500 ms, and a test call completes in both directions with two-way audio. Apply the three in order and stop at the first failure. Repeated OPTIONS timeouts indicate a transport path problem and must be escalated with the sequence numbers and timestamps from the trunk trace.'
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -500; ReviewedOffsetDays = -490; ApprovedOffsetDays = -485
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-DEV-002'
            Title = 'Device reboot and post-reboot verification'
            Description = 'Standard reboot sequence and the verification performed afterwards for handsets, gateways and SBCs.'
            CategoryCode = 'DEVC'; DocumentType = 'Checklist'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 280
            Keywords = 'reboot, power cycle, provisioning, registration, firmware, verification'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'Device reboot and post-reboot verification'
                    Summary = 'Controlled reboot with mandatory verification of provisioning and registration.'
                    ChangeSummary = 'Added the mandatory post-reboot registration check.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Reboot only after capturing the current state, because a reboot destroys the evidence. After the device returns, verify four things before closing the interaction: it obtained the expected address, it downloaded the expected configuration, it registered successfully, and a test call completes in both directions. A device that reboots but does not register is not fixed, it is silenced.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -95; ReviewedOffsetDays = -90; ApprovedOffsetDays = -85
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-MON-001'
            Title = 'Monitoring alert review procedure'
            Description = 'How to triage the monitoring alerts that reach the support queue, including which are actionable and which are noise.'
            CategoryCode = 'MONI'; DocumentType = 'Runbook'
            AuthorCode = 'T-001'; ReviewDueOffsetDays = 70
            Keywords = 'monitoring, alert, threshold, triage, noise, suppression, escalation'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 2; Minor = 2; Status = 'Approved'
                    Title = 'Monitoring alert review procedure'
                    Summary = 'Alert triage sequence with the current suppression rules applied.'
                    ChangeSummary = 'Documented the maintenance-window suppression behaviour.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Every alert has three attributes that decide the response: the measured value, the threshold it crossed, and the duration it stayed crossed. A single spike is not actionable. Sustained crossing beyond the documented duration is. Check the maintenance-window calendar before acting, because suppressed alerts during a change window are expected. Record the alert identifier in the case so the pattern can be reviewed later.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -640; ReviewedOffsetDays = -630; ApprovedOffsetDays = -620
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-ESC-001'
            Title = 'Incident documentation standard'
            Description = 'What every case record must contain before it is closed or escalated, in the order the reader needs it.'
            CategoryCode = 'ESCA'; DocumentType = 'Policy'
            AuthorCode = 'T-005'; ReviewDueOffsetDays = 120
            Keywords = 'documentation, case notes, evidence, closure, escalation, standard'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Incident documentation standard'
                    Summary = 'Required content and ordering for incident records.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'An incident record must contain, in this order: the reported symptom in the reporter words, the verified symptom, the diagnostic steps performed with their results, the root cause or the reason it remains unknown, the action taken, and the verification that service was restored. A record that states only what was changed is not documentation, it is a changelog, and it does not help the next technician.'
                    CreatedByCode = 'T-005'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -300; ReviewedOffsetDays = -295; ApprovedOffsetDays = -290
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-ESC-002'
            Title = 'Salesforce case escalation criteria'
            Description = 'When a case must be escalated, to whom, and what evidence must accompany it.'
            CategoryCode = 'ESCA'; DocumentType = 'Policy'
            AuthorCode = 'T-005'; ReviewDueOffsetDays = 45
            Keywords = 'escalation, criteria, tier, vendor, evidence, salesforce, sla'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 2; Status = 'Approved'
                    Title = 'Salesforce case escalation criteria'
                    Summary = 'Escalation tiers, triggers and required evidence.'
                    ChangeSummary = 'Clarified that MTKM does not compute or enforce an SLA.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Escalate to the next tier when any of the following is true: the fault is reproducible and outside the platform boundary, the customer is a contracted priority account and service is fully down, or two diagnostic procedures have been completed without identifying a cause. Every escalation carries the case number, the completed procedure codes, the captures or traces obtained, and the exact question being asked of the receiving tier. Salesforce remains the system of record and the authority on priorities; this application stores references only and computes no service level.'
                    CreatedByCode = 'T-005'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -210; ReviewedOffsetDays = -200; ApprovedOffsetDays = -195
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-ESC-003'
            Title = 'Service restoration verification'
            Description = 'How to prove that service is genuinely restored rather than temporarily quiet.'
            CategoryCode = 'ESCA'; DocumentType = 'Checklist'
            AuthorCode = 'T-005'; ReviewDueOffsetDays = 30
            Keywords = 'restoration, verification, soak, test call, monitoring, closure'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Service restoration verification'
                    Summary = 'Evidence required before an incident is declared resolved.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'
                    FileLocation = ''
                    Content = 'Service is restored when the original symptom no longer reproduces, a fresh test call completes in both directions, and the related monitoring alerts have cleared for at least fifteen minutes. A device that stopped alarming because it is unreachable is not restored. Record the test call time, the participants and the alert clearance time in the case.'
                    CreatedByCode = 'T-005'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -60; ReviewedOffsetDays = -55; ApprovedOffsetDays = -50
                    IsCurrentPublished = $true
                }
            )
        }

        # ------------------------------------------------------------------
        # Plain reference documents (10). No procedure structure; each has two
        # revisions so the version history and revision workflow have material
        # that is not SOP-shaped. States are deliberately mixed to populate the
        # dashboard status distribution.
        # ------------------------------------------------------------------
        @{
            Code = 'DOC-VOIP-002'
            Title = 'Dial plan reference for the hosted voice platform'
            Description = 'Prefix conventions, destination classes and the transformation order applied by the platform.'
            CategoryCode = 'VOIP'; DocumentType = 'Reference'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 160
            Keywords = 'dial plan, prefix, destination class, transformation, national, international'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Archived'
                    Title = 'Dial plan reference'
                    Summary = 'First published dial plan reference.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Prefix conventions as originally published. Superseded by 2.0 after the national destination class was split.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -700; ReviewedOffsetDays = -690; ApprovedOffsetDays = -685
                    IsCurrentPublished = $false
                }
                @{
                    Major = 2; Minor = 0; Status = 'Approved'
                    Title = 'Dial plan reference for the hosted voice platform'
                    Summary = 'Current prefix conventions with the split national destination class.'
                    ChangeSummary = 'Split the national destination class and documented transformation order.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Transformation is applied in this order: strip the access prefix, apply the site-specific normalisation, then classify the destination. The national class is split into fixed and mobile because they carry different trunk profiles. International destinations require an authorisation class above the default; a rejection here is a permission problem and not a routing problem.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -120; ReviewedOffsetDays = -110; ApprovedOffsetDays = -105
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-VOIP-003'
            Title = 'Codec selection and bandwidth planning'
            Description = 'Which codec is used in which profile, and the bandwidth each requires with header overhead.'
            CategoryCode = 'VOIP'; DocumentType = 'Reference'
            AuthorCode = 'T-001'; ReviewDueOffsetDays = 260
            Keywords = 'codec, g711, g729, opus, bandwidth, overhead, dscp, planning'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Archived'
                    Title = 'Codec selection'
                    Summary = 'Initial codec guidance.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'G.711 everywhere. Superseded by 1.1, which introduces Opus for the softphone profile.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -900; ReviewedOffsetDays = -890; ApprovedOffsetDays = -885
                    IsCurrentPublished = $false
                }
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'Codec selection and bandwidth planning'
                    Summary = 'Codec per profile including the softphone Opus profile, with per-call bandwidth.'
                    ChangeSummary = 'Added the Opus softphone profile and the bandwidth table.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Desk phones use G.711a with a 64 kbit payload and roughly 87 kbit on the wire including headers. SBC trunks negotiate G.729 for constrained WAN links at roughly 31 kbit on the wire. The softphone profile negotiates Opus at 24 kbit with forward error correction enabled. Plan 100 kbit per concurrent desk-phone call and never plan to more than seventy percent of a link, because voice degrades sharply once a link queues.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -300; ReviewedOffsetDays = -290; ApprovedOffsetDays = -285
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-UCAA-001'
            Title = 'Softphone deployment guide'
            Description = 'Installation, network prerequisites and troubleshooting for the desktop softphone.'
            CategoryCode = 'UCAA'; DocumentType = 'Configuration Guide'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 85
            Keywords = 'softphone, ucaas, headset, presence, firewall, audio device, qos'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Archived'
                    Title = 'Softphone deployment guide'
                    Summary = 'Initial deployment guide.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Installation steps for the previous client generation. Superseded by 1.1 after the client rewrite.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -560; ReviewedOffsetDays = -550; ApprovedOffsetDays = -545
                    IsCurrentPublished = $false
                }
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'Softphone deployment guide'
                    Summary = 'Deployment guide for the current client, including media prerequisites.'
                    ChangeSummary = 'Rewritten for the current client and added the UDP media prerequisite.'
                    StorageType = 'LocalFile'; FileLocation = 'ucaas\DOC-UCAA-001-v1.1.txt'
                    Content = ''
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -140; ReviewedOffsetDays = -130; ApprovedOffsetDays = -125
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-UCAA-002'
            Title = 'Presence and messaging troubleshooting'
            Description = 'Diagnoses presence staleness and message delivery failures in the UCaaS client.'
            CategoryCode = 'UCAA'; DocumentType = 'Troubleshooting Guide'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 15
            Keywords = 'presence, messaging, ucaas, subscription, websocket, cache, sync'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Presence and messaging troubleshooting'
                    Summary = 'Baseline presence and messaging diagnostics.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Presence is propagated through a subscription channel. Stale presence usually means the subscription dropped and the client has not resubscribed; restarting the client rebuilds it. Message delivery failures are almost always a cached credential after a password change, so sign out and sign in rather than reinstalling.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -260; ReviewedOffsetDays = -250; ApprovedOffsetDays = -245
                    IsCurrentPublished = $true
                }
                @{
                    Major = 1; Minor = 1; Status = 'Under Review'
                    Title = 'Presence and messaging troubleshooting'
                    Summary = 'Adds the websocket keepalive case observed on laptops that sleep.'
                    ChangeSummary = 'Added the sleep and resume websocket case.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Presence is propagated through a subscription channel. Stale presence usually means the subscription dropped and the client has not resubscribed. On laptops that sleep, the websocket survives the sleep but the subscription does not, so presence appears stale until the next keepalive interval. Confirm by resuming and waiting, rather than by restarting the client.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -20; ReviewedOffsetDays = -12; ApprovedOffsetDays = 0
                    IsCurrentPublished = $false
                }
            )
        }

        @{
            Code = 'DOC-DEV-003'
            Title = 'Provisioning template reference'
            Description = 'The configuration parameters the provisioning service sets on each device family.'
            CategoryCode = 'DEVC'; DocumentType = 'Configuration Guide'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 320
            Keywords = 'provisioning, template, configuration, parameter, firmware, device family'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Archived'
                    Title = 'Provisioning template reference'
                    Summary = 'Initial template reference.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Parameter list for the first generation of templates. Superseded by 1.1 when HTTPS provisioning became the default.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -480; ReviewedOffsetDays = -470; ApprovedOffsetDays = -465
                    IsCurrentPublished = $false
                }
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'Provisioning template reference'
                    Summary = 'Current parameter set with HTTPS provisioning as the default transport.'
                    ChangeSummary = 'HTTPS provisioning default and the certificate validation note.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Every template sets the registrar, the transport, the codec list and the provisioning transport. HTTPS is the default; TFTP remains available only for devices that cannot validate a certificate. If a device downloads a configuration but ignores it, the usual cause is a parameter name that the firmware version does not recognise, which the device silently discards.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -180; ReviewedOffsetDays = -170; ApprovedOffsetDays = -165
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-DEV-004'
            Title = 'Conference device audio tuning'
            Description = 'Placement and tuning guidance for conference devices with expansion microphones.'
            CategoryCode = 'DEVC'; DocumentType = 'Configuration Guide'
            AuthorCode = 'T-003'; ReviewDueOffsetDays = 200
            Keywords = 'conference, microphone, placement, echo, gain, tuning, trio'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Conference device audio tuning'
                    Summary = 'Placement rules and gain settings for conference rooms.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Place the device centrally, at least one metre from any loudspeaker, and never against a reflective wall. Set the microphone gain so that a person speaking at normal volume from the far end of the table peaks around minus twelve decibels. If echo is reported, the cause is almost always placement or gain, not the platform.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -410; ReviewedOffsetDays = -400; ApprovedOffsetDays = -395
                    IsCurrentPublished = $true
                }
                @{
                    Major = 1; Minor = 1; Status = 'Draft'
                    Title = 'Conference device audio tuning'
                    Summary = 'Adds the dual-device room case.'
                    ChangeSummary = 'Draft: dual-device rooms and gain balancing between the two units.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Draft addition covering rooms that use two conference devices. Not yet reviewed.'
                    CreatedByCode = 'T-003'; ReviewedByCode = 0
                    CreatedOffsetDays = -5; ReviewedOffsetDays = 0; ApprovedOffsetDays = 0
                    IsCurrentPublished = $false
                }
            )
        }

        @{
            Code = 'DOC-MON-002'
            Title = 'Threshold catalogue for voice monitoring'
            Description = 'Every monitored metric, its warning and critical thresholds, and the action each implies.'
            CategoryCode = 'MONI'; DocumentType = 'Reference'
            AuthorCode = 'T-001'; ReviewDueOffsetDays = 55
            Keywords = 'monitoring, threshold, metric, warning, critical, action, catalogue'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Archived'
                    Title = 'Threshold catalogue'
                    Summary = 'Initial threshold catalogue.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Thresholds as first published. Superseded by 2.0 after the latency warning threshold was revised.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -760; ReviewedOffsetDays = -750; ApprovedOffsetDays = -745
                    IsCurrentPublished = $false
                }
                @{
                    Major = 2; Minor = 0; Status = 'Approved'
                    Title = 'Threshold catalogue for voice monitoring'
                    Summary = 'Current thresholds with the revised latency warning level.'
                    ChangeSummary = 'Latency warning raised to 120 ms after review of the alert history.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'Latency warns at 120 ms one-way and becomes critical at 200 ms sustained for five minutes. Jitter warns at 30 ms and becomes critical at 50 ms. Packet loss warns at one percent and becomes critical at three percent over any sixty-second window. Registration failure is critical immediately, because an unregistered endpoint cannot receive calls at all.'
                    CreatedByCode = 'T-001'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -230; ReviewedOffsetDays = -220; ApprovedOffsetDays = -215
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-ESC-004'
            Title = 'Evidence collection checklist for carrier escalation'
            Description = 'Exactly which artefacts a carrier ticket must carry for the ticket to be actionable.'
            CategoryCode = 'ESCA'; DocumentType = 'Checklist'
            AuthorCode = 'T-005'; ReviewDueOffsetDays = 100
            Keywords = 'carrier, escalation, evidence, capture, ladder, timestamps, ticket'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'Evidence collection checklist for carrier escalation'
                    Summary = 'Minimum evidence set for a carrier ticket.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'A carrier ticket must contain: the calling and called numbers as dialled, the exact UTC timestamps of the failed attempts, the SIP ladder diagram, the RTP capture if media was involved, the public source address, and the carrier circuit identifier. A ticket without timestamps and a ladder diagram will be returned, and the delay costs more than collecting the evidence properly.'
                    CreatedByCode = 'T-005'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -330; ReviewedOffsetDays = -320; ApprovedOffsetDays = -315
                    IsCurrentPublished = $false
                }
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'Evidence collection checklist for carrier escalation'
                    Summary = 'Adds the requirement to state the fault domain in the ticket subject.'
                    ChangeSummary = 'Added the fault-domain requirement in the ticket subject line.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'A carrier ticket must contain: the calling and called numbers as dialled, the exact UTC timestamps of the failed attempts, the SIP ladder diagram, the RTP capture if media was involved, the public source address, and the carrier circuit identifier. State the suspected fault domain in the subject line, because it routes the ticket to the correct queue on first receipt. A ticket without timestamps and a ladder diagram will be returned, and the delay costs more than collecting the evidence properly.'
                    CreatedByCode = 'T-005'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -90; ReviewedOffsetDays = -85; ApprovedOffsetDays = -80
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-SIP-005'
            Title = 'SIP response code reference'
            Description = 'The SIP response codes a support technician will meet, what each means in this platform, and the first action for each.'
            CategoryCode = 'SIPX'; DocumentType = 'Reference'
            AuthorCode = 'T-002'; ReviewDueOffsetDays = 230
            Keywords = 'sip, response code, 401, 403, 404, 408, 480, 486, 503, reference'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'SIP response code reference'
                    Summary = 'Response code meaning and first action.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = '401 means the challenge was not answered with credentials. 403 means credentials were accepted but the request is not permitted. 404 means the target is not provisioned. 408 means the request timed out with no answer, which is a transport problem rather than a dialling problem. 480 means the target is temporarily unavailable. 486 means the target is busy. 503 means the platform or trunk has no capacity. For each, the first action is to confirm the code from a trace rather than from the device display.'
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -350; ReviewedOffsetDays = -340; ApprovedOffsetDays = -335
                    IsCurrentPublished = $false
                }
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'SIP response code reference'
                    Summary = 'Adds 488 and the codec-negotiation note.'
                    ChangeSummary = 'Added 488 media negotiation failure.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = '401 means the challenge was not answered with credentials. 403 means credentials were accepted but the request is not permitted. 404 means the target is not provisioned. 408 means the request timed out with no answer, which is a transport problem rather than a dialling problem. 480 means the target is temporarily unavailable. 486 means the target is busy. 488 means no common media format was negotiated, which usually follows a codec list edit. 503 means the platform or trunk has no capacity. For each, the first action is to confirm the code from a trace rather than from the device display.'
                    CreatedByCode = 'T-002'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -100; ReviewedOffsetDays = -95; ApprovedOffsetDays = -90
                    IsCurrentPublished = $true
                }
            )
        }

        @{
            Code = 'DOC-NET-006'
            Title = 'SD-WAN path selection and voice quality'
            Description = 'How the SD-WAN policy chooses a path for voice, and what to check when quality degrades after a path change.'
            CategoryCode = 'NETW'; DocumentType = 'Reference'
            AuthorCode = 'T-004'; ReviewDueOffsetDays = 275
            Keywords = 'sd-wan, path selection, policy, probe, failover, voice quality, dscp'
            IsArchived = $false
            Versions = @(
                @{
                    Major = 1; Minor = 0; Status = 'Approved'
                    Title = 'SD-WAN path selection and voice quality'
                    Summary = 'Path selection policy and post-failover checks.'
                    ChangeSummary = 'Initial approved version.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'The SD-WAN probes each available path and picks the one that satisfies the voice policy: loss under one percent, latency under 120 ms and jitter under 30 ms. When a path change happens mid-call, the call may briefly degrade while the media re-establishes. If quality does not recover, confirm that the new path is the one the policy selected and not a fallback chosen because no path met the policy.'
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -160; ReviewedOffsetDays = -150; ApprovedOffsetDays = -145
                    IsCurrentPublished = $false
                }
                @{
                    Major = 1; Minor = 1; Status = 'Approved'
                    Title = 'SD-WAN path selection and voice quality'
                    Summary = 'Adds asymmetric path and DSCP remarking cases.'
                    ChangeSummary = 'Added asymmetric return path and DSCP remarking.'
                    StorageType = 'InlineText'; FileLocation = ''
                    Content = 'The SD-WAN probes each available path and picks the one that satisfies the voice policy: loss under one percent, latency under 120 ms and jitter under 30 ms. Two faults are difficult to see from one end: asymmetric return path, where the media returns over a different path than it left, and DSCP remarking at a provider boundary, which silently removes voice priority. Check the return path and the DSCP marking at both ends before concluding that the path selection policy is at fault.'
                    CreatedByCode = 'T-004'; ReviewedByCode = 'T-005'
                    CreatedOffsetDays = -70; ReviewedOffsetDays = -65; ApprovedOffsetDays = -60
                    IsCurrentPublished = $true
                }
            )
        }
    )
}
