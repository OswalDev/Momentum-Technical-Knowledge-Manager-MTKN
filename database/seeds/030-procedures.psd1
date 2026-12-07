<#
    MTKM seed data - Standard Operating Procedures
    ---------------------------------------------------------------------------
    ALL PROCEDURES ARE FICTIONAL ACADEMIC EXAMPLES written for this prototype.
    They describe a plausible VoIP / UCaaS support methodology; they are not the
    documented procedures of any real operator and must not be used to diagnose
    a production network.

    Shape
        Procedures[] : 20 entries, each tied to one SOP-backed document
            Steps[]  : ordered troubleshooting steps (Number starts at 1)
            Devices[]: device coverage as "Manufacturer|ModelName" pairs

    Every procedure is Approved and its document version carries
    IsCurrentPublished = True, so the seeded repository satisfies BR-15 (an
    approved procedure has at least one step) and BR-10.
#>
@{
    Procedures = @(

        # ==================================================================
        @{
            Code = 'SOP-SIP-001'; DocumentCode = 'DOC-SIP-001'; Status = 'Approved'
            EstimatedMinutes = 25
            Objective = 'Determine why an endpoint is not registered with the hosted voice platform and either restore registration or escalate with evidence.'
            Scope = 'Applies to desk phones, ATAs, softphones and gateways that should be registered to the hosted voice platform. Does not cover trunk registration, which is covered by SOP-SIP-004.'
            Symptoms = 'The endpoint shows no service, registration failed or a red icon. The extension is unreachable for internal and external calls. A previously working phone stops registering after a network or configuration change.'
            PossibleCauses = 'Transport blocked between endpoint and registrar; wrong registrar address or port; incorrect credentials or auth identifier; expired or invalid certificate on TLS; endpoint clock outside certificate validity; account disabled on the platform; provisioning not applied.'
            Prerequisites = 'The extension number and the site identifier. Access to the platform administration view for that account. The endpoint on the same network segment as the fault.'
            RequiredTools = 'Endpoint web interface or phone keypad menu; packet capture on the access switch port; platform registration status view; NTP status on the endpoint.'
            Escalation = 'Escalate to the platform team when the endpoint correctly sends REGISTER and receives a 5xx from the registrar. Escalate to the network team when no REGISTER leaves the site and the firewall policy has been confirmed correct.'
            Expected = 'The endpoint registers, shows the extension as available, and completes a test call in both directions.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Poly|VVX 450', 'Poly|Edge E350', 'AudioCodes|MP-114')
            Steps = @(
                @{ Number = 1; Title = 'Confirm the endpoint has a valid network address'; Instructions = 'Read the IP address, mask and gateway from the endpoint menu. Confirm the address belongs to the voice scope, not the data scope.'; ExpectedResult = 'An address inside the voice subnet with the voice VLAN gateway.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm the endpoint can reach the registrar'; Instructions = 'Ping the registrar name from the endpoint diagnostics if available. If not, capture traffic on the switch port and confirm the DNS query and the response.'; ExpectedResult = 'The registrar name resolves and the address is reachable.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Confirm the registrar address and transport'; Instructions = 'Compare the configured registrar, port and transport with the site profile in the platform. TLS requires port 5061 and a valid certificate chain.'; ExpectedResult = 'Configuration matches the site profile exactly.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Read the registration response code'; Instructions = 'Capture the REGISTER transaction. Identify whether a response was received and which code it carried.'; ExpectedResult = 'A response code is identified, or its absence is proven.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Interpret the response code'; Instructions = '401 indicates a challenge not answered with credentials. 403 indicates rejected credentials. 408 indicates no answer at all. A repeated 5xx is a platform-side condition.'; ExpectedResult = 'A cause category is identified from the response code.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Verify credentials and account state'; Instructions = 'Check the auth identifier, the secret and whether the account is enabled in the platform. Re-enter the secret rather than assuming it is correct.'; ExpectedResult = 'Credentials and account state confirmed.'; IsMandatory = $false }
                @{ Number = 7; Title = 'Verify the endpoint clock when using TLS'; Instructions = 'Read the endpoint date and time. A clock outside the certificate validity window produces a silent TLS failure.'; ExpectedResult = 'The endpoint clock is within one minute of the NTP source.'; IsMandatory = $false }
                @{ Number = 8; Title = 'Register and verify with a test call'; Instructions = 'Force a registration, confirm the platform shows the contact as registered, then place a test call in both directions.'; ExpectedResult = 'Registration present and two-way audio confirmed.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-RTP-001'; DocumentCode = 'DOC-RTP-001'; Status = 'Approved'
            EstimatedMinutes = 30
            Objective = 'Determine why a connected call has audio in only one direction and restore two-way media.'
            Scope = 'Applies to any call that completes signalling but carries media in one direction only. Covers SDP negotiation, NAT binding and asymmetric routing.'
            Symptoms = 'The call connects and rings, both parties answer, but only one party can be heard. The affected direction may be consistent or intermittent.'
            PossibleCauses = 'SDP offering an unreachable media address; one-way NAT binding because only the originating side sends media first; firewall permitting outbound but not inbound RTP; asymmetric return path; codec mismatch causing silent decode failure.'
            Prerequisites = 'The call time, the calling and called numbers, and which direction is silent. A capture point on both sides of the suspected boundary.'
            RequiredTools = 'Packet capture on the endpoint side and on the platform side; SDP inspection; firewall session table; RTP stream analysis.'
            Escalation = 'Escalate to the network team when media is proven to leave the platform and not arrive at the endpoint. Escalate to the platform team when the SDP contains an address that cannot be reached by design.'
            Expected = 'Both RTP streams are present and audible, verified by a fresh test call and by capture on both sides.'
            Devices = @('Cisco|CP-8841', 'Cisco|SPA112', 'Yealink|T54W', 'Poly|Trio C60', 'EdgeMarc|4550')
            Steps = @(
                @{ Number = 1; Title = 'Reproduce the fault with a controlled test call'; Instructions = 'Place a test call to a known extension and confirm the same direction is silent. Record time, numbers and the exact media behaviour.'; ExpectedResult = 'A reproducible one-way condition with known parameters.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm both signalling directions completed'; Instructions = 'Check the SIP ladder for INVITE, 200 OK and ACK in both directions. Signalling success is a precondition for this procedure.'; ExpectedResult = 'Signalling completed normally in both directions.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Inspect the SDP media address and port'; Instructions = 'Read the c= and m= lines in both offers. Identify the address each side expects media on, and whether the direction attribute is sendrecv.'; ExpectedResult = 'The media addresses and ports are identified for both directions.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Capture on the endpoint side'; Instructions = 'Capture on the switch port for the duration of the call. Confirm whether inbound RTP arrives at the endpoint at all.'; ExpectedResult = 'Presence or absence of inbound RTP is proven at the endpoint.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Capture on the platform side'; Instructions = 'Capture the same call at the platform boundary. Confirm whether the platform sends RTP toward the endpoint address.'; ExpectedResult = 'The boundary at which media stops is identified.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Check the firewall session for the RTP range'; Instructions = 'Inspect the session table for the negotiated ports. Confirm an inbound permit exists and the session has not been created as one-way only.'; ExpectedResult = 'The firewall state for the RTP ports is known.'; IsMandatory = $false }
                @{ Number = 7; Title = 'Check for an asymmetric return path'; Instructions = 'Compare the path taken by signalling and by media toward the endpoint. A different return path frequently arrives with an unusable source address.'; ExpectedResult = 'Path symmetry confirmed or asymmetry identified.'; IsMandatory = $false }
                @{ Number = 8; Title = 'Apply the corrective action and re-verify'; Instructions = 'Correct the identified cause, then repeat steps 4 and 5 on a fresh call and confirm audible two-way audio.'; ExpectedResult = 'Both RTP streams present and audible.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-NET-001'; DocumentCode = 'DOC-NET-001'; Status = 'Approved'
            EstimatedMinutes = 35
            Objective = 'Attribute reported packet loss to the local access layer, the WAN link or the carrier handover, so the correct team receives the fault.'
            Scope = 'Applies to complaints of choppy, robotic or dropped audio where loss is the suspected cause. Covers managed and unmanaged circuits.'
            Symptoms = 'Audio breaks up periodically. Reported MOS drops during peak hours. RTP sequence gaps visible in a capture.'
            PossibleCauses = 'Congested access uplink; duplex mismatch on the access port; QoS not marking or not honouring voice; WAN circuit loss; carrier handover fault; a single saturated device on the voice VLAN.'
            Prerequisites = 'The circuit identifier, the site name and the affected extension. Interface counters readable from the access switch and the edge router.'
            RequiredTools = 'Switch interface counters; router interface counters; long-duration capture or RTP analysis; circuit performance history if available.'
            Escalation = 'Escalate to the carrier when loss is proven on the handover interface and the local segments are clean. Escalate to the network team when loss is proven on an internal uplink.'
            Expected = 'The segment carrying loss is identified with counters or captures as evidence, and either corrected or escalated with that evidence.'
            Devices = @('Cisco|ISR 4331', 'EdgeMarc|4550', 'EdgeMarc|4806', 'Adtran|SDX 6300')
            Steps = @(
                @{ Number = 1; Title = 'Establish the loss pattern'; Instructions = 'Ask when loss occurs and whether it is continuous or bursty. A pattern tied to busy hours points at congestion rather than a hard fault.'; ExpectedResult = 'A time pattern and affected scope are recorded.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Read the access port counters'; Instructions = 'Read input and output errors, discards and queue drops on the switch port serving the endpoint. Clear counters and re-read after five minutes.'; ExpectedResult = 'Access-port error and drop counters are known.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Verify port speed and duplex'; Instructions = 'Confirm the negotiated speed and duplex on the access port. A duplex mismatch produces late collisions and loss under load.'; ExpectedResult = 'Speed and duplex are consistent and correct.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Confirm QoS marking on ingress'; Instructions = 'Inspect the DSCP marking applied to voice traffic at the access edge. Unmarked traffic is queued behind bulk data.'; ExpectedResult = 'Voice is marked with the expected DSCP at ingress.'; IsMandatory = $false }
                @{ Number = 5; Title = 'Read the upstream interface counters'; Instructions = 'Read the counters on the uplink toward the WAN. Compare against the access port to localise the loss.'; ExpectedResult = 'Presence or absence of loss on the internal uplink is proven.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Capture across the suspected segment'; Instructions = 'Capture simultaneously on the inside and outside of the suspect interface. Compare RTP sequence numbers to quantify loss per segment.'; ExpectedResult = 'Loss is quantified for the suspected segment.'; IsMandatory = $true }
                @{ Number = 7; Title = 'Read the handover interface statistics'; Instructions = 'Read the WAN-facing interface for loss, and compare with the carrier circuit identifier. This is the evidence a carrier ticket requires.'; ExpectedResult = 'Handover-side loss is measured or excluded.'; IsMandatory = $true }
                @{ Number = 8; Title = 'Record findings and route the fault'; Instructions = 'Document the segment carrying loss, the measurement method and the values. Raise the escalation to the owning team with that evidence attached.'; ExpectedResult = 'The fault is attributed and routed with evidence.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-RTP-002'; DocumentCode = 'DOC-RTP-002'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Measure latency at the correct points and decide whether the measured delay justifies an escalation.'
            Scope = 'Applies to complaints of delay, talk-over or slow turn-taking on a call. Does not cover one-way audio, which is covered by SOP-RTP-001.'
            Symptoms = 'Parties speak over each other. Noticeable delay between speaking and being heard. Reported MOS falling with rising round-trip time.'
            PossibleCauses = 'Satellite or long-haul path; queueing delay on a saturated uplink; excess jitter buffer depth; a path change to a longer route; a device inserting artificial delay.'
            Prerequisites = 'The call time, the endpoints involved and the physical path between them. The ability to measure from both endpoints.'
            RequiredTools = 'Round-trip and one-way delay measurement; RTP analysis for one-way delay; path trace; jitter buffer state on the endpoint.'
            Escalation = 'Escalate to the network or carrier team when measured one-way delay exceeds 200 ms sustained and the local segments are not congested.'
            Expected = 'Delay measured at both ends, compared with the thresholds, and either explained or escalated.'
            Devices = @('Cisco|CP-8841', 'Poly|VVX 450', 'EdgeMarc|4806', 'Adtran|SDX 6300')
            Steps = @(
                @{ Number = 1; Title = 'Quantify the reported delay'; Instructions = 'Ask the reporter to describe the delay in practical terms, for example whether they hear the other party before finishing a sentence.'; ExpectedResult = 'The delay is characterised by the reporter.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Measure round-trip time between endpoints'; Instructions = 'Measure round-trip time from each endpoint toward the other during a live call. Record three samples at least one minute apart.'; ExpectedResult = 'Three consistent round-trip samples are recorded.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Measure one-way delay from the capture'; Instructions = 'Use the RTP timestamps and the capture timestamps to estimate one-way delay in each direction. Report the larger value.'; ExpectedResult = 'One-way delay estimated per direction.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Compare with the documented thresholds'; Instructions = 'Compare against the threshold catalogue: warning at 120 ms one-way, critical at 200 ms sustained for five minutes.'; ExpectedResult = 'The measurement is classified against the thresholds.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Check for queueing on the path'; Instructions = 'Read interface utilisation and queue drops along the measured path. Sustained utilisation above seventy percent explains delay without any fault.'; ExpectedResult = 'Queueing is confirmed or excluded as the cause.'; IsMandatory = $false }
                @{ Number = 6; Title = 'Check the endpoint jitter buffer depth'; Instructions = 'Read the current buffer depth on the endpoint. A fixed deep buffer adds delay even when the network is clean.'; ExpectedResult = 'Buffer contribution to delay is known.'; IsMandatory = $false }
                @{ Number = 7; Title = 'Trace the path and compare against expectation'; Instructions = 'Trace the media path and confirm it matches the designed topology. A path change after a failover often explains a sudden delay increase.'; ExpectedResult = 'Path confirmed or an unexpected detour identified.'; IsMandatory = $false }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-RTP-003'; DocumentCode = 'DOC-RTP-003'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Decide whether reported choppy audio is a network jitter condition or an endpoint buffer condition.'
            Scope = 'Applies to intermittent, bursty audio impairment where packet loss and delay have been excluded as primary causes.'
            Symptoms = 'Audio is choppy or gappy but intelligible. The reported jitter figure is low while the complaint is severe. Impairment appears in bursts.'
            PossibleCauses = 'Sustained jitter above the buffer tolerance; buffer underrun on a device with a shallow fixed buffer; bursty loss below the loss threshold; a Wi-Fi link on the endpoint; CPU contention on a softphone host.'
            Prerequisites = 'A capture of the affected call and the current jitter buffer mode on the endpoint.'
            RequiredTools = 'RTP jitter analysis; endpoint buffer configuration; Wi-Fi survey if the endpoint is wireless; host performance counters for a softphone.'
            Escalation = 'Escalate to the network team when jitter is sustained above 50 ms and the local segment is not the source. Escalate to the device vendor when the endpoint buffer cannot be adjusted and loss is absent.'
            Expected = 'Jitter and buffer behaviour are measured, the dominant contributor is identified, and the correct change is applied.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Yealink|W60B', 'Poly|Trio C60')
            Steps = @(
                @{ Number = 1; Title = 'Confirm the impairment is bursty rather than continuous'; Instructions = 'Ask the reporter whether the impairment comes in bursts or is constant. Continuous impairment is usually loss or delay, not jitter.'; ExpectedResult = 'Impairment pattern characterised.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Measure jitter over the call duration'; Instructions = 'Compute mean and peak jitter from the capture. A single peak is not a defect; a sustained mean above 30 ms is.'; ExpectedResult = 'Mean and peak jitter recorded.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Read the endpoint buffer mode'; Instructions = 'Determine whether the endpoint uses a fixed or adaptive buffer, and its configured depth. Adaptive buffering masks moderate jitter.'; ExpectedResult = 'Buffer mode and depth known.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Correlate buffer mode with the complaint'; Instructions = 'If jitter is moderate and the endpoint uses a shallow fixed buffer, the buffer is the likely cause. If jitter is high and the buffer is adaptive, the network is the likely cause.'; ExpectedResult = 'A dominant contributor is identified.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Check the endpoint link type'; Instructions = 'For a wireless endpoint, survey the channel and the signal. A wireless link is the most common cause of bursty jitter on an otherwise clean network.'; ExpectedResult = 'Link type and wireless quality known.'; IsMandatory = $false }
                @{ Number = 6; Title = 'Apply the change and re-test'; Instructions = 'Enable adaptive buffering or correct the wireless condition, then repeat the measurement on a fresh call.'; ExpectedResult = 'Impairment reduced or eliminated on re-test.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-SIP-002'; DocumentCode = 'DOC-SIP-002'; Status = 'Approved'
            EstimatedMinutes = 25
            Objective = 'Determine where an inbound call is lost: at the carrier, at the platform, or at the destination endpoint.'
            Scope = 'Applies to inbound calls to a published number that do not reach the intended destination. Does not cover outbound failures.'
            Symptoms = 'A caller reports the number rings out, is busy, or reaches the wrong destination. The intended extension never rings.'
            PossibleCauses = 'Carrier not delivering the INVITE; DID not mapped to a service; translation error producing a wrong target; destination endpoint unregistered; media gateway unavailable; capacity exhausted.'
            Prerequisites = 'The dialled number exactly as the caller dialled it, the time of the failure in UTC, and the expected destination extension.'
            RequiredTools = 'Trunk-side SIP ladder diagram; platform DID translation table; registration state of the destination; media gateway health.'
            Escalation = 'Escalate to the carrier only with a ladder diagram proving no INVITE was delivered. Escalate to the platform team for a 5xx response from the platform itself.'
            Expected = 'The stage at which the call is lost is identified and either corrected or escalated with the ladder diagram as evidence.'
            Devices = @('Cisco|CUBE', 'AudioCodes|Mediant 800', 'EdgeMarc|4550')
            Steps = @(
                @{ Number = 1; Title = 'Confirm the dialled number and the expected destination'; Instructions = 'Record the number as the caller dialled it, including any prefix they used. Confirm which extension should have rung.'; ExpectedResult = 'Dialled digits and expected destination agreed.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Search the trunk trace for the INVITE'; Instructions = 'Search the trunk-side trace for the dialled number within the reported time window. Determine whether an INVITE arrived at all.'; ExpectedResult = 'Presence or absence of the inbound INVITE is proven.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Act on an absent INVITE'; Instructions = 'If no INVITE arrived, stop. The fault is upstream of the platform and belongs to the carrier. Capture the evidence and escalate per SOP-ESC-004.'; ExpectedResult = 'Carrier-side responsibility established with evidence.'; IsMandatory = $false }
                @{ Number = 4; Title = 'Read the platform response to a delivered INVITE'; Instructions = 'Identify the response code returned. 404 indicates the DID is not mapped. 480 or 503 indicates the destination or gateway is unavailable.'; ExpectedResult = 'A response code and therefore a cause category is identified.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Verify the DID translation'; Instructions = 'Inspect the mapping from the dialled number to the destination. Confirm no stale entry redirects it elsewhere.'; ExpectedResult = 'The mapping points at the intended destination.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Verify the destination is registered and reachable'; Instructions = 'Confirm the destination endpoint is registered and, if the call traverses a gateway, that the gateway is healthy.'; ExpectedResult = 'Destination availability confirmed.'; IsMandatory = $true }
                @{ Number = 7; Title = 'Test and confirm'; Instructions = 'Place an inbound test call from an external line and confirm the correct destination rings and completes with two-way audio.'; ExpectedResult = 'Inbound call reaches the correct destination with two-way audio.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-SIP-003'; DocumentCode = 'DOC-SIP-003'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Determine why an extension cannot place a call, using the SIP response to separate authorisation, dial plan and capacity causes.'
            Scope = 'Applies to outbound call failures from any endpoint type. Does not cover inbound failures.'
            Symptoms = 'The user reports that calls do not go through. Some destinations work and others do not. A destination class fails consistently.'
            PossibleCauses = 'Destination class not permitted for the extension; trunk credentials rejected; no trunk capacity; dial plan prefix mismatch; the endpoint registered but the account suspended.'
            Prerequisites = 'The dialled number, the extension placing the call and the response the user saw or heard.'
            RequiredTools = 'SIP trace for the attempt; dial plan definition; trunk credential state; trunk capacity counters.'
            Escalation = 'Escalate to the platform team for 5xx responses from the platform. Escalate to the carrier for 5xx responses from the trunk provider with the trace attached.'
            Expected = 'The cause category is identified from the response code and either corrected or escalated.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Poly|VVX 450', 'Cisco|CUBE')
            Steps = @(
                @{ Number = 1; Title = 'Record the dialled digits and the transformed digits'; Instructions = 'Capture the number as dialled and the number after transformation. A mismatch here explains most failures without further work.'; ExpectedResult = 'Dialled and transformed digits recorded.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Locate the response code'; Instructions = 'Find the final response for the attempt in the trace. Ignore provisional responses.'; ExpectedResult = 'Final response code identified.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Interpret 403 as an authorisation cause'; Instructions = 'A 403 means the extension is not permitted to dial that destination class. Check the class assigned to the extension, not the trunk.'; ExpectedResult = 'Authorisation cause confirmed or excluded.'; IsMandatory = $false }
                @{ Number = 4; Title = 'Interpret 407 as a trunk credential cause'; Instructions = 'A 407 means the trunk rejected the credentials. Verify the trunk auth identifier and secret with the provider record.'; ExpectedResult = 'Credential cause confirmed or excluded.'; IsMandatory = $false }
                @{ Number = 5; Title = 'Interpret 503 as a capacity or availability cause'; Instructions = 'A 503 means no trunk or gateway capacity was available. Read trunk channel utilisation at the time of the attempt.'; ExpectedResult = 'Capacity cause confirmed or excluded.'; IsMandatory = $false }
                @{ Number = 6; Title = 'Verify the dial plan for the destination class'; Instructions = 'If the response does not match the above, inspect the prefix rules for the destination class and confirm the transformation output is a valid number.'; ExpectedResult = 'Dial plan correctness confirmed or a defect identified.'; IsMandatory = $false }
                @{ Number = 7; Title = 'Correct and re-test'; Instructions = 'Apply the identified correction and place a test call to a number in the affected class.'; ExpectedResult = 'Outbound call completes with two-way audio.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-DEV-001'; DocumentCode = 'DOC-DEV-001'; Status = 'Approved'
            EstimatedMinutes = 30
            Objective = 'Bring a new or replacement desk phone online by verifying each layer from power delivery to registration.'
            Scope = 'Applies to desk phones and conference devices that never come online, or come online without registering. Does not cover a previously working phone that stopped registering; use SOP-SIP-001 for that.'
            Symptoms = 'The phone displays no service, is stuck on a provisioning screen, or boots to a default configuration. No extension number appears.'
            PossibleCauses = 'No PoE power on the port; port on the wrong VLAN; DHCP option for provisioning missing or wrong; provisioning service unreachable; firewall blocking the provisioning transport; firmware incompatible with the template.'
            Prerequisites = 'The switch port, the voice VLAN identifier, the provisioning service address and the expected device model.'
            RequiredTools = 'Switch port configuration; DHCP scope inspection; endpoint boot log if available; provisioning service access log.'
            Escalation = 'Escalate to the network team when the port and DHCP are proven correct and the device still cannot reach the provisioning service.'
            Expected = 'The device powers up, downloads its configuration, registers, and completes a test call.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Poly|VVX 450', 'Poly|Edge E350', 'Yealink|W60B')
            Steps = @(
                @{ Number = 1; Title = 'Confirm power delivery'; Instructions = 'Confirm the port provides PoE at the expected class, or that the device has a working power supply. A device that flickers is a power problem, not a network problem.'; ExpectedResult = 'Stable power delivery confirmed.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm the port VLAN configuration'; Instructions = 'Read the access VLAN and the voice VLAN on the port. The voice VLAN must be present and advertised.'; ExpectedResult = 'Port carries the correct voice VLAN.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Confirm the device received a voice-scope address'; Instructions = 'Read the address from the device. It must be inside the voice scope, not the data scope.'; ExpectedResult = 'Address is from the voice scope.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Confirm the provisioning option is delivered'; Instructions = 'Inspect the DHCP lease for the provisioning option. A missing option leaves the device with no configuration source.'; ExpectedResult = 'Provisioning option present in the lease.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Confirm the provisioning service is reachable'; Instructions = 'From the voice VLAN, request the configuration file from the provisioning service. Confirm a successful response and the expected content.'; ExpectedResult = 'Configuration file retrievable from the voice VLAN.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Confirm the template matches the device family'; Instructions = 'Check that the template assigned to the device matches its model and firmware. A mismatched parameter set is silently discarded.'; ExpectedResult = 'Template and device family match.'; IsMandatory = $false }
                @{ Number = 7; Title = 'Confirm registration after provisioning'; Instructions = 'Once the configuration is applied, confirm the extension registers and place a test call in both directions.'; ExpectedResult = 'Device registered with two-way audio.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-NET-002'; DocumentCode = 'DOC-NET-002'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Determine whether a name resolution failure is on the endpoint, the local resolver or the authoritative zone.'
            Scope = 'Applies to endpoints that cannot resolve the platform service name. Does not cover general internet resolution problems.'
            Symptoms = 'The endpoint reports the registrar as unresolved. Registration fails with a name error. Resolution works from the engineer workstation but not from the site.'
            PossibleCauses = 'Local resolver not forwarding; stale negative cache entry; wrong DNS server configured in the voice scope; SRV record missing for the service; authoritative zone change not propagated.'
            Prerequisites = 'The service name, the resolver address configured in the voice scope, and access to a host on the voice VLAN.'
            RequiredTools = 'Query tooling on a voice VLAN host; SRV and A record inspection; resolver cache inspection.'
            Escalation = 'Escalate to the platform team only when the authoritative records are wrong. A local resolver problem is not a platform fault.'
            Expected = 'The resolver stage at which resolution fails is identified and corrected.'
            Devices = @('Cisco|ISR 4331', 'EdgeMarc|4550', 'Adtran|SDX 6300')
            Steps = @(
                @{ Number = 1; Title = 'Confirm the failure from the voice VLAN'; Instructions = 'Run the lookup from a host on the voice VLAN, not from the engineer workstation. The fault is almost always path or resolver specific.'; ExpectedResult = 'Failure reproduced from the affected network.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Identify the configured resolver'; Instructions = 'Read the DNS server delivered by DHCP for the voice scope. A resolver that does not exist on this network explains the failure immediately.'; ExpectedResult = 'Configured resolver identified and reachable.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Query the SRV record directly'; Instructions = 'Query the SRV record for the service against the configured resolver and then against a known good resolver. Compare the answers.'; ExpectedResult = 'Difference between resolvers established or excluded.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Check for a cached negative answer'; Instructions = 'Inspect the resolver cache for a negative entry for the name. A cached negative answer survives the correction that caused it.'; ExpectedResult = 'Cache state known.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Flush and retest'; Instructions = 'Flush the resolver cache and repeat the lookup. Do not change authoritative records to work around a local cache.'; ExpectedResult = 'Resolution succeeds after the flush.'; IsMandatory = $false }
                @{ Number = 6; Title = 'Verify the endpoint recovers'; Instructions = 'Force the endpoint to re-resolve and confirm registration completes.'; ExpectedResult = 'Endpoint registered.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-NET-003'; DocumentCode = 'DOC-NET-003'; Status = 'Approved'
            EstimatedMinutes = 15
            Objective = 'Verify that the voice DHCP scope delivers the address, gateway and provisioning options a voice device requires.'
            Scope = 'Applies before any device-level investigation when a voice device misbehaves on the network.'
            Symptoms = 'Devices obtain addresses from the wrong scope. Devices obtain an address but no provisioning. Devices renew during calls.'
            PossibleCauses = 'Voice and data scopes overlapping; missing provisioning option; wrong default gateway in the scope; lease time too short; a rogue DHCP server on the segment.'
            Prerequisites = 'The scope definition and the address a device actually received.'
            RequiredTools = 'DHCP scope configuration; lease inspection; packet capture of the DHCP exchange.'
            Escalation = 'Escalate to the network team when the scope is correct and a rogue server is suspected.'
            Expected = 'Scope correctness verified for address, gateway, provisioning option and lease duration.'
            Devices = @('Cisco|ISR 4331', 'EdgeMarc|4550')
            Steps = @(
                @{ Number = 1; Title = 'Compare the received address against the voice scope'; Instructions = 'Confirm the address is inside the voice scope and not the data scope. This single check explains most new-deployment failures.'; ExpectedResult = 'Address is inside the voice scope.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm the default gateway'; Instructions = 'Compare the gateway delivered with the voice VLAN interface address.'; ExpectedResult = 'Gateway is the voice VLAN interface.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Confirm the provisioning option'; Instructions = 'Inspect the lease for the provisioning option and confirm it points at the current provisioning service.'; ExpectedResult = 'Provisioning option present and correct.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Confirm the lease duration'; Instructions = 'Check the lease time. A lease measured in minutes causes renewals that interrupt calls.'; ExpectedResult = 'Lease duration appropriate for voice devices.'; IsMandatory = $false }
                @{ Number = 5; Title = 'Check for a competing DHCP server'; Instructions = 'Capture the DHCP exchange and confirm only the intended server answered the request.'; ExpectedResult = 'Single authoritative server confirmed.'; IsMandatory = $false }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-NET-004'; DocumentCode = 'DOC-NET-004'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Verify that voice and data segmentation is correct at the port and at the uplink.'
            Scope = 'Applies to new ports, re-cabled ports and sites reporting that voice traffic appears on the data network.'
            Symptoms = 'A phone registers but is addressed from the data scope. Voice traffic crosses the data VLAN. Phones and PCs share a broadcast domain unexpectedly.'
            PossibleCauses = 'Voice VLAN not advertised by LLDP-MED; access port carrying the voice VLAN untagged; uplink native VLAN set to the voice VLAN; missing trunk permit for the voice VLAN.'
            Prerequisites = 'The switch port configuration and the uplink trunk configuration.'
            RequiredTools = 'Switch configuration inspection; LLDP neighbour output; VLAN membership verification.'
            Escalation = 'Escalate to the network team owning the switch when the configuration does not match the standard.'
            Expected = 'Port and uplink segmentation matches the voice network standard.'
            Devices = @('Cisco|ISR 4331', 'EdgeMarc|4550', 'Adtran|SDX 6300')
            Steps = @(
                @{ Number = 1; Title = 'Read the access port configuration'; Instructions = 'Confirm the data VLAN is untagged and the voice VLAN is tagged on the access port.'; ExpectedResult = 'Port segmentation matches the standard.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm LLDP-MED advertises the voice VLAN'; Instructions = 'Check the LLDP neighbour output for the voice VLAN advertisement. Without it, a handset does not switch VLAN automatically.'; ExpectedResult = 'Voice VLAN advertised to the device.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Read the uplink trunk configuration'; Instructions = 'Confirm the voice VLAN is permitted on the uplink and carried tagged.'; ExpectedResult = 'Voice VLAN permitted and tagged on the uplink.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Confirm the native VLAN is not the voice VLAN'; Instructions = 'A voice VLAN used as the native VLAN leaks untagged voice traffic onto every port in the tree.'; ExpectedResult = 'Native VLAN is the data VLAN.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Verify from the device'; Instructions = 'Confirm the device is addressed in the voice scope and that its traffic is tagged as expected in a capture.'; ExpectedResult = 'Device behaviour matches the configuration.'; IsMandatory = $false }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-NET-005'; DocumentCode = 'DOC-NET-005'; Status = 'Approved'
            EstimatedMinutes = 25
            Objective = 'Verify that a customer firewall and NAT device permit hosted voice correctly, and identify whether NAT or filtering is the cause of a media fault.'
            Scope = 'Applies to any site where endpoints sit behind a customer-managed firewall. Covers port requirements, ALG behaviour and session timeouts.'
            Symptoms = 'Registration succeeds but calls have no audio. Calls drop after a fixed interval. Audio works inbound but not outbound, or the reverse.'
            PossibleCauses = 'Inbound RTP not permitted; SIP ALG rewriting addresses incorrectly; session timeout shorter than the registration or media interval; hairpin NAT not enabled for internal-to-internal calls through the public address.'
            Prerequisites = 'The firewall model and configuration access. The documented port matrix for the platform.'
            RequiredTools = 'Firewall policy and session table; capture inside and outside the firewall; platform port matrix.'
            Escalation = 'Escalate to the customer network owner. This application documents the requirement; it does not manage the customer firewall.'
            Expected = 'The firewall permits the documented ports, the ALG is disabled or correctly configured, and a test call carries two-way media.'
            Devices = @('Cisco|ISR 4331', 'EdgeMarc|4550', 'EdgeMarc|4806', 'Adtran|SDX 6300')
            Steps = @(
                @{ Number = 1; Title = 'Confirm the signalling path works'; Instructions = 'Confirm registration and call setup complete. If signalling fails, this is not the procedure to use.'; ExpectedResult = 'Signalling confirmed working.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Compare open ports against the matrix'; Instructions = 'Check the firewall policy against the platform port matrix for signalling and the RTP range. A partially open range produces intermittent failure.'; ExpectedResult = 'Port permissions match the matrix.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Check whether the SIP ALG is enabled'; Instructions = 'Locate the ALG setting. A misbehaving ALG rewrites addresses in a way the platform cannot reconcile; disabling it is usually correct for hosted voice.'; ExpectedResult = 'ALG state known and appropriate.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Check session timeouts'; Instructions = 'Compare the UDP session timeout with the registration and media intervals. A timeout shorter than the keepalive closes the pinhole mid-call.'; ExpectedResult = 'Timeouts longer than the keepalive interval.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Check hairpin NAT for internal calls'; Instructions = 'If internal calls traverse the public address, confirm hairpin NAT is enabled. Without it, internal calls connect with no audio.'; ExpectedResult = 'Hairpin behaviour understood for this site.'; IsMandatory = $false }
                @{ Number = 6; Title = 'Capture inside and outside the firewall'; Instructions = 'Capture a failing call on both sides. Compare the media addresses in the SDP with the addresses actually used on the wire.'; ExpectedResult = 'The rewriting point is identified.'; IsMandatory = $true }
                @{ Number = 7; Title = 'Re-test after the change'; Instructions = 'After correcting the firewall, place a fresh call and confirm two-way audio for at least two minutes.'; ExpectedResult = 'Two-way audio sustained.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-RTP-004'; DocumentCode = 'DOC-RTP-004'; Status = 'Approved'
            EstimatedMinutes = 30
            Objective = 'Read an RTP capture systematically so that stream continuity, SSRC stability and codec agreement are all verified before any conclusion is drawn.'
            Scope = 'Applies whenever a packet capture of a voice call is available. This is the analytical procedure other media procedures depend on.'
            Symptoms = 'Audio is described as noise, garbled, robotic or absent. A capture exists but has not been interpreted.'
            PossibleCauses = 'Absent RTP in one direction; payload type mismatch with the negotiated codec; SSRC changing mid-stream; severe loss or reordering; the capture taken at a point that does not carry media.'
            Prerequisites = 'A capture covering the full call, taken at a point that carries both media directions.'
            RequiredTools = 'Capture analysis tooling capable of decoding RTP; the negotiated SDP for the same call.'
            Escalation = 'Escalate only after the capture has been read in full. A conclusion drawn from one stream is usually wrong.'
            Expected = 'A per-direction statement of stream presence, codec agreement and continuity, with the numbers that support it.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Poly|VVX 450', 'Cisco|CUBE', 'AudioCodes|Mediant 800')
            Steps = @(
                @{ Number = 1; Title = 'Confirm the capture point carries media'; Instructions = 'Confirm both RTP streams appear in the capture at all. A capture taken on the signalling path often carries no media and proves nothing.'; ExpectedResult = 'Both stream directions visible, or the capture point corrected.'; IsMandatory = $true }
                @{ Number = 2; Title = 'List the streams by source and destination'; Instructions = 'Enumerate the RTP streams with their source and destination addresses and ports. There must be exactly one stream per direction for a normal call.'; ExpectedResult = 'Stream inventory matches the call topology.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Verify payload types against the negotiated codec'; Instructions = 'Compare the payload type in the RTP header with the codec negotiated in the SDP. A mismatch produces audio that decodes as noise.'; ExpectedResult = 'Payload types agree with the SDP.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Check SSRC stability'; Instructions = 'Confirm the SSRC remains constant for the life of the stream. A changing SSRC means the media source restarted.'; ExpectedResult = 'SSRC constant per stream.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Quantify loss, reordering and jitter'; Instructions = 'Read sequence-number gaps and compute loss, reordering and jitter per stream. Report the numbers rather than an impression.'; ExpectedResult = 'Per-stream loss, reordering and jitter measured.'; IsMandatory = $true }
                @{ Number = 6; Title = 'State a conclusion per direction'; Instructions = 'Write one sentence per direction stating whether media was present, correctly encoded and continuous. Only then attribute a cause.'; ExpectedResult = 'A per-direction conclusion supported by the measurements.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-VOIP-001'; DocumentCode = 'DOC-VOIP-001'; Status = 'Approved'
            EstimatedMinutes = 45
            Objective = 'Verify that a new site delivers the contracted hosted PBX feature set before acceptance is signed.'
            Scope = 'Applies to new site turn-up and to sites that have had a platform or numbering change. This is an acceptance checklist, not a diagnostic procedure.'
            Symptoms = 'A site is reported as live but users find features missing. Acceptance was signed without a recorded test of each feature.'
            PossibleCauses = 'Feature not enabled on the account; hunt group misconfigured; auto attendant timeout unsuitable; voicemail notification address wrong; forwarding rules pointing at the wrong destination.'
            Prerequisites = 'The contracted feature list for the site, the extension allocation and a test external line.'
            RequiredTools = 'Platform administration view; two test extensions; one external test line; an acceptance record form.'
            Escalation = 'Escalate to the platform provisioning team for features that cannot be enabled from the administration view.'
            Expected = 'Every contracted feature is tested and recorded as passing, or recorded as failing with a case raised.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Poly|VVX 450', 'Poly|Trio C60', 'Yealink|W60B')
            Steps = @(
                @{ Number = 1; Title = 'Obtain the contracted feature list'; Instructions = 'Read the contracted features for the site. Do not test from memory or from a template belonging to another site.'; ExpectedResult = 'The feature list to be tested is agreed in writing.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Test inbound and outbound on every extension'; Instructions = 'Place one inbound and one outbound call per extension and confirm two-way audio. Record the extension and the result.'; ExpectedResult = 'Every extension passes both directions.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Test internal extension dialling'; Instructions = 'Place calls between extensions and confirm the correct destination rings and audio is two-way.'; ExpectedResult = 'Internal dialling correct for the tested pairs.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Test hunt group distribution'; Instructions = 'Call the hunt group number repeatedly and confirm calls distribute according to the configured strategy.'; ExpectedResult = 'Distribution matches the configured strategy.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Test the auto attendant'; Instructions = 'Call the main number and confirm the greeting plays, the menu responds to digits and the timeout behaves as configured.'; ExpectedResult = 'Auto attendant answers, routes and times out correctly.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Test voicemail delivery and notification'; Instructions = 'Leave a message and confirm it is retrievable and that the notification reaches the configured address.'; ExpectedResult = 'Message delivered and notification received.'; IsMandatory = $true }
                @{ Number = 7; Title = 'Test call forwarding internally and externally'; Instructions = 'Enable forwarding to an internal and then an external destination and confirm each works, then disable it.'; ExpectedResult = 'Forwarding correct in both directions.'; IsMandatory = $true }
                @{ Number = 8; Title = 'Record the acceptance result'; Instructions = 'Record pass or fail per item with the time and the tester. A partially completed record is not an acceptance.'; ExpectedResult = 'A complete acceptance record exists.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-SIP-004'; DocumentCode = 'DOC-SIP-004'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Prove a SIP trunk is serviceable before declaring it available to carry customer traffic.'
            Scope = 'Applies to new trunk turn-up, after a provider change, and after any change to the edge session border controller.'
            Symptoms = 'Trunk appears configured but calls fail. Intermittent trunk failures with no obvious pattern. A trunk that worked before a change no longer does.'
            PossibleCauses = 'Trunk credentials wrong or not registered; OPTIONS keepalive unanswered; transport blocked to the provider; certificate problem on TLS; capacity not provisioned on the provider side.'
            Prerequisites = 'The trunk identifier, the provider contact, and access to the session border controller configuration.'
            RequiredTools = 'Trunk registration state; OPTIONS ping capability; SIP trace on the trunk side; test call plan.'
            Escalation = 'Escalate to the provider with the trace showing the exact failure, in the order specified by SOP-ESC-004.'
            Expected = 'Registration or authentication succeeds, OPTIONS is answered within the threshold, and a test call completes with two-way audio.'
            Devices = @('Cisco|CUBE', 'AudioCodes|Mediant 800', 'EdgeMarc|4550', 'EdgeMarc|4806')
            Steps = @(
                @{ Number = 1; Title = 'Confirm trunk registration or authentication'; Instructions = 'Read the trunk state from the session border controller. Confirm it reports registered or authenticated rather than failed.'; ExpectedResult = 'Trunk state is healthy.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm OPTIONS is answered within 500 ms'; Instructions = 'Send an OPTIONS keepalive and measure the response time. Consistent timeouts indicate a transport problem, not a credential problem.'; ExpectedResult = 'OPTIONS answered within the threshold.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Confirm the transport and port'; Instructions = 'Check that the transport and port match the provider requirement. A TLS trunk pointed at a UDP port fails in a way that looks like a credential problem.'; ExpectedResult = 'Transport and port correct.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Place an outbound test call'; Instructions = 'Call a known external number and confirm the provider accepts the call and audio is two-way.'; ExpectedResult = 'Outbound call completes with two-way audio.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Place an inbound test call'; Instructions = 'Call a number presented on this trunk from an external line and confirm it reaches the intended destination.'; ExpectedResult = 'Inbound call completes with two-way audio.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Record the trunk as serviceable or escalate'; Instructions = 'If any of the three conditions fails, stop and escalate with the trace. A trunk that passes only two of three conditions is not serviceable.'; ExpectedResult = 'Trunk accepted or escalated with evidence.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-DEV-002'; DocumentCode = 'DOC-DEV-002'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Reboot a voice device in a controlled way and prove it returned to service, rather than merely assuming a reboot fixed the fault.'
            Scope = 'Applies to handsets, media gateways and session border controllers. Never applies to a device carrying live calls without the customer agreement.'
            Symptoms = 'A device is unresponsive to its interface. A configuration change requires a restart. A fault is intermittent and a restart is proposed as a workaround.'
            PossibleCauses = 'Memory exhaustion on the device; a hung process; an incomplete provisioning cycle; a firmware update pending activation.'
            Prerequisites = 'Confirmation that the device carries no live calls, and the current configuration captured before the reboot.'
            RequiredTools = 'Device interface or console; platform registration view; a test call to a known extension.'
            Escalation = 'Escalate to the vendor when the device fails to return to service after a controlled reboot.'
            Expected = 'The device returns, obtains its configuration, registers, and completes a test call in both directions.'
            Devices = @('Cisco|CP-8841', 'Yealink|T54W', 'Poly|VVX 450', 'Cisco|CUBE', 'AudioCodes|Mediant 800', 'EdgeMarc|4806')
            Steps = @(
                @{ Number = 1; Title = 'Capture the current state before rebooting'; Instructions = 'Record the configuration, the registration state and any error counters. A reboot destroys the evidence, so capture first.'; ExpectedResult = 'Pre-reboot state recorded.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Confirm no live calls on the device'; Instructions = 'Read the active call count. Rebooting a device with live calls drops them and turns a small fault into an outage.'; ExpectedResult = 'Active call count is zero.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Reboot and observe the boot sequence'; Instructions = 'Reboot and watch the boot sequence through to completion. Note any stage that stalls or repeats.'; ExpectedResult = 'Boot sequence completes.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Confirm the address and configuration'; Instructions = 'Confirm the device obtained the expected address and downloaded the expected configuration.'; ExpectedResult = 'Address and configuration as expected.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Confirm registration'; Instructions = 'Confirm the device registers and the platform shows it as available.'; ExpectedResult = 'Registration present.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Complete a test call in both directions'; Instructions = 'Place an inbound and an outbound test call and confirm two-way audio. A device that registers but cannot carry audio is not fixed.'; ExpectedResult = 'Two-way audio verified in both directions.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-MON-001'; DocumentCode = 'DOC-MON-001'; Status = 'Approved'
            EstimatedMinutes = 15
            Objective = 'Triage a monitoring alert reaching the support queue so that actionable alerts are acted on and expected noise is dismissed with a reason.'
            Scope = 'Applies to every alert generated by the platform monitoring layer and routed to the support queue.'
            Symptoms = 'An alert appears in the queue with a metric name and a threshold. The same alert recurs for many devices. An alert arrives during a planned change window.'
            PossibleCauses = 'A genuine threshold breach; a suppressed change window not reflected in the calendar; a monitoring probe losing its own connectivity; a threshold set below the operating norm.'
            Prerequisites = 'The alert identifier, the measured value, the threshold and the duration the threshold was exceeded.'
            RequiredTools = 'Monitoring console; maintenance-window calendar; the threshold catalogue.'
            Escalation = 'Escalate to the platform team when the same alert recurs without an identified cause, because a recurring alert is a threshold design problem.'
            Expected = 'The alert is either acted on with a documented action, or dismissed with a documented reason and a threshold review request.'
            Devices = @('Cisco|CUBE', 'EdgeMarc|4806', 'AudioCodes|Mediant 800')
            Steps = @(
                @{ Number = 1; Title = 'Read the measured value, threshold and duration'; Instructions = 'An alert is defined by all three. A single spike without duration is not actionable and should not consume a case.'; ExpectedResult = 'All three attributes recorded.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Check the maintenance-window calendar'; Instructions = 'Confirm whether a change window was in progress. Suppressed alerts during a window are expected and require no action.'; ExpectedResult = 'Maintenance state known.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Determine whether the alert is actionable'; Instructions = 'Compare the duration against the documented duration in the threshold catalogue. Only a sustained breach is actionable.'; ExpectedResult = 'Actionability decided.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Correlate against other alerts'; Instructions = 'Check whether the same alert affected many devices at once. Simultaneous alerts across devices usually indicate a shared dependency, not many faults.'; ExpectedResult = 'Shared-dependency pattern identified or excluded.'; IsMandatory = $false }
                @{ Number = 5; Title = 'Record the alert identifier in the case'; Instructions = 'Always record the alert identifier so the pattern can be reviewed later. An unrecorded alert cannot be trended.'; ExpectedResult = 'Alert identifier present in the case record.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Act or dismiss with a reason'; Instructions = 'Either take the documented action for the metric, or dismiss with a written reason and a request to review the threshold.'; ExpectedResult = 'A decision and its reason are recorded.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-ESC-001'; DocumentCode = 'DOC-ESC-001'; Status = 'Approved'
            EstimatedMinutes = 10
            Objective = 'Produce a case record that a different technician can act on without asking the original engineer what happened.'
            Scope = 'Applies to every case before it is closed or escalated. This is a documentation standard, not a technical procedure.'
            Symptoms = 'A case contains only what was changed. A colleague cannot reconstruct the fault from the record. A recurring fault has no history because the notes are unusable.'
            PossibleCauses = 'Notes written at the end from memory; symptom recorded as the engineer interpretation rather than the reporter words; verification step skipped because the user stopped responding.'
            Prerequisites = 'The case, and the notes taken during the interaction.'
            RequiredTools = 'The case record itself.'
            Escalation = 'Not applicable. This procedure produces the record other procedures depend on.'
            Expected = 'A record containing the six required sections in order, sufficient for another technician to continue the work.'
            Devices = @('Cisco|CP-8841', 'Cisco|CUBE', 'EdgeMarc|4806')
            Steps = @(
                @{ Number = 1; Title = 'Record the reported symptom in the reporter words'; Instructions = 'Quote the reporter. Their phrasing often contains the discriminator that a paraphrase removes.'; ExpectedResult = 'The reported symptom is present verbatim.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Record the verified symptom'; Instructions = 'State what you observed, separately from what you were told. The two are frequently different.'; ExpectedResult = 'The verified symptom is present and distinct.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Record the diagnostic steps with results'; Instructions = 'List each step performed and what it returned. A step without a result is not evidence.'; ExpectedResult = 'Steps and results are enumerated.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Record the root cause or why it remains unknown'; Instructions = 'If the cause is unknown, say so and state what has been excluded. An honest unknown is more useful than a guess.'; ExpectedResult = 'Cause stated or exclusions listed.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Record the action taken'; Instructions = 'State precisely what was changed, on which device, and by whom.'; ExpectedResult = 'The action is unambiguous.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Record the verification of restoration'; Instructions = 'State how service was proven restored. A record without verification is not an incident record.'; ExpectedResult = 'Verification evidence present.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-ESC-002'; DocumentCode = 'DOC-ESC-002'; Status = 'Approved'
            EstimatedMinutes = 15
            Objective = 'Decide whether a case must be escalated, to which tier, and assemble the evidence the receiving tier requires.'
            Scope = 'Applies to every case at the point where the current tier can no longer progress. This application stores references to Salesforce cases; it does not compute or enforce a service level.'
            Symptoms = 'A case has consumed the expected effort without a cause. A customer is fully down. The fault is reproducible outside the platform boundary.'
            PossibleCauses = 'Fault outside the platform boundary; a contracted priority account fully down; two diagnostic procedures completed without identifying a cause; a defect requiring vendor engagement.'
            Prerequisites = 'The case number, the procedures already completed with their codes, and whatever captures or traces have been obtained.'
            RequiredTools = 'The case record; the completed procedure codes; available captures and traces.'
            Escalation = 'This procedure produces the escalation itself. Salesforce remains the system of record and the authority on priority.'
            Expected = 'An escalation containing the case number, the completed procedures, the evidence and the exact question being asked.'
            Devices = @('Cisco|CP-8841', 'Cisco|CUBE', 'AudioCodes|Mediant 800', 'EdgeMarc|4806')
            Steps = @(
                @{ Number = 1; Title = 'Confirm an escalation trigger is met'; Instructions = 'Check the three documented triggers: reproducible outside the boundary, priority account fully down, or two procedures completed without a cause. Do not escalate on effort alone.'; ExpectedResult = 'A specific trigger is identified.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Record the completed procedure codes'; Instructions = 'List the procedure codes completed and their outcome. The receiving tier must know what has already been excluded.'; ExpectedResult = 'Procedure codes and outcomes recorded.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Attach the evidence actually obtained'; Instructions = 'Attach the captures, traces and counters obtained. Do not attach an assertion in place of evidence.'; ExpectedResult = 'Evidence attached.'; IsMandatory = $true }
                @{ Number = 4; Title = 'State the exact question being asked'; Instructions = 'Write the specific question for the receiving tier, for example whether a specific response code originates from their platform. A vague escalation returns unactioned.'; ExpectedResult = 'A single specific question stated.'; IsMandatory = $true }
                @{ Number = 5; Title = 'State the suspected fault domain in the subject'; Instructions = 'Put the suspected domain in the subject so the escalation routes to the correct queue on first receipt.'; ExpectedResult = 'Subject carries the fault domain.'; IsMandatory = $true }
                @{ Number = 6; Title = 'Record the escalation in the case'; Instructions = 'Record the escalation reference in the case record so the history is complete.'; ExpectedResult = 'Escalation reference present in the case.'; IsMandatory = $true }
            )
        }

        # ==================================================================
        @{
            Code = 'SOP-ESC-003'; DocumentCode = 'DOC-ESC-003'; Status = 'Approved'
            EstimatedMinutes = 20
            Objective = 'Prove that service is genuinely restored before an incident is closed, rather than temporarily quiet.'
            Scope = 'Applies to every incident closure and to every change made to resolve a reported fault.'
            Symptoms = 'An incident is proposed for closure because the user stopped reporting. A device stopped alarming because it became unreachable.'
            PossibleCauses = 'The original symptom not re-tested; verification done by the wrong party; monitoring alerts not yet cleared; a workaround that suppresses the symptom without restoring service.'
            Prerequisites = 'A description of the original symptom and a way to reproduce it.'
            RequiredTools = 'A test call in both directions; the monitoring console; the alert clearance history.'
            Escalation = 'Not applicable. If verification fails, the incident is not resolved and the case remains open.'
            Expected = 'The original symptom no longer reproduces, a fresh test call completes in both directions, and related alerts have been clear for at least fifteen minutes.'
            Devices = @('Cisco|CP-8841', 'Cisco|CUBE', 'EdgeMarc|4806', 'AudioCodes|Mediant 800')
            Steps = @(
                @{ Number = 1; Title = 'Re-test the original symptom'; Instructions = 'Attempt to reproduce the original symptom exactly as it was reported. A different test does not verify the same fault.'; ExpectedResult = 'The original symptom no longer reproduces.'; IsMandatory = $true }
                @{ Number = 2; Title = 'Complete a fresh test call in both directions'; Instructions = 'Place a new call and confirm two-way audio. Use a call placed after the change, not one that was already up.'; ExpectedResult = 'Two-way audio on a fresh call.'; IsMandatory = $true }
                @{ Number = 3; Title = 'Confirm related alerts have cleared'; Instructions = 'Read the monitoring console for the related metrics. Confirm they have been clear for at least fifteen minutes.'; ExpectedResult = 'Alerts clear for fifteen minutes or more.'; IsMandatory = $true }
                @{ Number = 4; Title = 'Confirm the device is reachable, not merely silent'; Instructions = 'Confirm the device still reports to monitoring. A device that stopped alarming because it is unreachable is not restored.'; ExpectedResult = 'Device reporting to monitoring.'; IsMandatory = $true }
                @{ Number = 5; Title = 'Record the verification evidence'; Instructions = 'Record the test call time, the participants and the alert clearance time in the case. This is the evidence of restoration.'; ExpectedResult = 'Verification evidence recorded in the case.'; IsMandatory = $true }
            )
        }
    )
}
