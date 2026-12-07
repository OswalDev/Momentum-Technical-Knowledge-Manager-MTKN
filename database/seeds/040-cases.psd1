<#
    MTKM seed data - Salesforce reference cases and their procedure links
    ---------------------------------------------------------------------------
    ALL CASES ARE FICTIONAL. Account names, contact names, case numbers and
    Salesforce identifiers are invented for this academic prototype. They do not
    correspond to any real customer, person or Salesforce organisation.

    Salesforce remains the system of record for these cases. MTKM stores a
    reference and the knowledge that was used; it does not compute or enforce a
    service level, and it never writes back to Salesforce.

    Shape
        Cases[]        : 30 references
        Associations[] : 40 case-to-procedure links (many-to-many)

    Identifiers
        CaseNumber   four leading zeros then a sequence, stored as text so the
                     zeros survive (BR-26)
        SalesforceId exactly 18 characters, the native Salesforce width

    Stored versus scenario fields
        tblReferenceCases is a deliberately limited read-only projection of a
        Salesforce case: see the table comment in 001_CreateTables.sql. The
        columns it holds are

            SalesforceID, CaseNumber, CaseSubject, CaseDescription,
            CaseStatus, CasePriority, CategoryID, CreatedDate, ClosedDate,
            SourceModifiedAt, ImportedAt, IsArchived

        The fields below are therefore SCENARIO ANNOTATIONS, not columns. They
        are kept because they explain why each case exists and what the
        knowledge base learned from it, and Test-SeedData.ps1 checks them for
        internal consistency, but Seed-Database.ps1 does not persist them:

            OwnerCode, AccountName, ContactName, CaseType, Origin, Resolution

        Adding them to the schema is a deliberate future decision, not an
        oversight. Until then the loader ignores them rather than inventing
        storage the contract does not define.
#>
@{
    Cases = @(

        # ============ First half: incidents closed in the last quarter ======
        @{
            CaseNumber = '00001001'; SalesforceId = '5001A000001Ab01QAA'
            Subject = 'Desk phone will not register after office move'
            Status = 'Closed'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Meridian Freight Co'; ContactName = 'A. Whitfield'
            OpenedOffsetDays = -46; ClosedOffsetDays = -44
            Description = 'Site contact reports three handsets showing no service after the desks were relocated over the weekend. Other handsets on the same floor are working.'
            Resolution = 'All three ports had been re-patched to a data-only switch stack. Repatching to the voice stack restored registration. Recorded as a cabling error, not a platform fault.'
        }
        @{
            CaseNumber = '00001002'; SalesforceId = '5001A000001Ab02QAA'
            Subject = 'One-way audio on inbound calls only'
            Status = 'Closed'; Priority = 'Critical'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Halcyon Clinics'; ContactName = 'B. Nakamura'
            OpenedOffsetDays = -44; ClosedOffsetDays = -42
            Description = 'Inbound callers cannot hear the reception desk, but the desk can hear callers. Outbound calls are unaffected. Started after a firewall firmware update.'
            Resolution = 'The firmware update re-enabled the SIP ALG, which rewrote the SDP media address toward an unreachable internal address. Disabling the ALG restored two-way audio for inbound calls.'
        }
        @{
            CaseNumber = '00001003'; SalesforceId = '5001A000001Ab03QAA'
            Subject = 'Choppy audio every afternoon between 14:00 and 16:00'
            Status = 'Closed'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-004'
            AccountName = 'Ardent Retail Group'; ContactName = 'C. Delacroix'
            OpenedOffsetDays = -41; ClosedOffsetDays = -34
            Description = 'Audio breaks up in bursts every weekday afternoon. Morning calls are clean. No change to the site configuration in the preceding month.'
            Resolution = 'Capture across the access uplink showed loss only on the inside interface during the busy window. A backup job was saturating the same uplink. Voice QoS was not applied on the uplink. Applied the voice queue and moved the backup window.'
        }
        @{
            CaseNumber = '00001004'; SalesforceId = '5001A000001Ab04QAA'
            Subject = 'External calls fail from one department only'
            Status = 'Closed'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Beacon Property Trust'; ContactName = 'D. Achebe'
            OpenedOffsetDays = -38; ClosedOffsetDays = -37
            Description = 'All extensions in the lettings team get a rejection tone on external calls. Internal calls work. Other departments can call out normally.'
            Resolution = 'The lettings extensions had been moved to a call class that excludes the national destination class in error. A 403 was present in the trace for every attempt. Corrected the assigned class.'
        }
        @{
            CaseNumber = '00001005'; SalesforceId = '5001A000001Ab05QAA'
            Subject = 'New handset stuck on provisioning screen'
            Status = 'Closed'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-003'
            AccountName = 'Cobalt Manufacturing'; ContactName = 'E. Lindqvist'
            OpenedOffsetDays = -36; ClosedOffsetDays = -36
            Description = 'A replacement handset boots and displays the provisioning screen indefinitely. The previous handset on the same port worked before it failed.'
            Resolution = 'The device received a voice-scope address but the DHCP provisioning option was absent from the lease for that scope. The option had been removed during a scope edit. Restored the option and the device provisioned on the next boot.'
        }
        @{
            CaseNumber = '00001006'; SalesforceId = '5001A000001Ab06QAA'
            Subject = 'Calls drop after exactly thirty minutes'
            Status = 'Closed'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-004'
            AccountName = 'Driftwood Hotels'; ContactName = 'F. Marchetti'
            OpenedOffsetDays = -33; ClosedOffsetDays = -31
            Description = 'Long calls consistently drop at the thirty minute mark. Short calls are unaffected. No pattern by destination.'
            Resolution = 'The customer firewall UDP session timeout was set to thirty minutes, which closed the media pinhole mid-call. Raised the timeout above the media keepalive interval and the drop stopped.'
        }
        @{
            CaseNumber = '00001007'; SalesforceId = '5001A000001Ab07QAA'
            Subject = 'Conference room audio has echo at the far end'
            Status = 'Closed'; Priority = 'Low'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Emberline Media'; ContactName = 'G. Sandoval'
            OpenedOffsetDays = -31; ClosedOffsetDays = -29
            Description = 'Remote participants report hearing themselves back when the large conference room is used. Smaller rooms are fine.'
            Resolution = 'The conference device was placed against a glass wall and directly beneath a ceiling loudspeaker. Repositioned the unit and reduced the microphone gain. Echo resolved without any platform change.'
        }
        @{
            CaseNumber = '00001008'; SalesforceId = '5001A000001Ab08QAA'
            Subject = 'Inbound number rings out for all callers'
            Status = 'Closed'; Priority = 'Critical'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Foundation Legal'; ContactName = 'H. Petrov'
            OpenedOffsetDays = -29; ClosedOffsetDays = -28
            Description = 'The main published number stops ringing at the switchboard. Internal calls are unaffected and outbound works.'
            Resolution = 'The DID translation for the main number had been changed to a target extension that no longer exists. No INVITE appeared on the extension side and the platform returned 404. Restored the mapping to the switchboard hunt group.'
        }
        @{
            CaseNumber = '00001009'; SalesforceId = '5001A000001Ab09QAA'
            Subject = 'Latency complaint from a single remote site'
            Status = 'Closed'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-004'
            AccountName = 'Granite Utilities'; ContactName = 'I. Bergstrom'
            OpenedOffsetDays = -27; ClosedOffsetDays = -22
            Description = 'Users at one site report talking over each other. The same users experience no delay when working from home.'
            Resolution = 'One-way delay measured at 168 ms from the site, with the local segments clean. The site had failed over to a secondary path two weeks earlier and had not failed back. Restoring the primary path returned delay to 71 ms.'
        }
        @{
            CaseNumber = '00001010'; SalesforceId = '5001A000001Ab10QAA'
            Subject = 'Softphone has no audio after laptop sleep'
            Status = 'Closed'; Priority = 'Low'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Harborview Schools'; ContactName = 'J. Okonkwo'
            OpenedOffsetDays = -25; ClosedOffsetDays = -24
            Description = 'After the laptop resumes from sleep the softphone shows connected but carries no audio until it is restarted.'
            Resolution = 'The audio device binding is lost on resume. The client does not rebind automatically. Documented the restart as the workaround and raised a vendor defect reference.'
        }
        @{
            CaseNumber = '00001011'; SalesforceId = '5001A000001Ab11QAA'
            Subject = 'Trunk shows registered but every call fails'
            Status = 'Closed'; Priority = 'Critical'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Ironbark Mining'; ContactName = 'K. Vasquez'
            OpenedOffsetDays = -23; ClosedOffsetDays = -23
            Description = 'After a provider maintenance window the trunk reports registered but no call completes in either direction.'
            Resolution = 'The provider had moved to TLS and the trunk was still pointed at the UDP port. Registration succeeded against a legacy listener. Corrected the transport and port; both directions worked immediately.'
        }
        @{
            CaseNumber = '00001012'; SalesforceId = '5001A000001Ab12QAA'
            Subject = 'Presence shows colleagues as offline'
            Status = 'Closed'; Priority = 'Low'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Juniper Foods'; ContactName = 'L. Ferreira'
            OpenedOffsetDays = -21; ClosedOffsetDays = -19
            Description = 'Several users show as offline to colleagues while their own client appears connected. Messaging works.'
            Resolution = 'The subscription channel had dropped on a subset of clients after a network change and had not resubscribed. Restarting the affected clients rebuilt the subscription. No platform defect.'
        }
        @{
            CaseNumber = '00001013'; SalesforceId = '5001A000001Ab13QAA'
            Subject = 'New site acceptance found hunt group not distributing'
            Status = 'Closed'; Priority = 'Medium'; CaseType = 'Problem'; Origin = 'Phone'
            OwnerCode = 'T-003'
            AccountName = 'Keystone Insurance'; ContactName = 'M. Adeyemi'
            OpenedOffsetDays = -19; ClosedOffsetDays = -17
            Description = 'During acceptance testing the main number always rang the first extension regardless of whether it was busy.'
            Resolution = 'The hunt group strategy was set to first available instead of the contracted round robin. Corrected the strategy and repeated the full acceptance checklist. All items passed on the second run.'
        }
        @{
            CaseNumber = '00001014'; SalesforceId = '5001A000001Ab14QAA'
            Subject = 'Packet loss reported on all calls from one floor'
            Status = 'Closed'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-004'
            AccountName = 'Lantern Software'; ContactName = 'N. Horvath'
            OpenedOffsetDays = -17; ClosedOffsetDays = -14
            Description = 'Every call involving a handset on the third floor breaks up. Other floors are unaffected.'
            Resolution = 'The third floor access switch uplink had negotiated at half duplex after a cable replacement. Late collisions appeared only under load. Replacing the cable restored full duplex and the loss stopped.'
        }
        @{
            CaseNumber = '00001015'; SalesforceId = '5001A000001Ab15QAA'
            Subject = 'Cannot dial international numbers'
            Status = 'Closed'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-002'
            AccountName = 'Mosaic Logistics'; ContactName = 'O. Brennan'
            OpenedOffsetDays = -15; ClosedOffsetDays = -14
            Description = 'The export team cannot dial international numbers. National calls work. The team dialled international numbers successfully last month.'
            Resolution = 'A call class change intended for a different team had been applied to the export team. The trace showed 403 from the platform. Reverted the class assignment and confirmed with a test call.'
        }

        # ============ Second half: mixed statuses, including open work =======
        @{
            CaseNumber = '00001016'; SalesforceId = '5001A000001Ab16QAA'
            Subject = 'Intermittent registration loss every few hours'
            Status = 'In Progress'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Northwind Traders'; ContactName = 'P. Sorenson'
            OpenedOffsetDays = -13; ClosedOffsetDays = 0
            Description = 'One handset loses registration for two to three minutes several times a day and recovers without intervention.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001017'; SalesforceId = '5001A000001Ab17QAA'
            Subject = 'Echo reported only on calls between two specific sites'
            Status = 'In Progress'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Orchard Health Partners'; ContactName = 'Q. Iversen'
            OpenedOffsetDays = -12; ClosedOffsetDays = 0
            Description = 'Calls between the two largest sites have echo. Calls from either site to any other destination are clean.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001018'; SalesforceId = '5001A000001Ab18QAA'
            Subject = 'Monitoring alert storm after probe relocation'
            Status = 'In Progress'; Priority = 'Medium'; CaseType = 'Problem'; Origin = 'Monitoring'
            OwnerCode = 'T-001'
            AccountName = 'Pinecrest Utilities'; ContactName = 'R. Almeida'
            OpenedOffsetDays = -11; ClosedOffsetDays = 0
            Description = 'After the monitoring probe was moved, latency alerts fire for most devices at once several times a day, then clear.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001019'; SalesforceId = '5001A000001Ab19QAA'
            Subject = 'Calls to one destination class fail at peak hours'
            Status = 'In Progress'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Quarry Lane Foods'; ContactName = 'S. Duarte'
            OpenedOffsetDays = -10; ClosedOffsetDays = 0
            Description = 'National calls fail with a fast busy between 09:00 and 10:00 and again between 16:00 and 17:00. Outside those windows calls succeed.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001020'; SalesforceId = '5001A000001Ab20QAA'
            Subject = 'Handset audio too quiet in an open plan area'
            Status = 'In Progress'; Priority = 'Low'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Ravenswood Media'; ContactName = 'T. Kalinowski'
            OpenedOffsetDays = -9; ClosedOffsetDays = 0
            Description = 'Users in the open plan area report callers sound quiet even at maximum handset volume. Headset users report no problem.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001021'; SalesforceId = '5001A000001Ab21QAA'
            Subject = 'Unable to retrieve voicemail from an external line'
            Status = 'In Progress'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-002'
            AccountName = 'Silverbrook Legal'; ContactName = 'U. Petrakis'
            OpenedOffsetDays = -8; ClosedOffsetDays = 0
            Description = 'Voicemail can be retrieved from an internal extension but not by dialling in from a mobile. The prompt does not answer.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001022'; SalesforceId = '5001A000001Ab22QAA'
            Subject = 'ATA on an analogue line has no dial tone'
            Status = 'In Progress'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-003'
            AccountName = 'Thornbury Care Homes'; ContactName = 'V. Mbeki'
            OpenedOffsetDays = -7; ClosedOffsetDays = 0
            Description = 'The ATA serving the lift telephone provides no dial tone. The ATA shows registered in the platform.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001023'; SalesforceId = '5001A000001Ab23QAA'
            Subject = 'Repeated OPTIONS timeouts on a new trunk'
            Status = 'New'; Priority = 'High'; CaseType = 'Incident'; Origin = 'Monitoring'
            OwnerCode = 'T-002'
            AccountName = 'Underwood Freight'; ContactName = 'W. Lindgren'
            OpenedOffsetDays = -6; ClosedOffsetDays = 0
            Description = 'A newly provisioned trunk answers the first OPTIONS request and then times out on subsequent ones.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001024'; SalesforceId = '5001A000001Ab24QAA'
            Subject = 'Phone books show stale entries after directory change'
            Status = 'New'; Priority = 'Low'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Verity Publishing'; ContactName = 'X. Nakagawa'
            OpenedOffsetDays = -5; ClosedOffsetDays = 0
            Description = 'Handset directory entries still show colleagues who left two weeks ago and omit new starters.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001025'; SalesforceId = '5001A000001Ab25QAA'
            Subject = 'Audio gains differ between two identical handsets'
            Status = 'New'; Priority = 'Low'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-003'
            AccountName = 'Westgate Clinics'; ContactName = 'Y. Aliyev'
            OpenedOffsetDays = -4; ClosedOffsetDays = 0
            Description = 'Two handsets of the same model and firmware on the same site have noticeably different speaker volume at the same setting.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001026'; SalesforceId = '5001A000001Ab26QAA'
            Subject = 'Registration fails only over the wireless network'
            Status = 'New'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Phone'
            OwnerCode = 'T-004'
            AccountName = 'Yardley Manufacturing'; ContactName = 'Z. Kowalski'
            OpenedOffsetDays = -3; ClosedOffsetDays = 0
            Description = 'Wireless handsets fail to register on one access point but work on the others in the same building.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001027'; SalesforceId = '5001A000001Ab27QAA'
            Subject = 'Duplicate extension appearing in the hunt group'
            Status = 'New'; Priority = 'Medium'; CaseType = 'Incident'; Origin = 'Email'
            OwnerCode = 'T-002'
            AccountName = 'Ashcombe Hotels'; ContactName = 'A. Fournier'
            OpenedOffsetDays = -2; ClosedOffsetDays = 0
            Description = 'One extension receives a disproportionate share of hunt group calls. The configuration shows it once in the group.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001028'; SalesforceId = '5001A000001Ab28QAA'
            Subject = 'Documented procedure does not match the current platform'
            Status = 'New'; Priority = 'Low'; CaseType = 'Problem'; Origin = 'Internal'
            OwnerCode = 'T-005'
            AccountName = 'Internal'; ContactName = 'Knowledge Management'
            OpenedOffsetDays = -2; ClosedOffsetDays = 0
            Description = 'A technician reports that a step in the registration procedure refers to a menu that has moved. The procedure needs a revision.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001029'; SalesforceId = '5001A000001Ab29QAA'
            Subject = 'Suspected stale DID mapping for a closed office'
            Status = 'New'; Priority = 'Low'; CaseType = 'Problem'; Origin = 'Internal'
            OwnerCode = 'T-005'
            AccountName = 'Internal'; ContactName = 'Numbering Administration'
            OpenedOffsetDays = -1; ClosedOffsetDays = 0
            Description = 'A number belonging to a closed office may still be mapped and could receive calls intended for the former site.'
            Resolution = ''
        }
        @{
            CaseNumber = '00001030'; SalesforceId = '5001A000001Ab30QAA'
            Subject = 'Request to add device coverage to a procedure'
            Status = 'New'; Priority = 'Low'; CaseType = 'Problem'; Origin = 'Internal'
            OwnerCode = 'T-005'
            AccountName = 'Internal'; ContactName = 'Knowledge Management'
            OpenedOffsetDays = -1; ClosedOffsetDays = 0
            Description = 'A newly purchased conference device is not listed as covered by the audio tuning procedure. Coverage needs extending.'
            Resolution = ''
        }
    )

    Associations = @(
        @{ CaseNumber = '00001001'; ProcedureCode = 'SOP-SIP-001'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001001'; ProcedureCode = 'SOP-NET-004'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001002'; ProcedureCode = 'SOP-RTP-001'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001002'; ProcedureCode = 'SOP-NET-005'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001002'; ProcedureCode = 'SOP-RTP-004'; Outcome = 'Supporting analysis' }
        @{ CaseNumber = '00001003'; ProcedureCode = 'SOP-NET-001'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001004'; ProcedureCode = 'SOP-SIP-003'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001005'; ProcedureCode = 'SOP-DEV-001'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001005'; ProcedureCode = 'SOP-NET-003'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001006'; ProcedureCode = 'SOP-NET-005'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001007'; ProcedureCode = 'SOP-VOIP-001'; Outcome = 'Supporting analysis' }
        @{ CaseNumber = '00001008'; ProcedureCode = 'SOP-SIP-002'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001009'; ProcedureCode = 'SOP-RTP-002'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001010'; ProcedureCode = 'SOP-RTP-001'; Outcome = 'Cause not identified' }
        @{ CaseNumber = '00001011'; ProcedureCode = 'SOP-SIP-004'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001012'; ProcedureCode = 'SOP-DEV-002'; Outcome = 'Workaround applied' }
        @{ CaseNumber = '00001013'; ProcedureCode = 'SOP-VOIP-001'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001014'; ProcedureCode = 'SOP-NET-001'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001015'; ProcedureCode = 'SOP-SIP-003'; Outcome = 'Root cause identified' }
        @{ CaseNumber = '00001016'; ProcedureCode = 'SOP-SIP-001'; Outcome = 'In progress' }
        @{ CaseNumber = '00001016'; ProcedureCode = 'SOP-NET-002'; Outcome = 'Cause excluded' }
        @{ CaseNumber = '00001016'; ProcedureCode = 'SOP-NET-003'; Outcome = 'Cause excluded' }
        @{ CaseNumber = '00001017'; ProcedureCode = 'SOP-RTP-003'; Outcome = 'In progress' }
        @{ CaseNumber = '00001017'; ProcedureCode = 'SOP-RTP-004'; Outcome = 'In progress' }
        @{ CaseNumber = '00001018'; ProcedureCode = 'SOP-MON-001'; Outcome = 'In progress' }
        @{ CaseNumber = '00001019'; ProcedureCode = 'SOP-SIP-003'; Outcome = 'In progress' }
        @{ CaseNumber = '00001019'; ProcedureCode = 'SOP-SIP-004'; Outcome = 'In progress' }
        @{ CaseNumber = '00001020'; ProcedureCode = 'SOP-RTP-003'; Outcome = 'In progress' }
        @{ CaseNumber = '00001021'; ProcedureCode = 'SOP-SIP-002'; Outcome = 'In progress' }
        @{ CaseNumber = '00001022'; ProcedureCode = 'SOP-DEV-001'; Outcome = 'In progress' }
        @{ CaseNumber = '00001022'; ProcedureCode = 'SOP-SIP-001'; Outcome = 'In progress' }
        @{ CaseNumber = '00001023'; ProcedureCode = 'SOP-SIP-004'; Outcome = 'In progress' }
        @{ CaseNumber = '00001024'; ProcedureCode = 'SOP-DEV-002'; Outcome = 'In progress' }
        @{ CaseNumber = '00001025'; ProcedureCode = 'SOP-RTP-003'; Outcome = 'In progress' }
        @{ CaseNumber = '00001026'; ProcedureCode = 'SOP-SIP-001'; Outcome = 'In progress' }
        @{ CaseNumber = '00001026'; ProcedureCode = 'SOP-NET-004'; Outcome = 'In progress' }
        @{ CaseNumber = '00001027'; ProcedureCode = 'SOP-VOIP-001'; Outcome = 'In progress' }
        @{ CaseNumber = '00001028'; ProcedureCode = 'SOP-ESC-001'; Outcome = 'Revision raised' }
        @{ CaseNumber = '00001029'; ProcedureCode = 'SOP-SIP-002'; Outcome = 'Revision raised' }
        @{ CaseNumber = '00001030'; ProcedureCode = 'SOP-ESC-002'; Outcome = 'Revision raised' }
    )
}
