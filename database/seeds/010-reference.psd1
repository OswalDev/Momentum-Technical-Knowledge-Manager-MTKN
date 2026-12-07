<#
    MTKM seed data - reference tables and configuration
    ---------------------------------------------------------------------------
    ALL DATA IN THIS FILE IS SYNTHETIC AND FICTIONAL.

    Names, e-mail addresses, device inventory and settings describe an invented
    support department. They exist so the academic prototype can be demonstrated
    and tested. No real person, customer, phone number, IP address or corporate
    asset is represented, and Momentum Telecom has not supplied or validated any
    of it.

    Loaded by scripts/Seed-Database.ps1 in dependency order:
        options -> categories -> technicians -> devices -> settings
#>
@{
    Categories = @(
        @{ Code = 'VOIP'; Name = 'VoIP';                        Description = 'Core voice over IP services: registration, call routing and dial plan behaviour on the hosted voice platform.' }
        @{ Code = 'UCAA'; Name = 'UCaaS';                       Description = 'Unified communications as a service: messaging, presence, conferencing and softphone integration.' }
        @{ Code = 'NETW'; Name = 'Networking';                  Description = 'LAN, WAN, VLAN, routing, DHCP and DNS infrastructure that carries the voice service.' }
        @{ Code = 'SIPX'; Name = 'SIP';                         Description = 'Session Initiation Protocol signalling: registration, INVITE flows, trunks and headers.' }
        @{ Code = 'RTPQ'; Name = 'RTP and Call Quality';        Description = 'Media transport and quality: one-way audio, jitter, latency, packet loss and codec negotiation.' }
        @{ Code = 'DEVC'; Name = 'Device Configuration';        Description = 'Provisioning and configuration of desk phones, ATAs, gateways and conference devices.' }
        @{ Code = 'MONI'; Name = 'Monitoring';                  Description = 'Alert review, threshold interpretation and proactive detection of degraded service.' }
        @{ Code = 'ESCA'; Name = 'Technical Escalation';        Description = 'Escalation criteria, evidence collection, vendor engagement and service restoration confirmation.' }
    )

    Technicians = @(
        @{ Code = 'T-001'; FullName = 'Adriana Salcedo';   Email = 'adriana.salcedo@example.invalid';   Department = 'Technical Support'; JobTitle = 'NOC Engineer II' }
        @{ Code = 'T-002'; FullName = 'Bruno Villalobos';  Email = 'bruno.villalobos@example.invalid';  Department = 'Technical Support'; JobTitle = 'Voice Support Specialist' }
        @{ Code = 'T-003'; FullName = 'Camila Restrepo';   Email = 'camila.restrepo@example.invalid';   Department = 'Technical Support'; JobTitle = 'UCaaS Support Analyst' }
        @{ Code = 'T-004'; FullName = 'Diego Fuentes';     Email = 'diego.fuentes@example.invalid';     Department = 'Network Operations'; JobTitle = 'Network Engineer' }
        @{ Code = 'T-005'; FullName = 'Elena Marquez';     Email = 'elena.marquez@example.invalid';     Department = 'Technical Support'; JobTitle = 'Support Team Lead' }
    )

    Devices = @(
        @{ Manufacturer = 'Cisco';      ModelName = 'CP-8841';            DeviceType = 'IP Phone';         Description = 'Desk phone used by agents and back-office staff; SIP firmware.' }
        @{ Manufacturer = 'Cisco';      ModelName = 'SPA112';             DeviceType = 'ATA';              Description = 'Two-port analog telephone adapter for fax and legacy handsets.' }
        @{ Manufacturer = 'Cisco';      ModelName = 'ISR 4331';           DeviceType = 'Router';           Description = 'Branch integrated services router carrying voice and data VLANs.' }
        @{ Manufacturer = 'Cisco';      ModelName = 'CUBE';               DeviceType = 'SBC';              Description = 'Session border controller function terminating SIP trunks.' }
        @{ Manufacturer = 'Yealink';    ModelName = 'T54W';               DeviceType = 'IP Phone';         Description = 'Colour desk phone with Wi-Fi and Bluetooth; common agent handset.' }
        @{ Manufacturer = 'Yealink';    ModelName = 'W60B';               DeviceType = 'IP Phone';         Description = 'DECT base station supporting cordless handsets in warehouse areas.' }
        @{ Manufacturer = 'Poly';       ModelName = 'VVX 450';            DeviceType = 'IP Phone';         Description = 'Twelve-line desk phone used in reception and shared areas.' }
        @{ Manufacturer = 'Poly';       ModelName = 'Edge E350';          DeviceType = 'IP Phone';         Description = 'Entry-level desk phone for meeting rooms and hot desks.' }
        @{ Manufacturer = 'Poly';       ModelName = 'Trio C60';           DeviceType = 'Conference Phone'; Description = 'Conference room device with expansion microphones.' }
        @{ Manufacturer = 'EdgeMarc';   ModelName = '4550';               DeviceType = 'Router';           Description = 'Edge router with built-in session border controller.' }
        @{ Manufacturer = 'EdgeMarc';   ModelName = '4806';               DeviceType = 'Router';           Description = 'Higher-capacity edge device for multi-site deployments.' }
        @{ Manufacturer = 'Adtran';     ModelName = 'Total Access 924e';  DeviceType = 'Gateway';          Description = 'Integrated access gateway for voice and data over a single WAN link.' }
        @{ Manufacturer = 'Adtran';     ModelName = 'SDX 6300';           DeviceType = 'Router';           Description = 'SD-WAN router used where managed networking is contracted.' }
        @{ Manufacturer = 'AudioCodes'; ModelName = 'Mediant 800';        DeviceType = 'SBC';              Description = 'Enterprise session border controller with SIP trunking.' }
        @{ Manufacturer = 'AudioCodes'; ModelName = 'MP-114';             DeviceType = 'Gateway';          Description = 'Four-port analog gateway for legacy PBX integration.' }
    )

    Settings = @(
        @{ Key = 'DocumentRepositoryPath';  Value = '..\..\data\documents';   Description = 'Root folder that holds local document files. Relative paths in tblDocumentVersions resolve against it.' }
        @{ Key = 'ExportDirectoryPath';     Value = '..\..\build\exports';    Description = 'Folder where PDF and XLSX exports are written by modReports.' }
        @{ Key = 'DefaultReviewPeriodDays'; Value = '180';                    Description = 'Number of days from approval until a document falls due for review.' }
        @{ Key = 'ApplicationTitle';        Value = 'Momentum Technical Knowledge Manager'; Description = 'Caption used by the application shell and by exported report headers.' }
        @{ Key = 'ApplicationVersion';      Value = '1.0.0';                  Description = 'Informational version shown on the settings screen.' }
        @{ Key = 'ImportBatchSize';         Value = '250';                    Description = 'Number of staged rows processed per transaction batch during a CSV import.' }
        @{ Key = 'AllowNetworkPaths';       Value = 'False';                  Description = 'Whether UNC paths may be used for local documents. False keeps files inside the configured repository.' }
        @{ Key = 'LastBackupAt';            Value = '';                       Description = 'Timestamp of the last operator-performed database backup. Informational only.' }
        @{ Key = 'SchemaVersion';           Value = '1.0.0';                  Description = 'Database schema version, used by the maintenance manual upgrade procedure.' }
    )
}
