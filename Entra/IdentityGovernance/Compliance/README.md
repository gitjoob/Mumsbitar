# Identity Governance licensing assessment

`Get-IdentityGovernanceCompliance.ps1` is a **read-only, partial risk assessment** of selected Microsoft Entra Identity Governance settings. It does not change packages, policies, reviews, users, workflows or licenses, and it cannot establish legal or contractual compliance.

## Requirements

- PowerShell 7 and the `Microsoft.Graph.Authentication` module.
- A Microsoft Graph connection with tenant-wide read access and appropriate directory roles. For delegated authentication use `EntitlementManagement.Read.All`, `AccessReview.Read.All` and `User.Read.All`, or the supported higher permissions. App-only authentication needs corresponding application permissions with admin consent. Reading a collection successfully does not prove that the caller can see the entire tenant; verify your app permissions, role assignments and catalog scope.
- For `-IncludeLifecycleWorkflows`, also grant `LifecycleWorkflows-Workflow.ReadBasic.All` or a supported higher permission and a suitable role.
- The unified catalog-review endpoint is documented for the global cloud only. If any requested endpoint or page fails, the script stops rather than presenting a partial report as complete.

## Run

```powershell
Connect-MgGraph -Scopes 'EntitlementManagement.Read.All', 'AccessReview.Read.All', 'User.Read.All'

$report = .\Get-IdentityGovernanceCompliance.ps1 -P2LicenseCount 50000 -GovernanceLicenseCount 10
$report.Inventory | Format-List
$report.CapacityChecks | Format-Table -AutoSize
$report.ReviewAssessments | Format-Table ObjectName, ReviewStatus, StageCount, Classification, DetectedFeatures -AutoSize
$report.Findings | Where-Object ObjectType -in 'Review', 'CatalogReview' | Format-List Feature, Status, ObjectName, Evidence, NextStep
$report.ReviewCapacityChecks | Format-Table ObjectName, DistinctMemberUsers, GovernanceSeats, Status -AutoSize
$report.ReviewCapacitySummary
$report.CombinedGovernanceCapacity
$report.Findings | Sort-Object Status, Feature | Format-Table Feature, Status, ObjectName, ObjectId -AutoSize
$report.Limitations
```

Provide the number of seats available to the assessed tenant. `GovernanceLicenseCount` means Governance-equivalent user seats: include Entra Suite or another equivalent subscription only after confirming its terms. Do not count individual SKUs twice. The script does not read actual subscriptions, assigned licenses, seat overlap or usage. P2 and Governance may cover the **same** person, so the sum is an optimistic upper bound, not a verified number of distinct people. Governance add-on prerequisites also need separate verification.

Zero is accepted for either count. A configured Governance feature with zero Governance seats gets `NoSuppliedGovernanceSeats`; a P2-or-Governance feature gets `NoSuppliedEligibleSeats` when both inputs are zero. Package review requirements remain uncertain even when a zero-seat flag is shown. These are potential gaps, not proof of unlicensed usage.

To include workflows and save a JSON copy:

```powershell
Connect-MgGraph -Scopes 'EntitlementManagement.Read.All', 'AccessReview.Read.All', 'User.Read.All', 'LifecycleWorkflows-Workflow.ReadBasic.All'
$report = .\Get-IdentityGovernanceCompliance.ps1 -P2LicenseCount 50000 -GovernanceLicenseCount 10 `
    -IncludeLifecycleWorkflows -ReportPath '.\identity-governance-assessment.json'
```

The output file must not already exist. The report includes tenant, policy and review IDs and names, but no assignee names or IDs. Treat it as sensitive configuration information.

## What is assessed

| Inventory | Selected settings flagged |
| --- | --- |
| Access package assignment policies | Baseline package policies; automatic assignment; requests on behalf; custom extension stages; enabled built-in lifecycle reviews |
| Standard access-review definitions | Inactive-only scope; enabled user-to-group affiliation recommendations; package-assignment review licensing uncertainty; unrecognized scope or recommendation types |
| Unified access-review definitions | User-centric catalog-scope reviews, which are distinct from individual package reviews across a catalog |
| Lifecycle Workflows | Configured workflows, including disabled ones; only with `-IncludeLifecycleWorkflows` |
| Delivered package assignments and directory users | Distinct member and guest assignees; distinct members delivered under automatic-assignment policies |

Ordinary reviews are not added to `Findings` merely because they exist, except when both supplied seat counts are zero. `ReviewAssessments` lists each review and its classification:

- `GovernanceFeatureDetected`: one of the checked Governance-only settings or a catalog review was found. See `Findings` for the exact setting, evidence and next step. With nonzero Governance seats, `GovernanceSeatsNeedVerification` means coverage still needs to be established, not that enough licenses exist.
- `PackageReviewLicenseUnclear`: the review targets access-package assignments, but Microsoft documentation is unclear about P2 coverage for this exact scenario. This is separate from known Governance-only settings found on that review.
- `UnknownConfiguration`: a scope or recommendation type wasn't recognized, or the effective recommendation setting was missing. Inspect the finding; it isn't a confirmed Governance-only feature.
- `NoCheckedGovernanceFeatureDetected`: none of the settings checked above was found. **This is not a P2 compliance determination.**

Review stages override top-level recommendation settings. Ordinary last-sign-in recommendations are **not** classified as the Governance-only affiliation recommendation, and multiple stages alone are not classified as Governance-only. Definitions are reported regardless of status; configuration alone does not demonstrate use. PIM for Groups access reviews require Governance or Suite, but this script **does not independently detect them**. Custom data provided resources are also not independently detected; catalog reviews using them are flagged as catalog reviews. The script does not evaluate every advanced option, access-review scope shape, licensing feature or workload.

For reviews where a checked Governance-only feature was detected, `ReviewCapacityChecks` counts distinct member and guest principals from decision items in **InProgress** instances. It reports unresolved items separately, excludes non-user service principals, and compares distinct members to supplied Governance seats. Instances not yet started or already completed are not counted. `NoInProgressInstances` does not mean the feature is unused or will need no licenses. `ReviewCapacitySummary` deduplicates members across those reviews; `CombinedGovernanceCapacity` also deduplicates them against delivered automatic-policy member assignees. These are limited snapshots, not total license demand: users in future or completed reviews, reviewers, administrators, users not yet represented in decisions, other Governance features and historical use are excluded. Multi-stage reviews may not yet have reached the stage using a detected feature. Reviews and assignments can change during the scan. Reading decision items requires access to the relevant reviews and can take time for large tenants; a failed Graph request stops the report.

`PotentialCapacityGap` means the observed distinct member count exceeds the stated capacity, even before accounting for omitted users. For all package assignees the comparison uses the optimistic sum of P2 and Governance seats; for automatic-policy assignees it uses Governance seats. `NotProven` means only that this limited comparison did not find an excess; it is **not** a pass. Counts include delivered assignments only, not pending or partially delivered assignments. They exclude users with unknown type or unresolved targets, reviewers, requestors, administrators, eligible users, historical use and other workloads. Unresolved policies can understate the automatic-policy count. Unknown counts are reported; investigate them.

Guest counts are informational and not included in member seat comparisons. Governance-exclusive guest actions can involve monthly active guest billing; being a guest does not automatically mean a charge. Agent licensing is not evaluated. License and guest billing rules and subscription entitlements should be checked with Microsoft or your licensing partner.

Microsoft's licensing table lists access reviews for some P2 scenarios, while the access-package review prerequisites page specifies Governance or Suite. Therefore, package reviews are labeled `UnclearPackageReview`; confirm the exact policy and review configuration with Microsoft. A `NeedsAssessment` finding is not confirmation of licensing. Use `Evidence` and `NextStep` in each finding to investigate.

## References

- [Identity Governance licensing fundamentals](https://learn.microsoft.com/en-us/entra/id-governance/licensing-fundamentals)
- [Access package review prerequisites](https://learn.microsoft.com/en-us/entra/id-governance/entitlement-management-access-reviews-create#prerequisites)
- [Guest licensing](https://learn.microsoft.com/en-us/entra/id-governance/microsoft-entra-id-governance-licensing-for-guest-users)
- [On-behalf requests](https://learn.microsoft.com/en-us/entra/id-governance/entitlement-management-request-behalf)
- [Unified catalog review definitions](https://learn.microsoft.com/en-us/graph/api/unifiedroot-list-definitions?view=graph-rest-1.0)
- [Access-review recommendations](https://learn.microsoft.com/en-us/entra/id-governance/review-recommendations-access-reviews)
- [PIM for Groups access reviews](https://learn.microsoft.com/en-us/entra/id-governance/create-access-review-pim-for-groups)
