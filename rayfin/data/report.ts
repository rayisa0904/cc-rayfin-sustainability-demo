import { date, decimal, entity, int, role, text, uuid } from "@microsoft/rayfin-core";

@entity()
@role("authenticated", "*")
export class CustomerProfile {
  @uuid()
  id!: string;

  @text()
  customerId!: string;

  @text()
  customerName!: string;

  @text()
  industry!: string;

  @text()
  headquartersCountry!: string;

  @int()
  netZeroTargetYear!: number;
}

@entity()
@role("authenticated", "*")
export class ReportMetric {
  @uuid()
  id!: string;

  @text()
  reportId!: string;

  @text()
  customerId!: string;

  @text()
  fiscalYear!: string;

  @decimal({ precision: 18, scale: 2 })
  totalEmissions!: number;

  @decimal({ precision: 8, scale: 4 })
  emissionsReductionPct!: number;

  @decimal({ precision: 8, scale: 4 })
  renewableEnergyPct!: number;

  @decimal({ precision: 8, scale: 2 })
  sustainabilityScore!: number;
}

@entity()
@role("authenticated", "*")
export class ReportCommentary {
  @uuid()
  id!: string;

  @text()
  reportId!: string;

  @text()
  section!: string;

  @text()
  originalCommentary!: string;

  @text({ optional: true })
  editedCommentary?: string;

  @text()
  author!: string;

  @date()
  timestamp!: Date;
}
