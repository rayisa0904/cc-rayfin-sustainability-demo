-- Extended visual demo datasets for the Rayfin/Fabric app UI.
-- Matching CSV files are uploaded to SustainabilityLakehouse/Files/SustainabilityDemo.

CREATE TABLE IF NOT EXISTS SustainabilityTrend_FY2021_FY2025
(
    FiscalYear VARCHAR(10),
    CustomerID VARCHAR(20),
    TotalEmissionsTonnesCO2e FLOAT,
    Scope1TonnesCO2e FLOAT,
    Scope2TonnesCO2e FLOAT,
    Scope3TonnesCO2e FLOAT,
    RenewableEnergyPct FLOAT,
    SustainabilityScore FLOAT,
    CarbonIntensityTonnesPerMillionRevenue FLOAT,
    EnergyConsumptionGWh FLOAT,
    FleetElectrificationPct FLOAT,
    WaterWithdrawal000m3 FLOAT,
    WasteDivertedFromLandfillPct FLOAT,
    ITAssetsReusedRecycledPct FLOAT
);

CREATE TABLE IF NOT EXISTS Scope3CategoryBreakdown_FY2025
(
    FiscalYear VARCHAR(10),
    CustomerID VARCHAR(20),
    Category VARCHAR(100),
    EmissionsTonnesCO2e FLOAT
);
