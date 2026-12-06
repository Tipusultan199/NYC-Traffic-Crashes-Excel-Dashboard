// qCrashes: loads and cleans NYC police-reported motor vehicle crashes
// (NYC Open Data, "Motor Vehicle Collisions - Crashes", dataset h9gi-nx95).
// Before each refresh, the RefreshData macro (modData) points File.Contents at the CSV
// in the data folder next to this workbook, so the query works on any computer.
let
    // 1. Read the CSV exactly as downloaded from the NYC Open Data API
    Source = Csv.Document(File.Contents("{{DATA_PATH}}"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Kept = Table.SelectColumns(Promoted, {
        "collision_id", "crash_date", "crash_time", "borough", "zip_code", "latitude", "longitude", "on_street_name",
        "number_of_persons_injured", "number_of_persons_killed", "number_of_pedestrians_injured",
        "number_of_pedestrians_killed", "number_of_cyclist_injured", "number_of_cyclist_killed",
        "number_of_motorist_injured", "number_of_motorist_killed", "contributing_factor_vehicle_1", "vehicle_type_code1"}),
    Renamed = Table.RenameColumns(Kept, {
        {"collision_id", "CollisionID"}, {"crash_date", "CrashDate"}, {"crash_time", "CrashTime"},
        {"borough", "BoroughRaw"}, {"zip_code", "ZIP"}, {"latitude", "Latitude"}, {"longitude", "Longitude"},
        {"on_street_name", "OnStreet"}, {"number_of_persons_injured", "PersonsInjured"},
        {"number_of_persons_killed", "PersonsKilled"}, {"number_of_pedestrians_injured", "PedInjured"},
        {"number_of_pedestrians_killed", "PedKilled"}, {"number_of_cyclist_injured", "CyclistInjured"},
        {"number_of_cyclist_killed", "CyclistKilled"}, {"number_of_motorist_injured", "MotoristInjured"},
        {"number_of_motorist_killed", "MotoristKilled"}, {"contributing_factor_vehicle_1", "Factor1"},
        {"vehicle_type_code1", "Vehicle1"}}),

    // 2. Data types. Blank counts become 0; blank coordinates and ZIP codes stay empty
    IsBlank = (t) => t = null or Text.Trim(t) = "",
    ToCount = (t) => if IsBlank(t) then 0 else Number.From(Text.Trim(t), "en-US"),
    ToNumberOrNull = (t) => if IsBlank(t) then null else Number.From(Text.Trim(t), "en-US"),
    // collapse repeated spaces, e.g. "WEST  42 STREET " -> "West 42 Street"
    TidyName = (t) => Text.Proper(Text.Combine(List.Select(Text.Split(Text.Clean(t), " "), each _ <> ""), " ")),
    Numbers = Table.TransformColumns(Renamed, {
        {"PersonsInjured", ToCount, Int64.Type}, {"PersonsKilled", ToCount, Int64.Type},
        {"PedInjured", ToCount, Int64.Type}, {"PedKilled", ToCount, Int64.Type},
        {"CyclistInjured", ToCount, Int64.Type}, {"CyclistKilled", ToCount, Int64.Type},
        {"MotoristInjured", ToCount, Int64.Type}, {"MotoristKilled", ToCount, Int64.Type},
        {"Latitude", ToNumberOrNull, type nullable number}, {"Longitude", ToNumberOrNull, type nullable number},
        {"ZIP", ToNumberOrNull, Int64.Type}}),
    Dates = Table.TransformColumns(Numbers, {{"CrashDate",
        each #date(Number.From(Text.Range(_, 0, 4)), Number.From(Text.Range(_, 5, 2)), Number.From(Text.Range(_, 8, 2))),
        type date}}),
    Texts = Table.TransformColumns(Dates, {
        {"CollisionID", Text.Trim, type text},
        {"CrashTime", each Text.PadStart(Text.Trim(_), 5, "0"), type text},
        {"BoroughRaw", each if IsBlank(_) then "" else Text.Trim(_), type text},
        {"OnStreet", each if IsBlank(_) then "Unknown" else TidyName(_), type text},
        {"Factor1", each if IsBlank(_) then "Not recorded" else Text.Trim(_), type text},
        {"Vehicle1", each if IsBlank(_) then "" else Text.Trim(_), type text}}),

    // 3. Time features
    AddHour = Table.AddColumn(Texts, "Hour", each Number.From(Text.BeforeDelimiter([CrashTime], ":")), Int64.Type),
    AddMonth = Table.AddColumn(AddHour, "Month", each Date.ToText([CrashDate], "MMM", "en-US"), type text),
    AddMonthNum = Table.AddColumn(AddMonth, "MonthNum", each Date.Month([CrashDate]), Int64.Type),
    AddWeekday = Table.AddColumn(AddMonthNum, "Weekday", each Date.ToText([CrashDate], "ddd", "en-US"), type text),
    AddWeekdayNum = Table.AddColumn(AddWeekday, "WeekdayNum", each Date.DayOfWeek([CrashDate], Day.Monday) + 1, Int64.Type),
    AddDayType = Table.AddColumn(AddWeekdayNum, "DayType", each if [WeekdayNum] >= 6 then "Weekend" else "Weekday", type text),

    // 4. Location. A blank borough becomes "Unknown"; zero or missing coordinates cannot be mapped
    AddBorough = Table.AddColumn(AddDayType, "Borough", each if [BoroughRaw] = "" then "Unknown" else Text.Proper([BoroughRaw]), type text),
    AddHasLocation = Table.AddColumn(AddBorough, "HasLocation",
        each if [Latitude] = null or [Longitude] = null or [Latitude] = 0 or [Longitude] = 0 then "No" else "Yes", type text),

    // 5. Severity
    AddVulnerable = Table.AddColumn(AddHasLocation, "VulnerableInjured", each [PedInjured] + [CyclistInjured], Int64.Type),
    AddInjuryCrash = Table.AddColumn(AddVulnerable, "InjuryCrash", each if [PersonsInjured] > 0 then 1 else 0, Int64.Type),
    AddFatalCrash = Table.AddColumn(AddInjuryCrash, "FatalCrash", each if [PersonsKilled] > 0 then 1 else 0, Int64.Type),
    AddSeverity = Table.AddColumn(AddFatalCrash, "Severity",
        each if [PersonsKilled] > 0 then "Fatal" else if [PersonsInjured] > 0 then "Injury" else "No injury", type text),

    // 6. Group the police cause codes into 10 readable groups (a lookup record; unlisted codes become "Other")
    FactorGroups = [
        #"Does Not Apply" = "Not specified", #"Unspecified" = "Not specified", #"Not recorded" = "Not specified",
        #"Driver Inattention/Distraction" = "Distraction", #"Passenger Distraction" = "Distraction",
        #"Outside Car Distraction" = "Distraction", #"Cell Phone (hand-Held)" = "Distraction",
        #"Cell Phone (hands-free)" = "Distraction", #"Texting" = "Distraction",
        #"Using On Board Navigation Device" = "Distraction", #"Other Electronic Device" = "Distraction",
        #"Eating or Drinking" = "Distraction",
        #"Failure to Yield Right-of-Way" = "Failure to yield or obey signals",
        #"Traffic Control Disregarded" = "Failure to yield or obey signals",
        #"Failure to Keep Right" = "Failure to yield or obey signals",
        #"Following Too Closely" = "Unsafe maneuver", #"Passing or Lane Usage Improper" = "Unsafe maneuver",
        #"Passing Too Closely" = "Unsafe maneuver", #"Unsafe Lane Changing" = "Unsafe maneuver",
        #"Turning Improperly" = "Unsafe maneuver", #"Backing Unsafely" = "Unsafe maneuver",
        #"Unsafe Speed" = "Speed or aggression", #"Aggressive Driving/Road Rage" = "Speed or aggression",
        #"Driver Inexperience" = "Driver condition", #"Alcohol Involvement" = "Driver condition",
        #"Drugs (illegal)" = "Driver condition", #"Prescription Medication" = "Driver condition",
        #"Fell Asleep" = "Driver condition", #"Fatigued/Drowsy" = "Driver condition",
        #"Lost Consciousness" = "Driver condition", #"Illnes" = "Driver condition",
        #"Physical Disability" = "Driver condition",
        #"Brakes Defective" = "Vehicle defect", #"Steering Failure" = "Vehicle defect",
        #"Tire Failure/Inadequate" = "Vehicle defect", #"Accelerator Defective" = "Vehicle defect",
        #"Headlights Defective" = "Vehicle defect", #"Other Lighting Defects" = "Vehicle defect",
        #"Tow Hitch Defective" = "Vehicle defect", #"Windshield Inadequate" = "Vehicle defect",
        #"Tinted Windows" = "Vehicle defect", #"Oversized Vehicle" = "Vehicle defect",
        #"Driverless/Runaway Vehicle" = "Vehicle defect", #"Vehicle Vandalism" = "Vehicle defect",
        #"Pavement Slippery" = "Road or visibility", #"Pavement Defective" = "Road or visibility",
        #"View Obstructed/Limited" = "Road or visibility", #"Glare" = "Road or visibility",
        #"Obstruction/Debris" = "Road or visibility", #"Animals Action" = "Road or visibility",
        #"Traffic Control Device Improper/Non-Working" = "Road or visibility",
        #"Lane Marking Improper/Inadequate" = "Road or visibility",
        #"Shoulders Defective/Improper" = "Road or visibility",
        #"Pedestrian/Bicyclist/Other Pedestrian Error/Confusion" = "Pedestrian or cyclist error",
        #"Other Vehicular" = "Other", #"Reaction to Uninvolved Vehicle" = "Other"
    ],
    AddFactorGroup = Table.AddColumn(AddSeverity, "FactorGroup", each Record.FieldOrDefault(FactorGroups, [Factor1], "Other"), type text),

    // 7. Standardize hundreds of free-text vehicle spellings into 13 categories.
    //    Rules run in order and the first match wins, e.g. "FDNY AMBULANCE" is an emergency vehicle, not a truck.
    VehicleCategory = (raw as text) as text =>
        let
            s = Text.Lower(Text.Trim(raw)),
            Has = (keys as list) as logical => List.AnyTrue(List.Transform(keys, (k) => Text.Contains(s, k))),
            Result =
                if s = "" or List.Contains({"unk", "unknown", "unkn", "unkown", "n/a", "na", "other", "oth"}, s) then "Unknown/other"
                else if Has({"ambul", "ambu", "ems", "fdny", "fire", "police", "nypd"}) or s = "amb" then "Emergency vehicle"
                else if Has({"e-bike", "ebike", "e bike", "electric bike", "e-bik"}) then "E-bike"
                else if Has({"scooter", "moped", "mopd", "vespa"}) then "Moped/scooter"
                else if Has({"motorcycle", "motorbike", "motor bike", "dirt bike", "minibike"}) then "Motorcycle"
                else if Has({"bike", "bicycle", "pedicab"}) then "Bicycle"
                else if Has({"bus"}) then "Bus"
                else if Has({"sport utility", "suv", "station wagon", "subn", "burban"}) then "SUV/station wagon"
                else if Has({"pick-up", "pick up", "pickup"}) or s = "pk" then "Pickup truck"
                else if Has({"truck", "tractor", "dump", "box", "flat", "tanker", "garbage", "refuse", "sanitation",
                             "mixer", "towtruck", "wrecker", "chassis", "carry all", "stake", "lift", "beverage",
                             "armored", "trailer", "commercial", "util", "forklift", "pallet", "plow", "open body",
                             "multi-wheel", "bulk", "delivery", "semi", "usps", "postal"})
                     or List.Contains({"com", "trk", "trlr"}, s) then "Truck/commercial"
                else if Has({"taxi", "limo", "livery", "town car"}) then "Taxi/for-hire"
                else if Has({"sedan", "convertible", "coupe", "3-door", "4 dr", "2 dr", "4dr", "2dr", "hatchback", "passenger"})
                     or List.Contains({"pas", "car", "auto"}, s) then "Car"
                else if Has({"van", "sprinter"}) then "Van"
                else "Unknown/other"
        in
            Result,
    AddVehicleCategory = Table.AddColumn(AddFactorGroup, "VehicleCategory", each VehicleCategory([Vehicle1]), type text),

    // 8. Final columns, in the order the workbook uses them
    Result = Table.SelectColumns(AddVehicleCategory, {
        "CollisionID", "CrashDate", "CrashTime", "Hour", "Month", "MonthNum", "Weekday", "WeekdayNum", "DayType",
        "Borough", "ZIP", "Latitude", "Longitude", "HasLocation", "OnStreet",
        "PersonsInjured", "PersonsKilled", "PedInjured", "PedKilled", "CyclistInjured", "CyclistKilled",
        "MotoristInjured", "MotoristKilled", "VulnerableInjured", "InjuryCrash", "FatalCrash", "Severity",
        "Factor1", "FactorGroup", "Vehicle1", "VehicleCategory"})
in
    Result
