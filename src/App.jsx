import { useState } from "react";
import * as XLSX from "xlsx";

export default function App() {
  const [teams, setTeams] = useState([]);
  const [eligibleData, setEligibleData] = useState([]);
  const [validationResults, setValidationResults] = useState([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [teamsFileName, setTeamsFileName] = useState("");
  const [eligibleFileName, setEligibleFileName] = useState("");

  const readTeamsCSV = (file) => {
    if (!file) return;
    
    setError("");
    setLoading(true);
    setTeamsFileName(file.name);

    const reader = new FileReader();
    
    reader.onload = (evt) => {
      try {
        const text = evt.target.result;
        const workbook = XLSX.read(text, { type: "string" });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const json = XLSX.utils.sheet_to_json(sheet);
        
        // Extract teams with all 4 members
        const extractedTeams = json.map((row, index) => {
          const members = [
            {
              name: (row['name'] || '').toString().trim(),
              email: (row['email'] || '').toString().trim().toLowerCase()
            },
            {
              name: (row['Member 1 Name'] || '').toString().trim(),
              email: (row['Member 1 Email'] || '').toString().trim().toLowerCase()
            },
            {
              name: (row['Member 2 Name'] || '').toString().trim(),
              email: (row['Member 2 Email'] || '').toString().trim().toLowerCase()
            },
            {
              name: (row['Member 3 Name'] || '').toString().trim(),
              email: (row['Member 3 Email'] || '').toString().trim().toLowerCase()
            }
          ].filter(m => m.email && m.email.includes('@'));

          return {
            teamNumber: index + 1,
            teamName: (row['Team Name'] || `Team ${index + 1}`).toString().trim(),
            members: members
          };
        });
        
        if (extractedTeams.length === 0) {
          setError("No valid teams found in the CSV file.");
        } else {
          setTeams(extractedTeams);
        }
      } catch (err) {
        setError(`Error reading CSV file: ${err.message}`);
      } finally {
        setLoading(false);
      }
    };
    
    reader.onerror = () => {
      setError("Failed to read CSV file. Please try again.");
      setLoading(false);
    };
    
    reader.readAsText(file);
  };

  const readEligibleExcel = (file) => {
    if (!file) return;
    
    setError("");
    setLoading(true);
    setEligibleFileName(file.name);

    const reader = new FileReader();
    
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        
        const dataMap = new Map();
        
        // Read from ALL sheets
        workbook.SheetNames.forEach(sheetName => {
          const sheet = workbook.Sheets[sheetName];
          const json = XLSX.utils.sheet_to_json(sheet);
          
          json.forEach(row => {
            let email = null;
            let name = null;
            
            // Look for email
            const emailColumns = ['email', 'Email', 'E-mail', 'EMAIL'];
            for (const col of emailColumns) {
              if (row[col] && row[col].toString().includes('@')) {
                email = row[col].toString().trim().toLowerCase();
                break;
              }
            }
            
            if (!email) {
              for (const key of Object.keys(row)) {
                const value = row[key];
                if (value && typeof value === 'string' && value.includes('@') && value.includes('.')) {
                  email = value.trim().toLowerCase();
                  break;
                }
              }
            }
            
            // Look for name
            const nameColumns = ['name', 'Name', 'NAME', 'Full Name', 'Full name'];
            for (const col of nameColumns) {
              if (row[col]) {
                name = row[col].toString().trim();
                break;
              }
            }
            
            if (!name && email) {
              const firstKey = Object.keys(row)[0];
              if (row[firstKey] && !row[firstKey].toString().includes('@')) {
                name = row[firstKey].toString().trim();
              }
            }
            
            if (email && !dataMap.has(email)) {
              dataMap.set(email, { name: name || '', email });
            }
          });
        });
        
        const extractedData = Array.from(dataMap.values());
        
        if (extractedData.length === 0) {
          setError("No valid users found in the Excel file.");
        } else {
          setEligibleData(extractedData);
        }
      } catch (err) {
        setError(`Error reading Excel file: ${err.message}`);
      } finally {
        setLoading(false);
      }
    };
    
    reader.onerror = () => {
      setError("Failed to read Excel file. Please try again.");
      setLoading(false);
    };
    
    reader.readAsArrayBuffer(file);
  };

  const normalizeNameForComparison = (name) => {
    if (!name) return '';
    return name.toLowerCase()
      .replace(/[^a-z]/g, '')
      .trim();
  };

  
  // ------------------ VALIDATION ------------------
  const validateTeams = () => {
    if (!teams.length || !eligibleData.length) {
      setError("Upload both files first.");
      return;
    }

    const eligibleEmailSet = new Set(eligibleData.map((d) => d.email));
    const eligibleNameSet = new Set(
      eligibleData.filter(d => d.name).map(d => normalizeNameForComparison(d.name))
    );
    const eligibleMap = new Map(eligibleData.map((d) => [d.email, d]));

    const emailFirstUsedBy = new Map();

    const results = teams.map((team) => {
      const emailCountInTeam = {};
      team.members.forEach(m => {
        emailCountInTeam[m.email] = (emailCountInTeam[m.email] || 0) + 1;
      });

      const memberStatuses = team.members.map((member) => {
        const normalizedName = normalizeNameForComparison(member.name);

        const isEligible =
          eligibleEmailSet.has(member.email) ||
          eligibleNameSet.has(normalizedName);

        let isDuplicateAcrossTeams = false;
        let duplicateTeams = [];

        if (emailFirstUsedBy.has(member.email)) {
          const firstTeam = emailFirstUsedBy.get(member.email);
          if (firstTeam !== team.teamNumber) {
            isDuplicateAcrossTeams = true;
            duplicateTeams = [firstTeam];
          }
        } else {
          emailFirstUsedBy.set(member.email, team.teamNumber);
        }

        const isDuplicateInTeam = emailCountInTeam[member.email] > 1;

        return {
          ...member,
          isEligible,
          isDuplicate: isDuplicateAcrossTeams || isDuplicateInTeam,
          duplicateTeams,
          duplicateInSameTeam: isDuplicateInTeam,
          sheets: eligibleMap.get(member.email)?.sheets || [],
        };
      });

      let status = "APPROVED";
      let reasons = [];

      if (team.members.length !== 4) {
        status = "REJECTED";
        reasons.push(`Only ${team.members.length} members (need 4)`);
      }

      const ineligible = memberStatuses.filter(m => !m.isEligible);
      if (ineligible.length) {
        status = "REJECTED";
        reasons.push(`${ineligible.length} member(s) not eligible`);
      }

      const duplicatesAcross = memberStatuses.filter(m => m.isDuplicate && !m.duplicateInSameTeam);
      const duplicatesInTeam = memberStatuses.filter(m => m.duplicateInSameTeam);

      if (duplicatesAcross.length) {
        status = "REJECTED";
        reasons.push(`${duplicatesAcross.length} member(s) already in another team`);
      }

      if (duplicatesInTeam.length) {
        status = "REJECTED";
        reasons.push("Same member added multiple times in the team");
      }

      return {
        ...team,
        status,
        reasons,
        memberStatuses,
        totalMembers: team.members.length,
      };
    });

    setValidationResults(results);
  };
  

  const downloadResults = () => {
    const exportData = validationResults.map(result => {
      const baseData = {
        'Team Number': result.teamNumber,
        'Team Name': result.teamName,
        'Status': result.status,
        'Total Members': result.totalMembers,
        'Issues': result.reasons.join('; ') || 'None'
      };
      
      // Add member details
      result.memberStatuses.forEach((member, idx) => {
        baseData[`Member ${idx + 1} Name`] = member.name;
        baseData[`Member ${idx + 1} Email`] = member.email;
        baseData[`Member ${idx + 1} Eligible`] = member.isEligible ? 'Yes' : 'No';
        baseData[`Member ${idx + 1} Duplicate`] = member.isDuplicate ? 'Yes' : 'No';
      });
      
      return baseData;
    });
    
    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Team Validation");
    XLSX.writeFile(workbook, "team_validation_results.xlsx");
  };

  const reset = () => {
    setTeams([]);
    setEligibleData([]);
    setValidationResults([]);
    setError("");
    setTeamsFileName("");
    setEligibleFileName("");
  };

  const approvedCount = validationResults.filter(r => r.status === 'APPROVED').length;
  const rejectedCount = validationResults.filter(r => r.status === 'REJECTED').length;

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-900 via-purple-900 to-slate-900 p-6 text-white">

      <div className="max-w-6xl mx-auto">
        <div className="bg-white rounded-2xl shadow-2xl p-8">
          {/* Header */}
          <div className="text-center mb-8">
            <h1 className="text-4xl font-bold text-gray-800 mb-2">
              🏆 Team Validation Tool
            </h1>
            <p className="text-gray-600">
              Validate hackathon teams: all 4 members must be eligible & unique
            </p>
          </div>

          {/* Error Message */}
          {error && (
            <div className="mb-6 p-4 bg-red-50 border-l-4 border-red-500 text-red-700 rounded">
              <p className="font-medium">⚠️ {error}</p>
            </div>
          )}

          {/* File Upload Section */}
          <div className="grid md:grid-cols-2 gap-6 mb-8 flex justify-center">
            {/* Teams CSV Upload */}
            <div className="border-2 border-dashed border-gray-300 rounded-xl p-6 hover:border-purple-400 transition-colors w-[50vw] mb-5">
              <label className="block cursor-pointer">
                <div className="text-center">
                  <div className="text-4xl mb-2">👥</div>
                  <h3 className="font-semibold text-gray-700 mb-2">
                    Teams CSV
                  </h3>
                  <p className="text-xs text-gray-500 mb-2">
                    Upload registered teams file
                  </p>
                  {teamsFileName ? (
                    <div className="text-sm text-green-600 mb-2">
                      ✓ {teamsFileName}
                      <div className="text-gray-600 mt-1">
                        {teams.length} teams loaded
                      </div>
                    </div>
                  ) : (
                    <p className="text-sm text-gray-500 mb-2">
                      Click to upload CSV file
                    </p>
                  )}
                  <input
                    type="file"
                    accept=".csv"
                    className="hidden"
                    onChange={(e) => readTeamsCSV(e.target.files[0])}
                  />
                </div>
              </label>
            </div>

            {/* Eligible Users Excel Upload */}
            <div className="border-2 border-dashed border-gray-300 rounded-xl p-6 hover:border-green-400 transition-colors w-[50vw] mb-5">
              <label className="block cursor-pointer">
                <div className="text-center">
                  <div className="text-4xl mb-2">✅</div>
                  <h3 className="font-semibold text-gray-700 mb-2">
                    Eligible Users Excel
                  </h3>
                  <p className="text-xs text-gray-500 mb-2">
                    Upload eligible users list (all sheets)
                  </p>
                  {eligibleFileName ? (
                    <div className="text-sm text-green-600 mb-2">
                      ✓ {eligibleFileName}
                      <div className="text-gray-600 mt-1">
                        {eligibleData.length} eligible users
                      </div>
                    </div>
                  ) : (
                    <p className="text-sm text-gray-500 mb-2">
                      Click to upload Excel file
                    </p>
                  )}
                  <input
                    type="file"
                    accept=".xlsx,.xls"
                    className="hidden"
                    onChange={(e) => readEligibleExcel(e.target.files[0])}
                  />
                </div>
              </label>
            </div>
          </div>

          {/* Action Buttons */}
          <div className="flex gap-4 justify-center mb-8">
            <button
              onClick={validateTeams}
              disabled={loading || teams.length === 0 || eligibleData.length === 0}
              className="px-8 py-3 bg-purple-600 text-white font-semibold rounded-lg hover:bg-purple-700 disabled:bg-gray-400 disabled:cursor-not-allowed transition-colors shadow-lg"
            >
              {loading ? "Loading..." : "🔍 Validate Teams"}
            </button>
            
            {(teams.length > 0 || eligibleData.length > 0) && (
              <button
                onClick={reset}
                className="px-8 py-3 bg-gray-500 text-white font-semibold rounded-lg hover:bg-gray-600 transition-colors shadow-lg"
              >
                🔄 Reset
              </button>
            )}
          </div>

          {/* Results Section */}
          {validationResults.length > 0 && (
            <div className="space-y-6">
              {/* Summary Statistics */}
              <div className="grid grid-cols-3 gap-4">
                <div className="bg-blue-50 p-4 rounded-lg text-center border border-blue-200">
                  <div className="text-3xl font-bold text-blue-600">
                    {validationResults.length}
                  </div>
                  <div className="text-sm text-gray-600 mt-1">Total Teams</div>
                </div>
                <div className="bg-green-50 p-4 rounded-lg text-center border border-green-200">
                  <div className="text-3xl font-bold text-green-600">
                    {approvedCount}
                  </div>
                  <div className="text-sm text-gray-600 mt-1">Approved</div>
                </div>
                <div className="bg-red-50 p-4 rounded-lg text-center border border-red-200">
                  <div className="text-3xl font-bold text-red-600">
                    {rejectedCount}
                  </div>
                  <div className="text-sm text-gray-600 mt-1">Rejected</div>
                </div>
              </div>

              {/* Download Button */}
              <div className="text-center">
                <button
                  onClick={downloadResults}
                  className="px-8 py-3 bg-green-600 text-white font-semibold rounded-lg hover:bg-green-700 transition-colors shadow-lg"
                >
                  ⬇️ Download Full Results (Excel)
                </button>
              </div>

              {/* Team Results */}
              <div className="bg-gray-50 rounded-lg p-6 border border-gray-200">
                <h3 className="text-xl font-semibold text-gray-800 mb-4">
                  📋 Team Validation Results
                </h3>
                <div className="space-y-4 max-h-[600px] overflow-y-auto">
                  {validationResults.map((result) => (
                    <div
                      key={result.teamNumber}
                      className={`bg-white rounded-lg border-2 p-4 ${
                        result.status === 'APPROVED'
                          ? 'border-green-400'
                          : 'border-red-400'
                      }`}
                    >
                      <div className="flex justify-between items-start mb-3">
                        <div>
                          <h4 className="font-bold text-lg text-gray-800">
                            Team #{result.teamNumber}: {result.teamName}
                          </h4>
                          <p className="text-sm text-gray-600">
                            {result.totalMembers} members
                          </p>
                        </div>
                        <span
                          className={`px-4 py-2 rounded-full font-bold text-sm ${
                            result.status === 'APPROVED'
                              ? 'bg-green-100 text-green-700'
                              : 'bg-red-100 text-red-700'
                          }`}
                        >
                          {result.status}
                        </span>
                      </div>

                      {result.reasons.length > 0 && (
                        <div className="mb-3 p-3 bg-red-50 rounded border border-red-200">
                          <p className="text-sm font-semibold text-red-700 mb-1">
                            Issues:
                          </p>
                          <ul className="text-sm text-red-600 list-disc list-inside">
                            {result.reasons.map((reason, idx) => (
                              <li key={idx}>{reason}</li>
                            ))}
                          </ul>
                        </div>
                      )}

                      <div className="space-y-2">
                        {result.memberStatuses.map((member, idx) => (
                          <div
                            key={idx}
                            className={`p-2 rounded text-sm ${
                              !member.isEligible || member.isDuplicate
                                ? 'bg-red-50 border border-red-200'
                                : 'bg-green-50 border border-green-200'
                            }`}
                          >
                            <div className="flex justify-between items-start">
                              <div>
                                <span className="font-medium text-gray-800">
                                  {member.name || 'No name'}
                                </span>
                                <span className="text-gray-600 ml-2">
                                  ({member.email})
                                </span>
                              </div>
                              <div className="flex gap-2">
                                {member.isEligible ? (
                                  <span className="text-xs bg-green-100 text-green-700 px-2 py-1 rounded">
                                    ✓ Eligible
                                  </span>
                                ) : (
                                  <span className="text-xs bg-red-100 text-red-700 px-2 py-1 rounded">
                                    ✗ Not Eligible
                                  </span>
                                )}
                                {member.isDuplicate && (
                                  <span className="text-xs bg-orange-100 text-orange-700 px-2 py-1 rounded">
                                    ⚠ In Team #{member.duplicateTeams.join(', #')}
                                  </span>
                                )}
                              </div>
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}