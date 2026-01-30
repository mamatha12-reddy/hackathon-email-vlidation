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
  const [filter, setFilter] = useState("all"); // "all", "approved", "rejected"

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

        // Read from ALL sheets and track sheet names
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

            if (email) {
              if (dataMap.has(email)) {
                // Email already exists, add sheet name to existing entry
                const existing = dataMap.get(email);
                if (!existing.sheets.includes(sheetName)) {
                  existing.sheets.push(sheetName);
                }
              } else {
                // New email, create new entry with sheet name
                dataMap.set(email, {
                  name: name || '',
                  email,
                  sheets: [sheetName]
                });
              }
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
        const isEligible = eligibleEmailSet.has(member.email) || eligibleNameSet.has(normalizedName);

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

        // Get sheet names for this member
        const sheets = eligibleMap.get(member.email)?.sheets || [];

        return {
          ...member,
          isEligible,
          isDuplicate: isDuplicateAcrossTeams || isDuplicateInTeam,
          duplicateTeams,
          duplicateInSameTeam: isDuplicateInTeam,
          sheets: sheets,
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
        baseData[`Member ${idx + 1} Sheets`] = member.sheets.join(', ') || 'N/A';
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

  // Filter results based on selected filter
  const filteredResults = validationResults.filter(result => {
    if (filter === "approved") return result.status === "APPROVED";
    if (filter === "rejected") return result.status === "REJECTED";
    return true; // "all"
  });

  return (
    <div className="min-h-screen bg-gradient-to-br from-indigo-20 via-purple-200 to-purple-700 p-8">
      <div className="max-w-7xl mx-auto">
        {/* Header */}
        <div className="bg-white rounded-2xl p-8 mb-8 shadow-2xl">
          <h1 className="text-4xl font-bold text-indigo-700 mb-2">
            🏆 Team Validation Tool
          </h1>
          <p className="text-gray-600">
            Validate hackathon teams: all 4 members must be eligible & unique
          </p>
        </div>

        {/* Error Message */}
        {error && (
          <div className="bg-red-100 border-2 border-red-400 rounded-lg p-4 mb-8">
            <strong className="text-red-700">⚠️ {error}</strong>
          </div>
        )}

        {/* File Upload Section */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-8 mb-8">
          {/* Teams CSV Upload */}
          <div className="bg-white rounded-2xl p-6 shadow-lg">
            <div className="text-5xl mb-4">👥</div>
            <h3 className="text-xl font-bold mb-2">Teams CSV</h3>
            <p className="text-gray-600 text-sm mb-4">Upload registered teams file</p>
            <label className="block cursor-pointer">
              {teamsFileName ? (
                <div className="bg-green-100 border-2 border-dashed border-green-500 rounded-lg p-6 text-center">
                  <div className="text-green-900 font-bold mb-2">✓ {teamsFileName}</div>
                  <div className="text-green-700 text-sm">{teams.length} teams loaded</div>
                </div>
              ) : (
                <div className="bg-gray-100 border-2 border-dashed border-gray-300 rounded-lg p-6 text-center text-gray-600 hover:bg-gray-50 transition">
                  Click to upload CSV file
                </div>
              )}
              <input
                type="file"
                accept=".csv"
                className="hidden"
                onChange={(e) => readTeamsCSV(e.target.files[0])}
              />
            </label>
          </div>

          {/* Eligible Users Excel Upload */}
          <div className="bg-white rounded-2xl p-6 shadow-lg">
            <div className="text-5xl mb-4">✅</div>
            <h3 className="text-xl font-bold mb-2">Eligible Users Excel</h3>
            <p className="text-gray-600 text-sm mb-4">Upload eligible users list (all sheets)</p>
            <label className="block cursor-pointer">
              {eligibleFileName ? (
                <div className="bg-green-100 border-2 border-dashed border-green-500 rounded-lg p-6 text-center">
                  <div className="text-green-900 font-bold mb-2">✓ {eligibleFileName}</div>
                  <div className="text-green-700 text-sm">{eligibleData.length} eligible users</div>
                </div>
              ) : (
                <div className="bg-gray-100 border-2 border-dashed border-gray-300 rounded-lg p-6 text-center text-gray-600 hover:bg-gray-50 transition">
                  Click to upload Excel file
                </div>
              )}
              <input
                type="file"
                accept=".xlsx,.xls"
                className="hidden"
                onChange={(e) => readEligibleExcel(e.target.files[0])}
              />
            </label>
          </div>
        </div>

        {/* Action Buttons */}
        <div className="flex gap-4 mb-8">
          <button
            onClick={validateTeams}
            disabled={!teams.length || !eligibleData.length || loading}
            className={`flex-1 ${
              teams.length && eligibleData.length
                ? 'bg-indigo-600 hover:bg-indigo-700'
                : 'bg-gray-300 cursor-not-allowed'
            } text-white py-4 px-8 rounded-lg text-lg font-bold shadow-lg transition`}
          >
            {loading ? "Loading..." : "🔍 Validate Teams"}
          </button>
          {(teams.length > 0 || eligibleData.length > 0) && (
            <button
              onClick={reset}
              className="bg-red-500 hover:bg-red-600 text-white py-4 px-8 rounded-lg text-lg font-bold shadow-lg transition"
            >
              🔄 Reset
            </button>
          )}
        </div>

        {/* Results Section */}
        {validationResults.length > 0 && (
          <div>
            {/* Summary Statistics */}
            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-8">
              <div className="bg-white rounded-lg p-6 text-center shadow-lg">
                <div className="text-4xl font-bold text-indigo-600">{validationResults.length}</div>
                <div className="text-gray-600 mt-2">Total Teams</div>
              </div>
              <div className="bg-white rounded-lg p-6 text-center shadow-lg">
                <div className="text-4xl font-bold text-green-600">{approvedCount}</div>
                <div className="text-gray-600 mt-2">Approved</div>
              </div>
              <div className="bg-white rounded-lg p-6 text-center shadow-lg">
                <div className="text-4xl font-bold text-red-600">{rejectedCount}</div>
                <div className="text-gray-600 mt-2">Rejected</div>
              </div>
            </div>

            {/* Download Button */}
            <div className="mb-8">
              <button
                onClick={downloadResults}
                className="w-full bg-teal-500 hover:bg-teal-600 text-white py-4 rounded-lg font-bold shadow-lg transition"
              >
                ⬇️ Download Full Results (Excel)
              </button>
            </div>

            {/* Filter Buttons */}
            <div className="flex gap-4 mb-8">
              <button
                onClick={() => setFilter("all")}
                className={`flex-1 py-3 px-6 rounded-lg text-base font-bold border-2 transition ${
                  filter === "all"
                    ? 'bg-indigo-600 text-white border-indigo-600'
                    : 'bg-white text-indigo-600 border-indigo-600 hover:bg-indigo-50'
                }`}
              >
                All Teams ({validationResults.length})
              </button>
              <button
                onClick={() => setFilter("approved")}
                className={`flex-1 py-3 px-6 rounded-lg text-base font-bold border-2 transition ${
                  filter === "approved"
                    ? 'bg-green-600 text-white border-green-600'
                    : 'bg-white text-green-600 border-green-600 hover:bg-green-50'
                }`}
              >
                ✓ Approved ({approvedCount})
              </button>
              <button
                onClick={() => setFilter("rejected")}
                className={`flex-1 py-3 px-6 rounded-lg text-base font-bold border-2 transition ${
                  filter === "rejected"
                    ? 'bg-red-600 text-white border-red-600'
                    : 'bg-white text-red-600 border-red-600 hover:bg-red-50'
                }`}
              >
                ✗ Rejected ({rejectedCount})
              </button>
            </div>

            {/* Team Results */}
            <div className="bg-white rounded-2xl p-8 shadow-lg">
              <h2 className="text-2xl font-bold mb-6 text-gray-800">
                📋 Team Validation Results
                {filter !== "all" && (
                  <span className="text-base font-normal text-gray-600 ml-2">
                    (Showing {filteredResults.length} {filter} {filteredResults.length === 1 ? 'team' : 'teams'})
                  </span>
                )}
              </h2>
              {filteredResults.length === 0 ? (
                <div className="text-center py-8 text-gray-600">
                  No {filter === "all" ? "" : filter} teams found.
                </div>
              ) : (
                <div className="flex flex-col gap-4">
                  {filteredResults.map((result) => (
                    <div
                      key={result.teamNumber}
                      className={`border-2 rounded-lg p-6 ${
                        result.status === 'APPROVED'
                          ? 'border-green-500 bg-green-50'
                          : 'border-red-500 bg-red-50'
                      }`}
                    >
                      <div className="flex justify-between items-center mb-4">
                        <div>
                          <h3 className="text-xl font-bold mb-1">
                            Team #{result.teamNumber}: {result.teamName}
                          </h3>
                          <div className="text-gray-600 text-sm">{result.totalMembers} members</div>
                        </div>
                        <div
                          className={`px-4 py-2 rounded font-bold text-white ${
                            result.status === 'APPROVED' ? 'bg-green-600' : 'bg-red-600'
                          }`}
                        >
                          {result.status}
                        </div>
                      </div>

                      {result.reasons.length > 0 && (
                        <div className="bg-red-200 rounded p-3 mb-4">
                          <div className="font-bold text-red-900 mb-2">Issues:</div>
                          <ul className="list-disc pl-6">
                            {result.reasons.map((reason, idx) => (
                              <li key={idx} className="text-red-900">{reason}</li>
                            ))}
                          </ul>
                        </div>
                      )}

                      <div className="flex flex-col gap-3">
                        {result.memberStatuses.map((member, idx) => (
                          <div
                            key={idx}
                            className="bg-white border border-gray-300 rounded p-3 flex justify-between items-center flex-wrap gap-2"
                          >
                            <div className="flex-1 min-w-[200px]">
                              <div className="font-bold">{member.name || 'No name'}</div>
                              <div className="text-sm text-gray-600">{member.email}</div>
                              {member.sheets.length > 0 && (
                                <div className="text-xs text-indigo-600 mt-1 italic">
                                  📄 Present in: {member.sheets.join(', ')}
                                </div>
                              )}
                            </div>
                            <div className="flex gap-2 items-center">
                              {member.isEligible ? (
                                <span className="bg-green-200 text-green-900 px-3 py-1 rounded text-sm font-bold">
                                  ✓ Eligible
                                </span>
                              ) : (
                                <span className="bg-red-200 text-red-900 px-3 py-1 rounded text-sm font-bold">
                                  ✗ Not Eligible
                                </span>
                              )}
                              {member.isDuplicate && (
                                <span className="bg-orange-200 text-orange-900 px-3 py-1 rounded text-sm font-bold">
                                  ⚠ {member.duplicateInSameTeam ? 'Duplicate in Team' : `In Team #${member.duplicateTeams.join(', #')}`}
                                </span>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}