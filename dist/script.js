var NoCancellationsList = [];
var WithCancellationsList = [];
//New
var netFieldRoutes = [];
var grossFieldRoutes = [];
//end new
var SalesmenDatabaseList = [];
var collectedGrossAndNet = [];
var netRevTableData = [];

/**
 * TODO:
 * Cancels are off
 * FieldRoutes
 * Removing Inactive People(RealGReen manual)
 * -----
 * for fieldroutes, the sales reps are all included. 
 * Just take the report with all for gross
 * for net, use active for the ones what STILL have subs.
 * 
 */

const formatCurrency = value => {
  return new Intl.NumberFormat('en-US', {
    style: 'currency',
    currency: 'USD'
  }).
    format(value);
};

const formatPercent = value => {
  return parseFloat(value).toFixed(2) + '%';
};

const highlightTop10Percent = tbodyId => {
  const tbody = document.getElementById(tbodyId);
  const rows = Array.from(tbody.getElementsByTagName('tr'));
  const top10PercentCount = Math.ceil(rows.length * 0.1);

  rows.slice(0, top10PercentCount).forEach(row => {
    row.classList.add('table-success');
  });
};
const highlightBottom10Percent = tbodyId => {
  const tbody = document.getElementById(tbodyId);
  const rows = Array.from(tbody.getElementsByTagName('tr'));
  const bottom10PercentCount = Math.ceil(rows.length * 0.1);

  rows.slice(-bottom10PercentCount).forEach(row => {
    row.classList.add('table-danger');
  });
};
function recallCancels() {
  console.log(WithCancellationsList);
}
function recallNoCancels() {
  console.log(NoCancellationsList);
}

function doThisFirst() {
  NoCancellationsList.forEach(objA => {
    const userById = netFieldRoutes.find(user => user['Sales Rep'].trim() === objA.GroupBy.trim());
    if (userById) {
      const addVal = Number(userById["Total Revenue"]) || 0;
      console.log("Updating", objA.GroupBy, "by", addVal, ". ORIGINAL VALUE WAS ", objA.NetAfterDiscount, " so it should be", (objA.NetAfterDiscount+addVal));
      objA.NetAfterDiscount += addVal;
    }
  });

  WithCancellationsList.forEach(objA => {
    const userById = grossFieldRoutes.find(user => user['Sales Rep'].trim() === objA.GroupBy.trim());
    if (userById) {
      const addVal = Number(userById["Total Revenue"]) || 0;
      console.log("Updating (WithCanc)", objA.GroupBy, "by", addVal, ". ORIGINAL VALUE WAS ", objA.NetAfterDiscount, " so it should be", (objA.NetAfterDiscount+addVal));
      objA.NetAfterDiscount += addVal;
    }
  });
}


/**
 * ADDFUNCTION
 * This function combines the two data sets and adds whats relavent
 * fix the way it works
 */
/**
function addFieldRoutes(objectRG, objectFR){
console.log("gettin fr");console.log(objectFR);console.log("gettin RG");
console.log(objectRG)
  objectRG.forEach(objA => {
    const userById = objectFR.find(user => user['Sales Rep'] ===objA.GroupBy);
    if (userById) {
      objA.NetAfterAllDiscounts += Number(userById["Total Revenue"]);
    
    }
  });

  console.log("Job done adding");
}*/
/*The Restart Begins*/

document.getElementById("wCans").addEventListener("change", function () {
  var reader = new FileReader();
  reader.onload = function () {
    var arrayBuffer = this.result,
      array = new Uint8Array(arrayBuffer),
      binaryString = String.fromCharCode.apply(null, array);

    console.log("dude it's 1");
    /* Call XLSX */
    var workbook = XLSX.read(binaryString, {
      type: "binary"
    });

    /* DO SOMETHING WITH workbook HERE */
    var first_sheet_name = workbook.SheetNames[0];
    /* Get worksheet */
    var worksheet = workbook.Sheets[first_sheet_name];

    var data = XLSX.utils.sheet_to_json(worksheet, {
      raw: true
    });

    WithCancellationsList = data;
    console.log(WithCancellationsList);
  };
  reader.readAsArrayBuffer(this.files[0]);
});

document.getElementById("wOutCans").addEventListener("change", function () {
  var reader = new FileReader();
  reader.onload = function () {
    var arrayBuffer = this.result,
      array = new Uint8Array(arrayBuffer),
      binaryString = String.fromCharCode.apply(null, array);

    console.log("dude it's 1");
    /* Call XLSX */
    var workbook = XLSX.read(binaryString, {
      type: "binary"
    });

    console.log("dude it's 2");
    /* DO SOMETHING WITH workbook HERE */
    var first_sheet_name = workbook.SheetNames[0];

    /* Get worksheet */
    var worksheet = workbook.Sheets[first_sheet_name];

    var data = XLSX.utils.sheet_to_json(worksheet, {
      raw: true
    });

    NoCancellationsList = data;
    console.log(NoCancellationsList);

  };
  reader.readAsArrayBuffer(this.files[0]);
});

document.getElementById("salesMenFile").addEventListener("change", function () {
  var reader = new FileReader();
  reader.onload = function () {
    var arrayBuffer = this.result,
      array = new Uint8Array(arrayBuffer),
      binaryString = String.fromCharCode.apply(null, array);

    console.log("dude it's 1");
    /* Call XLSX */
    var workbook = XLSX.read(binaryString, {
      type: "binary"
    });

    console.log("dude it's 2");
    /* DO SOMETHING WITH workbook HERE */
    var first_sheet_name = workbook.SheetNames[0];

    /* Get worksheet */
    var worksheet = workbook.Sheets[first_sheet_name];

    var data = XLSX.utils.sheet_to_json(worksheet, {
      raw: true
    });

    SalesmenDatabaseList = data;
    console.log(SalesmenDatabaseList);

  };
  reader.readAsArrayBuffer(this.files[0]);
});

//netFieldRoutes
document.getElementById("fNet").addEventListener("change", function () {
  var reader = new FileReader();
  reader.onload = function () {
    var arrayBuffer = this.result,
      array = new Uint8Array(arrayBuffer),
      binaryString = String.fromCharCode.apply(null, array);

    console.log("dude it's 1");
    /* Call XLSX */
    var workbook = XLSX.read(binaryString, {
      type: "binary"
    });

    /* DO SOMETHING WITH workbook HERE */
    var first_sheet_name = workbook.SheetNames[0];
    /* Get worksheet */
    var worksheet = workbook.Sheets[first_sheet_name];

    var data = XLSX.utils.sheet_to_json(worksheet, {
      raw: true
    });

    netFieldRoutes = data;
    console.log(netFieldRoutes);
  };
  reader.readAsArrayBuffer(this.files[0]);
});

//grossFieldRoutes
document.getElementById("fGross").addEventListener("change", function () {
  var reader = new FileReader();
  reader.onload = function () {
    var arrayBuffer = this.result,
      array = new Uint8Array(arrayBuffer),
      binaryString = String.fromCharCode.apply(null, array);

    console.log("dude it's 1");
    /* Call XLSX */
    var workbook = XLSX.read(binaryString, {
      type: "binary"
    });

    /* DO SOMETHING WITH workbook HERE */
    var first_sheet_name = workbook.SheetNames[0];
    /* Get worksheet */
    var worksheet = workbook.Sheets[first_sheet_name];

    var data = XLSX.utils.sheet_to_json(worksheet, {
      raw: true
    });

    grossFieldRoutes = data;
    console.log(grossFieldRoutes);
  };
  reader.readAsArrayBuffer(this.files[0]);
});




function collectDataIntoFirstTable() {
/**
 * var NoCancellationsList = [];
var WithCancellationsList = [];
//New
var netFieldRoutes = [];
var grossFieldRoutes = [];
 */

  //net
  //addFieldRoutes(NoCancellationsList,netFieldRoutes)
  //function addFieldRoutes(objectRG, objectFR){
//console.log("gettin fr");console.log(objectFR);console.log("gettin RG");
//console.log(objectRG)
  doThisFirst();
  
  //console.log("Job done adding");
//}
  //gross
  
  //take the No Cans
  function getTheNonCans() {
    return NoCancellationsList;
  }
  //console.log("dude new run")
  //Take the Cans
  function getTheCans() {
    return WithCancellationsList;
  }
  function getFRNet() {
    //return WithCancellationsList;
  }
  function getFRGross() {
    //return WithCancellationsList;
  }

  //Let's Add the cancel rates to each object
  function addingCancelPercent(jsonObject) {
    function calculatePercentageDrop(initialValue, finalValue) {
      const difference = initialValue - finalValue;
      const percentageDrop = difference / initialValue * 100; // Round up before converting to string
      return percentageDrop.toFixed(2).toString();
    }

    for (var y = 0; y < jsonObject.length; y++) {
      const initialValue = jsonObject[y]["Gross Rev"];
      const finalValue = jsonObject[y]["Net Rev."];

      const dropPercentage = calculatePercentageDrop(initialValue, finalValue) != "NaN" ? calculatePercentageDrop(initialValue, finalValue) : "100.00";

      console.log("The percentage drop (rounded up) is:", dropPercentage, "%");
      jsonObject[y]["Cancel %"] = dropPercentage;
    }
  }


  //Let's organize by cancel percent and add ranks
  function ranksAndSorting(input) {
    function sortByCancelAndNetRev(data) {
      return data.sort((a, b) => {
        // Sort by Cancel % (ascending)
        if (a["Cancel %"] !== null && b["Cancel %"] !== null) {
          if (a["Cancel %"] < b["Cancel %"]) return -1;
          if (a["Cancel %"] > b["Cancel %"]) return 1;
        } else if (a["Cancel %"] === null && b["Cancel %"] !== null) {
          return 1; // Null values come last
        } else if (a["Cancel %"] !== null && b["Cancel %"] === null) {
          return -1;
        }

        // If Cancel % is equal, sort by Net Rev (descending)
        return b["Net Rev."] - a["Net Rev."];
      });
    }


    function addRanks(data) {
      let rank = 1;
      let prevCancel = null; // Track previous cancel percentage
      return data.map((item, index) => {
        if (item["Cancel %"] !== prevCancel) {
          rank = 1; // Reset rank for new cancel % group
        }
        prevCancel = item["Cancel %"];
        return { ...item, "CXL Rank": rank++ }; // Add rank and spread existing properties
      });
    }

    const data = input;

    const sortedData = sortByCancelAndNetRev(data.slice()); // Sort a copy to avoid modifying original data
    const rankedData = addRanks(sortedData);

    console.log(rankedData);
    collectedGrossAndNet = rankedData;
  }

  function daTable(incomingData) {
    const rankedData = incomingData;
    const tableBody = document.getElementById("tableData");
    var count = 1;
    rankedData.forEach(item => {
      const tableRow = document.createElement("tr");

      const repCell = document.createElement("td");
      repCell.textContent = item.Rep;
      tableRow.appendChild(repCell);

      const grossRevCell = document.createElement("td");
      grossRevCell.textContent = formatCurrency(item["Gross Rev"]); // Assuming numeric value
      tableRow.appendChild(grossRevCell);

      const netRevCell = document.createElement("td");
      netRevCell.textContent = formatCurrency(item["Net Rev."]); // Assuming numeric value
      tableRow.appendChild(netRevCell);

      const cancelCell = document.createElement("td");
      cancelCell.textContent = formatPercent(item["Cancel %"]); // Assuming numeric or string value
      tableRow.appendChild(cancelCell);

      const rankCell = document.createElement("td");
      //rankCell.textContent = item["CXL Rank"];
      rankCell.textContent = count;
      count++;
      tableRow.appendChild(rankCell);

      tableBody.appendChild(tableRow);
    });

    highlightTop10Percent('tableData');
    highlightBottom10Percent('tableData');
  }

  //Combine the two by using the salesmen, the net sales, and the gross sales -- ensuring the ones with no gross sales is zero dollars and saving them as a JSON object. 
  function CombineCansAndNotCans() {
    var noCans = getTheNonCans();
    var wCans = getTheCans();
    console.log("the length of no cans is: " + noCans.length);
    console.log("the length of cans is: " + wCans.length);
    for (var x = 0; x < wCans.length; x++) {
      console.log(wCans[x]);
      console.log(x);
      let hasAaron = noCans.find(person => person.GroupBy === wCans[x].GroupBy);
      console.log("there is a ");
      console.log(hasAaron);
      console.log(hasAaron ? hasAaron["GroupBy"] : "Nothing");

      const object1 = { "Rep": wCans[x].GroupBy, "Gross Rev": wCans[x].NetAfterDiscount, "Net Rev.": hasAaron ? hasAaron.NetAfterDiscount : 0.00, "Cancel %": 0.00, "CXL Rank": 0 };
      collectedGrossAndNet.push(object1);

    }


  }


  //Now we need to take the data and prepare it for the second table!
  //We will first: sort the data and put it into it's own array
  function sortByNetRevDesc(data) {
    return data.sort((a, b) => {
      // Parse Net Rev values to numbers (handle non-numeric values)
      const netRevA = parseFloat(a["Net Rev."]);
      const netRevB = parseFloat(b["Net Rev."]);

      // Sort by Net Rev (descending)
      return netRevB - netRevA;
    });
  }

  //Then we will add it to it's own table
  function daTable2(incomingData) {
    const rankedData = incomingData;
    const tableBody = document.getElementById("tableData2");
    var count = 1;
    rankedData.forEach(item => {
      const tableRow = document.createElement("tr");

      const repCell = document.createElement("td");
      repCell.textContent = item.Rep;
      tableRow.appendChild(repCell);

      const cancelCell = document.createElement("td");
      cancelCell.textContent = formatPercent(item["Cancel %"]); // Assuming numeric or string value
      tableRow.appendChild(cancelCell);

      const netRevCell = document.createElement("td");
      netRevCell.textContent = formatCurrency(item["Net Rev."]); // Assuming numeric value
      tableRow.appendChild(netRevCell);



      const rankCell = document.createElement("td");
      rankCell.textContent = count;
      count++;
      tableRow.appendChild(rankCell);

      tableBody.appendChild(tableRow);
    });

    highlightTop10Percent('tableData2');
    highlightBottom10Percent('tableData2');
  }


  function collectDataForThirdArray(salesmenData, locationData) {
    // Create a map from rep initials to team names
    const teamMap = new Map();
    for (const location of locationData) {
      teamMap.set(location.Initial, location.Team);
    }

    // Create a map to accumulate net revenue and cancellation percentage per team
    const result = new Map();
    for (const salesman of salesmenData) {
      const repInitial = salesman.Rep.split(' - ')[0];
      const team = teamMap.get(repInitial);

      if (!team) {
        console.warn(`No team found for rep initial: ${repInitial}`);
        continue;
      }

      if (!result.has(team)) {
        result.set(team, { totalNet: 0, totalCancelPercent: 0, count: 0 });
      }

      const teamData = result.get(team);
      teamData.totalNet += salesman['Gross Rev'];
      //teamData.totalCancelPercent += parseFloat(salesman['Cancel %']);
      teamData.totalCancelPercent += salesman['Net Rev.']
      teamData.count += 1;
    }

    // Create the final JSON object
    const finalResult = [];
    for (const [team, data] of result.entries()) {
      finalResult.push({
        Location: team,
        "Total Net": data.totalNet.toFixed(2),
        "Cancel Percent": (100*(1-(data.totalCancelPercent / data.totalNet))).toFixed(2)
      });

    }

    console.log(finalResult);
    return finalResult;
  }

  //Then take on the grand total and the average and place them where they need be.
  function daTable3(incomingData3) {
    const tbody = document.getElementById('tableData3');
    let grandTotalNet = 0;
    let totalCancelPercent = 0;
    let cancelPercentCount = 0;

    incomingData3.forEach(item => {
      const row = document.createElement('tr');

      const locationCell = document.createElement('td');
      locationCell.textContent = item.Location;
      row.appendChild(locationCell);

      const totalNetCell = document.createElement('td');
      totalNetCell.textContent = formatCurrency(item["Total Net"]);
      row.appendChild(totalNetCell);

      const cancelPercentCell = document.createElement('td');
      cancelPercentCell.textContent = formatPercent(item["Cancel Percent"]);
      row.appendChild(cancelPercentCell);

      tbody.appendChild(row);

      grandTotalNet += parseFloat(item["Total Net"]);
      totalCancelPercent += parseFloat(item["Cancel Percent"]);
      cancelPercentCount++;



    });

    const grandTotalNetCell = document.getElementById('grandTotalNet');
    grandTotalNetCell.textContent = formatCurrency(grandTotalNet.toFixed(2));

    const averageCancelPercentCell = document.getElementById('averageCancelPercent');
    averageCancelPercentCell.textContent = formatPercent((totalCancelPercent / cancelPercentCount).toFixed(2));

  }

  CombineCansAndNotCans();
  console.log(collectedGrossAndNet);

  addingCancelPercent(collectedGrossAndNet);

  console.log(collectedGrossAndNet);
  function sortByCancelPercent(data) {
    return data.sort((a, b) => {
      // Parse Cancel % values to numbers (handle non-numeric values)
      const cancelA = parseFloat(a["Cancel %"].replace(/,/g, '')); // Remove commas (if present)
      const cancelB = parseFloat(b["Cancel %"].replace(/,/g, ''));

      // Sort by Cancel % (ascending)
      if (isNaN(cancelA) && !isNaN(cancelB)) {
        return 1; // Nullish values come last
      } else if (!isNaN(cancelA) && isNaN(cancelB)) {
        return -1;
      } else if (!isNaN(cancelA) && !isNaN(cancelB)) {
        return cancelA - cancelB;
      }
      return 0; // Equal values (shouldn't happen with parsing)
    });
  }
  ranksAndSorting(collectedGrossAndNet);
  collectedGrossAndNet = sortByCancelPercent(collectedGrossAndNet.slice()); // Sort a copy to avoid modifying original data


  daTable(collectedGrossAndNet);



  const jsonData = collectedGrossAndNet;

  const netRevTableData = sortByNetRevDesc(jsonData.slice()); // Sort a copy to avoid modifying original data

  daTable2(netRevTableData);
  daTable3(collectDataForThirdArray(collectedGrossAndNet, SalesmenDatabaseList));

}



/*The Restart Ends */

// ---- Utility: clear old highlight classes ----
function clearHighlights(tbodyId) {
  const rows = document.getElementById(tbodyId).querySelectorAll("tr");
  rows.forEach(row => row.classList.remove("table-success", "table-danger"));
}

// ---- Button: Renumber ranks ----
document.getElementById("renumberRanksBtn").addEventListener("click", () => {
  const tableIds = ["tableData", "tableData2"];
  tableIds.forEach(id => {
    const rows = document.getElementById(id).querySelectorAll("tr");
    rows.forEach((row, i) => {
      const rankCell = row.lastElementChild; // assumes last <td> = rank
      if (rankCell) rankCell.textContent = i + 1;
    });
  });
  alert("Ranks have been renumbered.");
});

// ---- Button: Reapply highlights (top/bottom 10%) ----
document.getElementById("reapplyHighlightsBtn").addEventListener("click", () => {
  const tableIds = ["tableData", "tableData2"];

  tableIds.forEach(id => {
    clearHighlights(id);
    highlightTop10Percent(id);
    highlightBottom10Percent(id);
  });

  alert("Highlights reapplied.");
});
