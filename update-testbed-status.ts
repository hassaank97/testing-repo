function main(workbook: ExcelScript.Workbook) 
{ 
    const bookingSheet = workbook.getWorksheet("Testbed Booking"); 
    const historySheet = workbook.getWorksheet("Usage History"); 
    const bookingTable = bookingSheet.getTable("TestbedTable"); 
    const historyTable = historySheet.getTable("UsageHistoryTable"); 
    const availabilityTable = bookingSheet.getTable("AvailabilityTable"); 
    const bookingRange = bookingTable.getRangeBetweenHeaderAndTotal(); 
    
    let rows = bookingRange.getValues(); 
    
    // ===================================================== // 1️⃣ CLEAR OLD HIGHLIGHTS // ===================================================== 
    bookingRange.getFormat().getFill().clear(); 
    
    // ===================================================== // 2️⃣ STRICT BOOKING CONFLICT VALIDATION // ===================================================== 
    for (let i = 0; i < rows.length; i++)
        { 
            const dateSerial1 = rows[i][0] as number;
            const timeSerial1 = rows[i][2] as number;
            const durationText1 = rows[i][3] as string;
            const testbed1 = rows[i][1];
            const status1 = rows[i][7];
            
            if (status1 !== "Booked" && status1 !== "In-Use") continue;

            const start1 = excelDateTimeToJS(dateSerial1, timeSerial1);
            const durationHours1 = parseInt(durationText1);
            const end1 = new Date(start1.getTime() + durationHours1 * 60 * 60 * 1000);
            
            for (let j = i + 1; j < rows.length; j++) { 
                    const dateSerial2 = rows[j][0] as number;
                    const timeSerial2 = rows[j][2] as number;
                    const durationText2 = rows[j][3] as string;
                    const testbed2 = rows[j][1];
                    const status2 = rows[j][7];
                    
                    if (status2 !== "Booked" && status2 !== "In-Use") continue;
                    
                    if (testbed1 === testbed2 && dateSerial1 === dateSerial2) { 
                        const start2 = excelDateTimeToJS(dateSerial2, timeSerial2);
                        const durationHours2 = parseInt(durationText2);
                        const end2 = new Date(start2.getTime() + durationHours2 * 60 * 60 * 1000);
                        const overlap = start1 < end2 && end1 > start2;
                        
                        if (overlap) {
                            bookingRange.getRow(i).getFormat().getFill().setColor("#FF4D4D");
                            bookingRange.getRow(j).getFormat().getFill().setColor("#FF4D4D");
                            const msg = 
                            `🚨 BOOKING CONFLICT DETECTED!

                            Testbed: ${testbed1}

                            Entry 1:
                            ${start1.toLocaleString()} - ${end1.toLocaleString()}

                            Entry 2:
                            ${start2.toLocaleString()} - ${end2.toLocaleString()}

                            Kindly choose a different time.`;
                            
                                throw new Error(msg);
                            }
                        }
                    }
                }
                
                // ===================================================== // 3️⃣ MOVE RELEASED BOOKINGS TO HISTORY // =====================================================
                for (let i = rows.length - 1; i >= 0; i--) {
                    if (rows[i][7] === "Released") {
                        historyTable.addRow(0, rows[i]);
                        bookingTable.deleteRowsAt(i, 1);
                    }
                }
                
                // Refresh rows
                rows = bookingTable.getRangeBetweenHeaderAndTotal().getValues();
                const availabilityRange = availabilityTable.getRangeBetweenHeaderAndTotal();
                const availabilityRows = availabilityRange.getValues();
                
                // ===================================================== // 4️⃣ RESET AVAILABILITY // =====================================================
                for (let i = 0; i < availabilityRows.length; i++) { 
                    availabilityRange.getCell(i, 1).setValue("Free");
                    availabilityRange.getCell(i, 2).setValue("");
                }
                    
                // ===================================================== // 5️⃣ RECALCULATE STATUS + MERGE MULTIPLE PROJECTS // =====================================================
                for (let j = 0; j < availabilityRows.length; j++) {
                    const testbedName = availabilityRows[j][0];
                    let statusPriority: string = "Free";
                    let purposes: string[] = [];
                    
                    for (let i = 0; i < rows.length; i++) {
                        const bookingTestbed = rows[i][1];
                        const purpose = rows[i][6] as string;
                        const status = rows[i][7] as string;
                        
                        if (bookingTestbed !== testbedName) continue;
                        
                        if (status !== "Booked" && status !== "In-Use") continue;
                        
                        // Collect purposes (avoid duplicates)
                        if (purpose && !purposes.includes(purpose)) {
                            purposes.push(purpose);
                        }
                        
                        // Status priority: In-Use > Booked > Free
                        if (status === "In-Use") { 
                            statusPriority = "In-Use";
                        }
                        
                        else if (status === "Booked" && statusPriority !== "In-Use") {
                            statusPriority = "Booked"; }
                        }
                        
                        const statusCell = availabilityRange.getCell(j, 1);
                        const projectCell = availabilityRange.getCell(j, 2);
                        
                        statusCell.setValue(statusPriority);
                        projectCell.setValue(purposes.join(", ")); 
                    }
                    
                    console.log("✅ Booking validation + sync completed successfully."); }
                    
                    // ===================================================== // Excel Serial Date + Time → JS Date // =====================================================
                    function excelDateTimeToJS(dateSerial: number, timeSerial: number): Date {
                        const excelEpoch = new Date(1899, 11, 30);
                        const millisecondsFromDays = dateSerial * 24 * 60 * 60 * 1000;
                        const millisecondsFromTime = timeSerial * 24 * 60 * 60 * 1000;
                        return new Date(excelEpoch.getTime() + millisecondsFromDays + millisecondsFromTime);
                    }