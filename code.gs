function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Event Management System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function authenticateUser(username, password) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      initializeApp(); 
      usersSheet = ss.getSheetByName('Users');
    }
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var email = row[2];    
      var pwd = row[3];      
      var role = row[4];     
      var status = row[5];   
      if (email === username && pwd === password) {
        if (status !== 'Active') {
          return {
            success: false,
            message: 'Account is inactive. Please contact administrator.'
          };
        }
        return {
          success: true,
          username: username,
          role: role,
          message: 'Login successful'
        };
      }
    }
    return {
      success: false,
      message: 'Invalid email or password'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getUserIdByEmail(email) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      return {
        success: false,
        message: 'Users sheet not found'
      };
    }
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] === email) {
        return {
          success: true,
          userId: data[i][0]
        };
      }
    }
    return {
      success: false,
      message: 'User not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function updatePassword(email, oldPassword, newPassword) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      return {
        success: false,
        message: 'Users sheet not found'
      };
    }
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] === email) {
        if (data[i][3] !== oldPassword) {
          return {
            success: false,
            message: 'Current password is incorrect'
          };
        }
        var rowNum = i + 1;
        usersSheet.getRange(rowNum, 4).setValue(newPassword);
        return {
          success: true,
          message: 'Password updated successfully'
        };
      }
    }
    return {
      success: false,
      message: 'User not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getUsers() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      initializeApp();
      usersSheet = ss.getSheetByName('Users');
    }
    var data = usersSheet.getDataRange().getValues();
    var headers = data[0];
    var users = [];
    for (var i = 1; i < data.length; i++) {
      var user = {};
      for (var j = 0; j < headers.length; j++) {
        user[headers[j]] = data[i][j];
      }
      users.push(user);
    }
    return {
      success: true,
      data: users
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function addUser(userData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      return {
        success: false,
        message: 'Users sheet not found'
      };
    }
    var lastRow = usersSheet.getLastRow();
    var newId = 1;
    if (lastRow > 1) {
      var lastId = usersSheet.getRange(lastRow, 1).getValue();
      newId = parseInt(lastId) + 1;
    }
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] === userData.Email) {
        return {
          success: false,
          message: 'Email already exists'
        };
      }
    }
    var newRow = [
      newId,
      userData.Name || '',
      userData.Email || '',
      userData.Password || '',
      userData.Role || 'User',
      userData.Status || 'Active'
    ];
    usersSheet.appendRow(newRow);
    return {
      success: true,
      message: 'User added successfully',
      userId: newId
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function updateUser(userId, userData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      return {
        success: false,
        message: 'Users sheet not found'
      };
    }
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === userId) {
        if (data[i][2] !== userData.Email) {
          for (var j = 1; j < data.length; j++) {
            if (j !== i && data[j][2] === userData.Email) {
              return {
                success: false,
                message: 'Email already exists'
              };
            }
          }
        }
        var rowNum = i + 1;
        usersSheet.getRange(rowNum, 2).setValue(userData.Name || '');
        usersSheet.getRange(rowNum, 3).setValue(userData.Email || '');
        usersSheet.getRange(rowNum, 4).setValue(userData.Password || '');
        usersSheet.getRange(rowNum, 5).setValue(userData.Role || 'User');
        usersSheet.getRange(rowNum, 6).setValue(userData.Status || 'Active');
        return {
          success: true,
          message: 'User updated successfully'
        };
      }
    }
    return {
      success: false,
      message: 'User not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function deleteUser(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      return {
        success: false,
        message: 'Users sheet not found'
      };
    }
    var data = usersSheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === userId) {
        if (data[i][4] === 'Admin') {
          var adminCount = 0;
          for (var j = 1; j < data.length; j++) {
            if (data[j][4] === 'Admin') {
              adminCount++;
            }
          }
          if (adminCount <= 1) {
            return {
              success: false,
              message: 'Cannot delete the last admin user'
            };
          }
        }
        usersSheet.deleteRow(i + 1);
        return {
          success: true,
          message: 'User deleted successfully'
        };
      }
    }
    return {
      success: false,
      message: 'User not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getDocuments(userEmail, userRole) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var documentsSheet = ss.getSheetByName('Documents');
    if (!documentsSheet) {
      initializeDocumentsSheet();
      documentsSheet = ss.getSheetByName('Documents');
    }
    var data = documentsSheet.getDataRange().getValues();
    var headers = data[0];
    var documents = [];
    if (userRole === 'Admin') {
      for (var i = 1; i < data.length; i++) {
        var doc = {};
        for (var j = 0; j < headers.length; j++) {
          doc[headers[j]] = data[i][j];
        }
        documents.push(doc);
      }
    } else {
      var usersSheet = ss.getSheetByName('Users');
      var usersData = usersSheet.getDataRange().getValues();
      var currentUserId = null;
      for (var i = 1; i < usersData.length; i++) {
        if (usersData[i][2] === userEmail) { 
          currentUserId = usersData[i][0]; 
          break;
        }
      }
      for (var i = 1; i < data.length; i++) {
        if (data[i][1] === currentUserId) { 
          var doc = {};
          for (var j = 0; j < headers.length; j++) {
            doc[headers[j]] = data[i][j];
          }
          documents.push(doc);
        }
      }
    }
    return {
      success: true,
      data: documents
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function addDocument(docData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var documentsSheet = ss.getSheetByName('Documents');
    if (!documentsSheet) {
      return {
        success: false,
        message: 'Documents sheet not found'
      };
    }
    var lastRow = documentsSheet.getLastRow();
    var newId = 1;
    if (lastRow > 1) {
      var lastId = documentsSheet.getRange(lastRow, 1).getValue();
      newId = parseInt(lastId) + 1;
    }
    var timestamp = new Date().toISOString();
    var newRow = [
      newId,
      docData.UserID || '',
      docData['Project Name'] || '',
      docData['Event Date'] || '',
      docData['Submitted By'] || '',
      docData.Description || '',
      docData['Photo URL'] || '',
      timestamp,
      timestamp
    ];
    documentsSheet.appendRow(newRow);
    addLog(newId, docData.UserID || '', 'Created');
    return {
      success: true,
      message: 'Document added successfully',
      docId: newId
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function updateDocument(docId, docData, userEmail, userRole) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var documentsSheet = ss.getSheetByName('Documents');
    if (!documentsSheet) {
      return {
        success: false,
        message: 'Documents sheet not found'
      };
    }
    var data = documentsSheet.getDataRange().getValues();
    var currentUserId = null;
    if (userRole !== 'Admin') {
      var usersSheet = ss.getSheetByName('Users');
      var usersData = usersSheet.getDataRange().getValues();
      for (var i = 1; i < usersData.length; i++) {
        if (usersData[i][2] === userEmail) {
          currentUserId = usersData[i][0];
          break;
        }
      }
    }
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === docId) {
        var docUserId = data[i][1]; 
        if (userRole !== 'Admin' && docUserId !== currentUserId) {
          return {
            success: false,
            message: 'You can only update your own documents'
          };
        }
        var rowNum = i + 1;
        var timestamp = new Date().toISOString();
        documentsSheet.getRange(rowNum, 2).setValue(docData.UserID || '');
        documentsSheet.getRange(rowNum, 3).setValue(docData['Project Name'] || '');
        documentsSheet.getRange(rowNum, 4).setValue(docData['Event Date'] || '');
        documentsSheet.getRange(rowNum, 5).setValue(docData['Submitted By'] || '');
        documentsSheet.getRange(rowNum, 6).setValue(docData.Description || '');
        documentsSheet.getRange(rowNum, 7).setValue(docData['Photo URL'] || '');
        documentsSheet.getRange(rowNum, 9).setValue(timestamp);  
        addLog(docId, docData.UserID || '', 'Updated');
        return {
          success: true,
          message: 'Document updated successfully'
        };
      }
    }
    return {
      success: false,
      message: 'Document not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function deleteDocument(docId, userEmail, userRole) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var documentsSheet = ss.getSheetByName('Documents');
    if (!documentsSheet) {
      return {
        success: false,
        message: 'Documents sheet not found'
      };
    }
    var data = documentsSheet.getDataRange().getValues();
    var currentUserId = null;
    if (userRole !== 'Admin') {
      var usersSheet = ss.getSheetByName('Users');
      var usersData = usersSheet.getDataRange().getValues();
      for (var i = 1; i < usersData.length; i++) {
        if (usersData[i][2] === userEmail) {
          currentUserId = usersData[i][0];
          break;
        }
      }
    }
    for (var i = 1; i < data.length; i++) {
      if (data[i][0] === docId) {
        var docUserId = data[i][1]; 
        if (userRole !== 'Admin' && docUserId !== currentUserId) {
          return {
            success: false,
            message: 'You can only delete your own documents'
          };
        }
        addLog(docId, docUserId, 'Deleted');
        documentsSheet.deleteRow(i + 1);
        return {
          success: true,
          message: 'Document deleted successfully'
        };
      }
    }
    return {
      success: false,
      message: 'Document not found'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function addLog(docId, userId, action) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logsSheet = ss.getSheetByName('Logs');
    if (!logsSheet) {
      initializeLogsSheet();
      logsSheet = ss.getSheetByName('Logs');
    }
    var lastRow = logsSheet.getLastRow();
    var newId = 1;
    if (lastRow > 1) {
      var lastId = logsSheet.getRange(lastRow, 1).getValue();
      newId = parseInt(lastId) + 1;
    }
    var timestamp = new Date().toISOString();
    var newRow = [
      newId,
      docId,
      userId,
      action,
      timestamp
    ];
    logsSheet.appendRow(newRow);
    return {
      success: true,
      message: 'Log added successfully',
      logId: newId
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getLogs(userEmail, userRole) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logsSheet = ss.getSheetByName('Logs');
    if (!logsSheet) {
      initializeLogsSheet();
      logsSheet = ss.getSheetByName('Logs');
    }
    var data = logsSheet.getDataRange().getValues();
    var headers = data[0];
    var logs = [];
    if (userRole === 'Admin') {
      for (var i = 1; i < data.length; i++) {
        var log = {};
        for (var j = 0; j < headers.length; j++) {
          log[headers[j]] = data[i][j];
        }
        logs.push(log);
      }
    } else {
      var usersSheet = ss.getSheetByName('Users');
      var usersData = usersSheet.getDataRange().getValues();
      var currentUserId = null;
      for (var i = 1; i < usersData.length; i++) {
        if (usersData[i][2] === userEmail) { 
          currentUserId = usersData[i][0]; 
          break;
        }
      }
      for (var i = 1; i < data.length; i++) {
        if (data[i][2] === currentUserId) { 
          var log = {};
          for (var j = 0; j < headers.length; j++) {
            log[headers[j]] = data[i][j];
          }
          logs.push(log);
        }
      }
    }
    return {
      success: true,
      data: logs
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getOrCreateAssetsFolder() {
  try {
    var folders = DriveApp.getFoldersByName('ASSETS');
    if (folders.hasNext()) {
      return folders.next();
    } else {
      var folder = DriveApp.createFolder('ASSETS');
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return folder;
    }
  } catch (error) {
    throw new Error('Failed to create/access ASSETS folder: ' + error.message);
  }
}
function createFolderStructure(projectName) {
  try {
    var assetsFolder = getOrCreateAssetsFolder();
    // Clean project name and add timestamp to make unique
    var cleanName = projectName.replace(/[^a-zA-Z0-9\s]/g, '').trim().replace(/\s+/g, '_');
    var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    var folderName = cleanName + '_' + timestamp;

    var newFolder = assetsFolder.createFolder(folderName);
    newFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return newFolder;
  } catch (error) {
    throw new Error('Failed to create folder structure: ' + error.message);
  }
}
function uploadFile(fileData, fileName, mimeType) {
  try {
    if (!fileData || !fileName) {
      return {
        success: false,
        message: 'File data and name are required'
      };
    }
    var folder = getOrCreateAssetsFolder();
    var base64Data = fileData.split(',')[1];
    var blob = Utilities.newBlob(
      Utilities.base64Decode(base64Data),
      mimeType || 'image/jpeg',
      fileName
    );
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var fileUrl = 'https://drive.google.com/uc?export=view&id=' + file.getId();
    return {
      success: true,
      url: fileUrl,
      id: file.getId(),
      name: fileName,
      message: 'File uploaded successfully'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Upload error: ' + error.message
    };
  }
}
function uploadMultipleFiles(filesData, userId, docId, projectName) {
  try {
    if (!filesData || filesData.length === 0) {
      return {
        success: false,
        message: 'No files provided'
      };
    }

    // SINGLE IMAGE: Upload directly to ASSETS folder, return direct image URL
    if (filesData.length === 1) {
      var singleFile = filesData[0];
      var base64Data = singleFile.data.split(',')[1];
      var folder = getOrCreateAssetsFolder();

      // Add timestamp to filename to make unique
      var timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
      var fileExt = singleFile.name.substring(singleFile.name.lastIndexOf('.'));
      var cleanName = singleFile.name.substring(0, singleFile.name.lastIndexOf('.')).replace(/[^a-zA-Z0-9]/g, '_');
      var uniqueFileName = cleanName + '_' + timestamp + fileExt;

      var blob = Utilities.newBlob(
        Utilities.base64Decode(base64Data),
        singleFile.mimeType,
        uniqueFileName
      );
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

      // Direct viewable image URL
      var fileUrl = 'https://drive.google.com/uc?export=view&id=' + file.getId();

      return {
        success: true,
        type: 'single',
        url: fileUrl,
        fileId: file.getId(),
        fileName: uniqueFileName,
        message: 'Image uploaded successfully'
      };
    }

    // MULTIPLE IMAGES: Create folder inside ASSETS, return folder URL
    var targetFolder = createFolderStructure(projectName);
    var uploadedFiles = [];

    for (var i = 0; i < filesData.length; i++) {
      var fileInfo = filesData[i];
      var base64Data = fileInfo.data.split(',')[1];
      var blob = Utilities.newBlob(
        Utilities.base64Decode(base64Data),
        fileInfo.mimeType,
        fileInfo.name
      );
      var file = targetFolder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      uploadedFiles.push({
        name: fileInfo.name,
        id: file.getId(),
        url: 'https://drive.google.com/uc?export=view&id=' + file.getId()
      });
    }

    // Folder URL to view all images
    var folderUrl = 'https://drive.google.com/drive/folders/' + targetFolder.getId();

    return {
      success: true,
      type: 'multiple',
      url: folderUrl,
      folderId: targetFolder.getId(),
      folderName: targetFolder.getName(),
      filesCount: uploadedFiles.length,
      files: uploadedFiles,
      message: uploadedFiles.length + ' images uploaded to folder: ' + targetFolder.getName()
    };
  } catch (error) {
    return {
      success: false,
      message: 'Upload error: ' + error.message
    };
  }
}
function getAssetsStats() {
  try {
    var folders = DriveApp.getFoldersByName('ASSETS');
    if (!folders.hasNext()) {
      return {
        success: true,
        totalFiles: 0,
        totalSize: 0
      };
    }
    var folder = folders.next();
    var files = folder.getFiles();
    var totalFiles = 0;
    var totalSize = 0;
    while (files.hasNext()) {
      var file = files.next();
      totalFiles++;
      totalSize += file.getSize();
    }
    var totalSizeMB = (totalSize / (1024 * 1024)).toFixed(2);
    return {
      success: true,
      totalFiles: totalFiles,
      totalSize: totalSize,
      totalSizeMB: totalSizeMB
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getDashboardStats() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    var usersData = usersSheet ? usersSheet.getDataRange().getValues() : [];
    var totalUsers = Math.max(0, usersData.length - 1);
    var activeUsers = 0;
    var inactiveUsers = 0;
    var adminUsers = 0;
    var regularUsers = 0;
    for (var i = 1; i < usersData.length; i++) {
      if (usersData[i][5] === 'Active') activeUsers++;
      if (usersData[i][5] === 'Inactive') inactiveUsers++;
      if (usersData[i][4] === 'Admin') adminUsers++;
      if (usersData[i][4] === 'User') regularUsers++;
    }
    var documentsSheet = ss.getSheetByName('Documents');
    var documentsData = documentsSheet ? documentsSheet.getDataRange().getValues() : [];
    var totalDocuments = Math.max(0, documentsData.length - 1);
    var userDocCounts = {};
    for (var i = 1; i < documentsData.length; i++) {
      var userId = documentsData[i][1];
      userDocCounts[userId] = (userDocCounts[userId] || 0) + 1;
    }
    var logsSheet = ss.getSheetByName('Logs');
    var logsData = logsSheet ? logsSheet.getDataRange().getValues() : [];
    var totalLogs = Math.max(0, logsData.length - 1);
    var createdActions = 0;
    var updatedActions = 0;
    var deletedActions = 0;
    for (var i = 1; i < logsData.length; i++) {
      var action = logsData[i][3];
      if (action === 'Created') createdActions++;
      if (action === 'Updated') updatedActions++;
      if (action === 'Deleted') deletedActions++;
    }
    var recentActivity = getRecentActivity(logsData);
    var assetsInfo = getAssetsStats();
    return {
      success: true,
      users: {
        total: totalUsers,
        active: activeUsers,
        inactive: inactiveUsers,
        admin: adminUsers,
        regular: regularUsers
      },
      documents: {
        total: totalDocuments,
        byUser: userDocCounts
      },
      logs: {
        total: totalLogs,
        created: createdActions,
        updated: updatedActions,
        deleted: deletedActions
      },
      assets: {
        totalFiles: assetsInfo.totalFiles || 0,
        totalSizeMB: assetsInfo.totalSizeMB || '0.00'
      },
      recentActivity: recentActivity
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}
function getRecentActivity(logsData) {
  try {
    var sevenDaysAgo = new Date();
    sevenDaysAgo.setDate(sevenDaysAgo.getDate() - 7);
    var activityByDay = {};
    for (var i = 1; i < logsData.length; i++) {
      var timestamp = new Date(logsData[i][4]);
      if (timestamp >= sevenDaysAgo) {
        var dateKey = timestamp.toISOString().split('T')[0];
        activityByDay[dateKey] = (activityByDay[dateKey] || 0) + 1;
      }
    }
    var activityArray = [];
    for (var date in activityByDay) {
      activityArray.push({
        date: date,
        count: activityByDay[date]
      });
    }
    activityArray.sort(function(a, b) {
      return new Date(a.date) - new Date(b.date);
    });
    return activityArray;
  } catch (error) {
    return [];
  }
}



function setupDemoData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName('Users');
    if (!usersSheet) {
      usersSheet = ss.insertSheet('Users');
    } else {
      usersSheet.clear();
    }
    var headers = ['UserID', 'Name', 'Email', 'Password', 'Role', 'Status'];
    usersSheet.appendRow(headers);
    usersSheet.getRange('A1:F1')
      .setFontWeight('bold')
      .setBackground('#001f3f')
      .setFontColor('#ffffff');
    var demoUsers = [
      [1, 'Admin User', 'admin@gmail.com', 'admin123', 'Admin', 'Active'],
      [2, 'User One', 'user1@gmail.com', 'password123', 'User', 'Active'],
      [3, 'User Two', 'user2@gmail.com', 'password123', 'Admin', 'Active'],
      [4, 'User Three', 'user3@gmail.com', 'password123', 'User', 'Active'],
      [5, 'User Four', 'user4@gmail.com', 'password123', 'User', 'Inactive'],
      [6, 'User Five', 'user5@gmail.com', 'password123', 'User', 'Active'],
      [7, 'User Six', 'user6@gmail.com', 'password123', 'User', 'Active'],
      [8, 'User Seven', 'user7@gmail.com', 'password123', 'User', 'Inactive'],
      [9, 'User Eight', 'user8@gmail.com', 'password123', 'Admin', 'Active'],
      [10, 'User Nine', 'user9@gmail.com', 'password123', 'User', 'Active']
    ];
    for (var i = 0; i < demoUsers.length; i++) {
      usersSheet.appendRow(demoUsers[i]);
    }
    usersSheet.autoResizeColumns(1, 6);
    var documentsSheet = ss.getSheetByName('Documents');
    if (!documentsSheet) {
      documentsSheet = ss.insertSheet('Documents');
    } else {
      documentsSheet.clear();
    }
    var docHeaders = ['DocID', 'UserID', 'Project Name', 'Event Date', 'Submitted By', 'Description', 'Photo URL', 'Created At', 'Updated At'];
    documentsSheet.appendRow(docHeaders);
    documentsSheet.getRange('A1:I1')
      .setFontWeight('bold')
      .setBackground('#001f3f')
      .setFontColor('#ffffff');
    var createdTimestamp1 = '2025-01-15T10:30:00Z';
    var createdTimestamp2 = '2025-02-20T14:45:00Z';
    var createdTimestamp3 = '2025-03-10T09:15:00Z';
    var createdTimestamp4 = '2025-04-05T16:20:00Z';
    var createdTimestamp5 = '2025-05-12T11:00:00Z';
    var createdTimestamp6 = '2025-06-18T13:30:00Z';
    var createdTimestamp7 = '2025-07-22T15:45:00Z';
    var createdTimestamp8 = '2025-08-30T10:10:00Z';
    var demoDocuments = [
      [1, 1, 'Project 1', '2025-01-15T10:30:00Z', 'Coordinator 1', 'Description for event 1', '', createdTimestamp1, createdTimestamp1],
      [2, 2, 'Project 2', '2025-02-20T14:45:00Z', 'Coordinator 2', 'Description for event 2', '', createdTimestamp2, createdTimestamp2],
      [3, 3, 'Project 3', '2025-03-10T09:15:00Z', 'Coordinator 3', 'Description for event 3', '', createdTimestamp3, createdTimestamp3],
      [4, 4, 'Project 4', '2025-04-05T16:20:00Z', 'Coordinator 4', 'Description for event 4', '', createdTimestamp4, createdTimestamp4],
      [5, 1, 'Project 5', '2025-05-12T11:00:00Z', 'Coordinator 1', 'Description for event 5', '', createdTimestamp5, createdTimestamp5],
      [6, 6, 'Project 6', '2025-06-18T13:30:00Z', 'Coordinator 6', 'Description for event 6', '', createdTimestamp6, createdTimestamp6],
      [7, 7, 'Project 7', '2025-07-22T15:45:00Z', 'Coordinator 7', 'Description for event 7', '', createdTimestamp7, createdTimestamp7],
      [8, 9, 'Project 8', '2025-08-30T10:10:00Z', 'Coordinator 8', 'Description for event 8', '', createdTimestamp8, createdTimestamp8]
    ];
    for (var i = 0; i < demoDocuments.length; i++) {
      documentsSheet.appendRow(demoDocuments[i]);
    }
    documentsSheet.autoResizeColumns(1, 9);
    var logsSheet = ss.getSheetByName('Logs');
    if (!logsSheet) {
      logsSheet = ss.insertSheet('Logs');
    } else {
      logsSheet.clear();
    }
    var logHeaders = ['LogID', 'DocID', 'UserID', 'Action', 'Timestamp'];
    logsSheet.appendRow(logHeaders);
    logsSheet.getRange('A1:E1')
      .setFontWeight('bold')
      .setBackground('#001f3f')
      .setFontColor('#ffffff');
    logsSheet.autoResizeColumns(1, 5);
    return {
      success: true,
      message: 'Demo data created successfully. Added ' + demoUsers.length + ' users, ' + demoDocuments.length + ' documents, and initialized Logs sheet.'
    };
  } catch (error) {
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}