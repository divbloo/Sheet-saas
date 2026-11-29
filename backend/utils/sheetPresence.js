function createSheetPresence() {
  const connectionsBySheet = new Map();

  return {
    join(sheetId, connection) {
      if (!connectionsBySheet.has(sheetId)) {
        connectionsBySheet.set(sheetId, new Map());
      }
      connectionsBySheet.get(sheetId).set(connection.socketId, connection);
    },

    leave(sheetId, socketId) {
      const connections = connectionsBySheet.get(sheetId);
      if (!connections?.delete(socketId)) return false;
      if (connections.size === 0) connectionsBySheet.delete(sheetId);
      return true;
    },

    list(sheetId) {
      const users = new Map();
      for (const connection of connectionsBySheet.get(sheetId)?.values() || []) {
        if (!users.has(connection.userId)) users.set(connection.userId, connection);
      }
      return [...users.values()];
    },
  };
}

module.exports = { createSheetPresence };
