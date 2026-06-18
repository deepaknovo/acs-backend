require("dotenv").config();

const express = require("express");
const cors = require("cors");

const {
  CommunicationIdentityClient
} = require("@azure/communication-identity");

const {
  AzureCommunicationTokenCredential
} = require("@azure/communication-common");

const {
  ChatClient
} = require("@azure/communication-chat");

const app = express();

app.use(cors());
app.use(express.json());

const connectionString =
  process.env.COMMUNICATION_CONNECTION_STRING;

if (!connectionString) {
  throw new Error(
    "COMMUNICATION_CONNECTION_STRING is missing"
  );
}

const endpoint =
  connectionString.match(
    /endpoint=([^;]+)/i
  )[1];

console.log(
  "ACS Endpoint:",
  endpoint
);

const identityClient =
  new CommunicationIdentityClient(
    connectionString
  );

// ========================================
// ADMIN INITIALIZATION
// ========================================

let adminUser = null;
let adminCredential = null;
let adminChatClient = null;

async function initializeAdmin() {
  try {
    adminUser =
      await identityClient.createUser();

    const tokenResponse =
      await identityClient.getToken(
        adminUser,
        ["chat", "voip"]
      );

    adminCredential =
      new AzureCommunicationTokenCredential(
        tokenResponse.token
      );

    adminChatClient =
      new ChatClient(
        endpoint,
        adminCredential
      );

    console.log(
      "Admin initialized:",
      adminUser.communicationUserId
    );
  } catch (e) {
    console.error(
      "Admin initialization failed",
      e
    );
  }
}

initializeAdmin();

// ========================================
// HEALTH CHECK
// ========================================

app.get("/", (req, res) => {
  res.json({
    status: "running",
    service:
      "ACS Chat Backend"
  });
});

// ========================================
// CREATE THREAD
// ========================================

app.post(
  "/createThread",
  async (req, res) => {
    try {
      if (!adminChatClient) {
        return res
          .status(500)
          .send(
            "Admin not initialized"
          );
      }

      const result =
        await adminChatClient.createChatThread(
          {
            topic: `Chat-${Date.now()}`
          }
        );

      const threadId =
        result.chatThread.id;

      const threadClient =
        adminChatClient.getChatThreadClient(
          threadId
        );

      await threadClient.addParticipants({
        participants: [
          {
            id: {
              communicationUserId:
                adminUser.communicationUserId
            },
            displayName:
              "System Admin"
          }
        ]
      });

      res.send(threadId);

    } catch (e) {
      console.error(e);
      res.status(500).send(e.message);
    }
  }
);

// ========================================
// GET TOKEN
// ========================================

app.post(
  "/token",
  async (req, res) => {
    try {
      const user =
        await identityClient.createUser();

      const tokenResponse =
        await identityClient.getToken(
          user,
          ["chat", "voip"]
        );

      res.json({
        token:
          tokenResponse.token,
        expiresOn:
          tokenResponse.expiresOn,
        user
      });

    } catch (e) {
      console.error(e);
      res.status(500).send(e.message);
    }
  }
);

// ========================================
// REFRESH TOKEN
// ========================================

app.post(
  "/refreshToken/:userId",
  async (req, res) => {
    try {
      const userId =
        req.params.userId;

      const tokenResponse =
        await identityClient.getToken(
          {
            communicationUserId:
              userId
          },
          ["chat", "voip"]
        );

      res.json({
        token:
          tokenResponse.token
      });

    } catch (e) {
      console.error(e);
      res.status(500).send(e.message);
    }
  }
);

// ========================================
// ENDPOINT URL
// ========================================

app.get(
  "/getEndpointUrl",
  (req, res) => {
    res.send(endpoint);
  }
);

// ========================================
// ADD USER TO THREAD
// ========================================

app.post(
  "/addUser/:threadId",
  async (req, res) => {
    try {
      const threadId =
        req.params.threadId;

      const {
        Id,
        DisplayName
      } = req.body;

      if (!DisplayName) {
        return res
          .status(400)
          .send(
            "DisplayName is required"
          );
      }

      const threadClient =
        adminChatClient.getChatThreadClient(
          threadId
        );

      await threadClient.addParticipants({
        participants: [
          {
            id: {
              communicationUserId:
                Id
            },
            displayName:
              DisplayName
          }
        ]
      });

      res.status(201).json({
        success: true
      });

    } catch (e) {
      console.error(e);
      res.status(500).send(e.message);
    }
  }
);

// ========================================
// START SERVER
// ========================================

const PORT =
  process.env.PORT || 3001;

app.listen(PORT, () => {
  console.log(
    `Server running on port ${PORT}`
  );
});