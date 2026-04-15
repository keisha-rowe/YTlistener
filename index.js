import fs from 'fs/promises';
import path from 'path';
import axios from 'axios';
import { parseStringPromise } from 'xml2js';

const CONFIG = {
  youtubeApiKey: process.env.YOUTUBE_API_KEY,
  channelId: process.env.YOUTUBE_CHANNEL_ID || 'UChRbM-FLeKV4tKUwlMf6XNg',
  outputDir: process.env.OUTPUT_DIR || path.resolve('transcripts'),
  stateFile: process.env.STATE_FILE || path.resolve('state.json'),
  keywords: (process.env.KEYWORDS || 'Louisville,Ford,Toyota,UPS')
    .split(',')
    .map((keyword) => keyword.trim())
    .filter(Boolean),
  maxVideos: Number(process.env.MAX_VIDEOS || 5),
  teamsWebhookUrl: process.env.TEAMS_WEBHOOK_URL
};

function assertConfig() {
  if (!CONFIG.youtubeApiKey) throw new Error('Missing YOUTUBE_API_KEY');
  if (!CONFIG.teamsWebhookUrl) throw new Error('Missing TEAMS_WEBHOOK_URL');
}

async function ensureDir(dirPath) {
  await fs.mkdir(dirPath, { recursive: true });
}

async function readState() {
  try {
    const raw = await fs.readFile(CONFIG.stateFile, 'utf8');
    const parsed = JSON.parse(raw);
    return { processedVideoIds: Array.isArray(parsed.processedVideoIds) ? parsed.processedVideoIds : [] };
  } catch {
    return { processedVideoIds: [] };
  }
}

async function writeState(state) {
  await fs.writeFile(CONFIG.stateFile, JSON.stringify(state, null, 2), 'utf8');
}

function sanitizeFileName(name) {
  return name.replace(/[^a-z0-9-_]+/gi, '_').replace(/^_+|_+$/g, '').slice(0, 100);
}

async function getLatestVideos() {
  const url = 'https://www.googleapis.com/youtube/v3/search';
  const { data } = await axios.get(url, {
    params: {
      key: CONFIG.youtubeApiKey,
      channelId: CONFIG.channelId,
      part: 'snippet',
      order: 'date',
      maxResults: CONFIG.maxVideos,
      type: 'video'
    }
  });

  return (data.items || []).map((item) => ({
    videoId: item.id.videoId,
    title: item.snippet.title,
    publishedAt: item.snippet.publishedAt
  }));
}

async function fetchTranscriptXml(videoId) {
  const urls = [
    `https://video.google.com/timedtext?lang=en&v=${videoId}`,
    `https://video.google.com/timedtext?lang=en-US&v=${videoId}`
  ];

  for (const url of urls) {
    const response = await axios.get(url, {
      responseType: 'text',
      validateStatus: () => true
    });

    if (typeof response.data === 'string' && response.data.includes('<transcript>')) {
      return response.data;
    }
  }

  return null;
}

function decodeBasicEntities(text) {
  return text
    .replace(/&#39;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>');
}

async function parseTranscript(xml) {
  const parsed = await parseStringPromise(xml);
  const nodes = parsed?.transcript?.text || [];

  return nodes
    .map((node) => {
      const raw = typeof node._ === 'string' ? node._ : '';
      return decodeBasicEntities(raw).replace(/\s+/g, ' ').trim();
    })
    .filter(Boolean)
    .join('\n');
}

function escapeRegExp(value) {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function findKeywordHits(transcript) {
  const hits = [];

  for (const keyword of CONFIG.keywords) {
    const pattern = new RegExp(`\\b${escapeRegExp(keyword)}\\b`, 'i');
    if (pattern.test(transcript)) hits.push(keyword);
  }

  return hits;
}

async function saveTranscript(video, transcript) {
  const safeTitle = sanitizeFileName(video.title);
  const fileName = `${video.publishedAt.slice(0, 10)}_${safeTitle}_${video.videoId}.txt`;
  const filePath = path.join(CONFIG.outputDir, fileName);

  const content = [
    `Title: ${video.title}`,
    `Video ID: ${video.videoId}`,
    `Published At: ${video.publishedAt}`,
    `URL: https://www.youtube.com/watch?v=${video.videoId}`,
    '',
    transcript
  ].join('\n');

  await fs.writeFile(filePath, content, 'utf8');
  return filePath;
}

function buildTeamsPayload(video, hits, filePath) {
  return {
    type: 'message',
    attachments: [
      {
        contentType: 'application/vnd.microsoft.card.adaptive',
        content: {
          $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
          type: 'AdaptiveCard',
          version: '1.4',
          body: [
            {
              type: 'TextBlock',
              text: 'Team Kentucky keyword alert',
              weight: 'Bolder',
              size: 'Large'
            },
            {
              type: 'TextBlock',
              text: `Matched keywords: ${hits.join(', ')}`,
              wrap: true
            },
            {
              type: 'FactSet',
              facts: [
                { title: 'Title', value: video.title },
                { title: 'Published', value: video.publishedAt },
                { title: 'Video ID', value: video.videoId },
                { title: 'Transcript', value: filePath }
              ]
            }
          ],
          actions: [
            {
              type: 'Action.OpenUrl',
              title: 'Open video',
              url: `https://www.youtube.com/watch?v=${video.videoId}`
            }
          ]
        }
      }
    ]
  };
}

async function sendTeamsAlert(video, hits, filePath) {
  const payload = buildTeamsPayload(video, hits, filePath);
  await axios.post(CONFIG.teamsWebhookUrl, payload, {
    headers: {
      'Content-Type': 'application/json'
    }
  });
}

async function processVideo(video, state) {
  if (state.processedVideoIds.includes(video.videoId)) return;

  const xml = await fetchTranscriptXml(video.videoId);
  if (!xml) {
    console.warn(`No transcript found for ${video.videoId} (${video.title})`);
    state.processedVideoIds.push(video.videoId);
    return;
  }

  const transcript = await parseTranscript(xml);
  const filePath = await saveTranscript(video, transcript);
  const hits = findKeywordHits(transcript);

  if (hits.length > 0) {
    await sendTeamsAlert(video, hits, filePath);
    console.log(`Teams alert sent for ${video.videoId}: ${hits.join(', ')}`);
  } else {
    console.log(`No keyword hits for ${video.videoId}`);
  }

  state.processedVideoIds.push(video.videoId);
}

async function main() {
  assertConfig();
  await ensureDir(CONFIG.outputDir);

  const state = await readState();
  const videos = await getLatestVideos();

  for (const video of videos) {
    await processVideo(video, state);
  }

  state.processedVideoIds = state.processedVideoIds.slice(-200);
  await writeState(state);
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
