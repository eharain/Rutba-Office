// Network cameras: an RTSP reader that hands back a camera's H.264 picture.
// Node only. It connects out to the camera and listens on nothing.

export { parseCameraAddress, cameraNameFrom, sameCamera } from './address.js';
export { parseChallenges, chooseChallenge, authorization } from './auth.js';
export { parseSdp, controlUrl, spropSets } from './sdp.js';
export { parseRtp } from './rtp.js';
export { H264Assembler, spsInfo, annexB, splitAnnexB } from './h264.js';
export { H265Assembler, hevcInfo, hevcSpropSets, hevcReadable } from './h265.js';
export { RtspReader, CameraError, checkCertificate, certificateOf } from './rtsp.js';
export { DISCOVERY, discover, parseProbeMatches, probeMessage, isLocalAddress, localAddresses, readCameraService, chooseProfile, usernameToken, httpPost } from './onvif.js';
export { parseXml } from './xml.js';
