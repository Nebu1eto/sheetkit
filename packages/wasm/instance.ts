import { takeOptions } from './configure.js';
import { instantiate } from './loader.js';

/** The default instance, loaded when this module is first imported. */
export const instance = await instantiate(takeOptions());
