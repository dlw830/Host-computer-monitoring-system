#ifndef LH_BOOT_H
#define LH_BOOT_H
#include <stdint.h>
#include <stddef.h>
/* Port owns storage, metadata and application validity. Return 1 only on success. */
typedef struct {
    uint32_t product,hw,boot,version,arch,partition,base,capacity,alignment,write,
             chunk,payload,erase_ms,write_ms,verify_ms,uid,flags,length;
    uint8_t digest[32];
    uint32_t page;
    uint8_t address;
    int (*policy)(const uint8_t header[100]); /* local policy, no writes */
    int (*begin)(uint32_t length); /* invalidate durably BEFORE erase */
    int (*store)(uint32_t offset,const uint8_t *data,uint32_t n); /* read back */
    int (*same)(uint32_t offset,const uint8_t *data,uint32_t n);
    int (*commit)(const uint8_t header[100]); /* flash CRC, SHA, vectors, atomic validity */
} lh_target;
typedef struct {
    lh_target t;
    uint8_t header[100],sid[8],state,prepared,reset_after_tc,next_seq;
    uint32_t offset;
} lh_boot;
/* One complete frame. tx capacity >=125. RX/TX must not overlap. */
size_t lh_exchange(lh_boot *b,const uint8_t *rx,size_t n,uint8_t tx[125]);
#endif
